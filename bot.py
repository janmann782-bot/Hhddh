import os
import io
import re
import json
import logging
import asyncio
import zipfile
import traceback
from typing import List, Dict, Any, Optional

# Для работы с Telegram
from aiogram import Bot, Dispatcher, types, F, BaseMiddleware
from aiogram.filters import Command
from aiogram.types import InlineKeyboardButton, InlineKeyboardMarkup, BufferedInputFile
from aiogram.utils.keyboard import InlineKeyboardBuilder
from aiogram.fsm.storage.memory import MemoryStorage

# Загрузка .env
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# Для работы с файлами
try:
    import pypdf
except ImportError:
    pypdf = None

try:
    import docx
except ImportError:
    docx = None

import aiohttp

# Настройка логирования
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# --- КОНФИГУРАЦИЯ ---
ALLOWED_USERS = {2046462689, 7787565361, 6115517123}
SUPER_ADMIN = 7787565361

OPENROUTER_URL = "https://openrouter.ai/api/v1/chat/completions"
DEFAULT_MODEL = "google/gemini-2.5-flash"
FALLBACK_MODEL = "anthropic/claude-3-haiku"

MODELS_LIST = [
    "google/gemini-2.5-flash",
    "deepseek/deepseek-r1:free",
    "meta-llama/llama-3.1-70b-instruct",
    "anthropic/claude-3.5-sonnet",
    "openai/gpt-4o-mini",
    "google/gemini-2.5-pro"
]

MAX_CONTEXT_CHARS = 1000000  # ≈ 256k токенов
MAX_API_RETRIES = 5
RETRY_DELAY_BASE = 1.5

# Функция сохранения настроек в .env файл
def save_to_env(key: str, value: str):
    env_file = ".env"
    lines = []
    if os.path.exists(env_file):
        with open(env_file, "r", encoding="utf-8") as f:
            lines = f.readlines()
    
    updated = False
    new_lines = []
    for line in lines:
        if line.strip().startswith(f"{key}="):
            new_lines.append(f'{key}="{value}"\n')
            updated = True
        else:
            new_lines.append(line)
    
    if not updated:
        new_lines.append(f'{key}="{value}"\n')
        
    with open(env_file, "w", encoding="utf-8") as f:
        f.writelines(new_lines)

# --- МИДЛВАРЬ WHITELIST ---
class WhitelistMiddleware(BaseMiddleware):
    async def __call__(self, handler, event: types.Update, data: dict):
        user_id = None
        if event.message:
            user_id = event.message.from_user.id
        elif event.callback_query:
            user_id = event.callback_query.from_user.id
        
        if user_id in ALLOWED_USERS:
            return await handler(event, data)
        else:
            logger.warning(f"Игнорируем запрос от неавторизованного пользователя ID: {user_id}")
            return

# --- ХРАНИЛИЩЕ НАСТРОЕК В ПАМЯТИ ---
user_settings = {}
user_context = {}
user_variants = {}

def get_user_settings(user_id: int) -> dict:
    if user_id not in user_settings:
        user_settings[user_id] = {
            "model": os.getenv("DEFAULT_MODEL", DEFAULT_MODEL),
            "variants_mode": True,
            "thinking_level": "medium",
            "extra_mode": False
        }
    return user_settings[user_id]

def get_user_messages(user_id: int) -> list:
    if user_id not in user_context:
        user_context[user_id] = []
    return user_context[user_id]

def clear_user_messages(user_id: int):
    user_context[user_id] = []

def trim_context(messages: list) -> list:
    total_len = sum(len(msg.get("content", "")) for msg in messages)
    if total_len <= MAX_CONTEXT_CHARS:
        return messages
    
    logger.info(f"Превышен контекст ({total_len} символов). Усекаем историю...")
    system_msg = None
    if messages and messages[0].get("role") == "system":
        system_msg = messages[0]
        messages = messages[1:]
        
    while messages and sum(len(msg.get("content", "")) for msg in messages) > (MAX_CONTEXT_CHARS - 10000):
        messages.pop(0)
        
    if system_msg:
        messages.insert(0, system_msg)
        
    return messages

# --- ПАРСЕРЫ ФАЙЛОВ ---
def extract_text_from_pdf(file_bytes: bytes) -> str:
    if not pypdf:
        return "[Ошибка: pypdf не установлен]"
    try:
        pdf_file = io.BytesIO(file_bytes)
        reader = pypdf.PdfReader(pdf_file)
        text = []
        for i, page in enumerate(reader.pages):
            page_text = page.extract_text()
            if page_text:
                text.append(f"--- Страница {i+1} ---\n{page_text}")
        return "\n".join(text)
    except Exception as e:
        return f"[Ошибка чтения PDF: {e}]"

def extract_text_from_docx(file_bytes: bytes) -> str:
    if not docx:
        return "[Ошибка: python-docx не установлен]"
    try:
        docx_file = io.BytesIO(file_bytes)
        doc = docx.Document(docx_file)
        text = [p.text for p in doc.paragraphs if p.text]
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                if row_text:
                    text.append(row_text)
        return "\n".join(text)
    except Exception as e:
        return f"[Ошибка чтения DOCX: {e}]"

def extract_text_from_zip(file_bytes: bytes) -> str:
    try:
        zip_file = io.BytesIO(file_bytes)
        extracted_texts = []
        with zipfile.ZipFile(zip_file, 'r') as z:
            for file_info in z.infolist():
                if file_info.is_dir():
                    continue
                filename = file_info.filename
                if filename.startswith('__MACOSX') or filename.split('/')[-1].startswith('.'):
                    continue
                
                try:
                    with z.open(file_info) as f:
                        content = f.read()
                        
                    ext = filename.lower().split('.')[-1]
                    if ext in ['txt', 'py', 'js', 'json', 'html', 'css', 'md', 'csv', 'yaml', 'yml', 'ini', 'cfg', 'sh', 'bat', 'sql']:
                        text = decode_text(content)
                        extracted_texts.append(f"📦 Файл в архиве: {filename}\nСодержимое:\n{text}\n")
                    elif ext == 'pdf':
                        text = extract_text_from_pdf(content)
                        extracted_texts.append(f"📦 PDF в архиве: {filename}\nСодержимое:\n{text}\n")
                    elif ext == 'docx':
                        text = extract_text_from_docx(content)
                        extracted_texts.append(f"📦 DOCX в архиве: {filename}\nСодержимое:\n{text}\n")
                    else:
                        extracted_texts.append(f"📦 Файл в архиве: {filename} (пропущен, бинарный формат)\n")
                except Exception as e:
                    extracted_texts.append(f"📦 Ошибка распаковки файла {filename} в архиве: {e}\n")
                    
        return "\n====================\n".join(extracted_texts)
    except Exception as e:
        return f"[Ошибка ZIP: {e}]"

def decode_text(content: bytes) -> str:
    for encoding in ['utf-8', 'utf-8-sig', 'windows-1251', 'latin-1', 'cp866']:
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            continue
    return content.decode('utf-8', errors='replace')

# --- ДЕТЕКТОР ЗАПРОСА ФАЙЛА ---
def detect_file_request(text: str) -> str:
    t = text.lower()
    if any(w in t for w in ["зип", "zip", "архив", "зипку", "зипки"]):
        return "zip"
    if any(w in t for w in ["файл", "file", "документ", "txt", "тхт", "файлом", "сохрани"]):
        return "file"
    return ""

# --- КЛИЕНТ OPENROUTER С ТИХИМИ ПОВТОРАМИ ---
async def call_openrouter_api(api_key: str, model: str, messages: list, temperature: float = 0.7) -> str:
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "HTTP-Referer": "https://github.com/gemini-notebook/aiogram-bot",
        "X-Title": "Badass AI Telegram Bot"
    }
    
    payload = {
        "model": model,
        "messages": messages,
        "temperature": temperature,
    }
    
    if "reasoner" in model or "r1" in model:
        payload.pop("temperature", None)
        
    for attempt in range(1, MAX_API_RETRIES + 1):
        try:
            async with aiohttp.ClientSession() as session:
                async with session.post(OPENROUTER_URL, headers=headers, json=payload, timeout=60) as response:
                    if response.status == 200:
                        data = await response.json()
                        if 'choices' in data and len(data['choices']) > 0:
                            content = data['choices'][0]['message']['content']
                            if content:
                                return content.strip()
                        raise ValueError(f"Некорректный ответ API: {data}")
                    else:
                        resp_text = await response.text()
                        raise RuntimeError(f"Код ответа {response.status}: {resp_text}")
        except Exception as e:
            logger.warning(f"Попытка {attempt}/{MAX_API_RETRIES} завершилась ошибкой: {e}. Повторяем...")
            if attempt == MAX_API_RETRIES:
                logger.error("Все попытки запроса к OpenRouter исчерпаны!")
                if model != FALLBACK_MODEL:
                    logger.info(f"Пробуем сделать запрос к резервной модели: {FALLBACK_MODEL}")
                    return await call_openrouter_api(api_key, FALLBACK_MODEL, messages, temperature)
                raise e
            
            sleep_time = RETRY_DELAY_BASE ** attempt
            await asyncio.sleep(sleep_time)

# --- ПАРСИНГ ДУМКИ ---
def parse_thinking_and_answer(raw_text: str) -> tuple:
    thinking_patterns = [
        r"<thinking>(.*?)</thinking>",
        r"<thought>(.*?)</thought>",
        r"🧠\s*Размышления:(.*?)(?=💬\s*Ответ:|$)",
        r"🧠\s*Ход мысли:(.*?)(?=💬\s*Ответ:|$)"
    ]
    
    thinking = ""
    clean_text = raw_text
    
    for pattern in thinking_patterns:
        match = re.search(pattern, clean_text, re.DOTALL | re.IGNORECASE)
        if match:
            thinking = match.group(1).strip()
            clean_text = re.sub(pattern, "", clean_text, flags=re.DOTALL | re.IGNORECASE).strip()
            break
            
    return thinking, clean_text

def get_thinking_prompt_modifier(level: str) -> str:
    if level == "medium":
        return (
            "\n\n[СИСТЕМНАЯ ИНСТРУКЦИЯ]: Перед тем как дать финальный ответ, обязательно запиши свои краткие размышления, "
            "логические шаги и анализ вопроса внутри XML-тегов <thinking>...</thinking>. "
            "После закрывающего тега </thinking> предоставь качественный, подробный ответ для пользователя."
        )
    elif level == "high":
        return (
            "\n\n[СИСТЕМНАЯ ИНСТРУКЦИЯ]: Проведи глубочайший пошаговый анализ вопроса. Сначала запиши подробнейший ход мысли "
            "внутри XML-тегов <thinking>...</thinking>. Твои размышления в тегах должны быть максимально детальными. "
            "После закрывающего тега </thinking> выдай финальный ответ."
        )
    return ""

# --- СОЗДАНИЕ КЛАВИАТУР ---
def get_settings_keyboard(user_id: int) -> InlineKeyboardMarkup:
    settings = get_user_settings(user_id)
    kb = InlineKeyboardBuilder()
    
    v_text = "🟢 Варианты: ВКЛ" if settings["variants_mode"] else "🔴 Варианты: ВЫКЛ"
    kb.button(text=v_text, callback_data="toggle_variants")
    
    th_levels = {"none": "❌ Без думки", "medium": "🧠 Средняя думка", "high": "💡 Глубокая думка"}
    curr_th = settings["thinking_level"]
    kb.button(text=f"Думка: {th_levels[curr_th]}", callback_data="cycle_thinking")
    
    # 🌟 Экстра Мод (150 вар) — ТОЛЬКО ДЛЯ СУПЕРАДМИНА
    if user_id == SUPER_ADMIN:
        em_text = "🔥 Экстра Мод: ВКЛ" if settings.get("extra_mode", False) else "💀 Экстра Мод: ВЫКЛ"
        kb.button(text=em_text, callback_data="toggle_extra_mode")
        kb.button(text=f"🤖 Модель: {settings['model'].split('/')[-1]}", callback_data="choose_model")
    
    kb.button(text="🧹 Очистить историю", callback_data="clear_history")
    
    if user_id == SUPER_ADMIN:
        kb.adjust(1, 1, 1, 1, 1)
    else:
        kb.adjust(1, 1, 1)
    return kb.as_markup()

def get_variants_keyboard(user_id: int, current_idx: int, total: int, show_thinking: bool = False, has_thinking: bool = False) -> InlineKeyboardMarkup:
    kb = InlineKeyboardBuilder()
    
    nav_row = []
    if current_idx > 0:
        nav_row.append(InlineKeyboardButton(text="⬅️ Назад", callback_data=f"var_prev_{current_idx}"))
    else:
        nav_row.append(InlineKeyboardButton(text="⏹️ Старт", callback_data="noop"))
        
    nav_row.append(InlineKeyboardButton(text=f"📄 {current_idx + 1}/{total}", callback_data="noop"))
    
    if current_idx < total - 1:
        nav_row.append(InlineKeyboardButton(text="Вперед ➡️", callback_data=f"var_next_{current_idx}"))
    else:
        nav_row.append(InlineKeyboardButton(text="⏹️ Конец", callback_data="noop"))
        
    kb.row(*nav_row)
    
    # Кнопка Объединить в 1
    if total > 1:
        kb.button(text="🔗 Объединить все варианты в 1", callback_data="var_combine_all")
        
    if has_thinking:
        th_btn_text = "🙈 Скрыть размышления" if show_thinking else "👁️ Показать размышления"
        kb.button(text=th_btn_text, callback_data=f"var_toggle_th_{current_idx}_{int(show_thinking)}")
        
    kb.button(text="💾 Скачать этот вариант как файл", callback_data=f"var_download_{current_idx}")
    
    if total > 1:
        kb.adjust(3, 1, 1, 1)
    else:
        kb.adjust(3, 1, 1)
    return kb.as_markup()

# --- ИНИЦИАЛИЗАЦИЯ И ХЕНДЛЕРЫ ---
API_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY")

if not API_TOKEN or not OPENROUTER_API_KEY:
    raise ValueError("Пожалуйста, проверьте наличие TELEGRAM_BOT_TOKEN и OPENROUTER_API_KEY в файле .env")

bot = Bot(token=API_TOKEN)
dp = Dispatcher(storage=MemoryStorage())
dp.update.middleware(WhitelistMiddleware())

@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    user_id = message.from_user.id
    get_user_settings(user_id)
    
    welcome_text = (
        "🤖 **Привет! Я твой личный супер-ИИ бот нового поколения!**\n\n"
        "🔥 **Мои ключевые фичи:**\n"
        "1. **Загрузка любых файлов без ограничений** — кидай файлы, PDF, Word или ZIP. Бот всё распакует в памяти и добавит в контекст!\n"
        "2. **Контекст на 256k токенов** — ИИ держит в памяти гигантские тексты.\n"
        "3. **Режимы «Думки» (Мышления)** — 3 уровня размышлений.\n"
        "4. **Режим «НЕСКОЛЬКО ВАРИАНТОВ»** — генерирует параллельно 3 разных ответа.\n"
        "5. **Умная выдача файлов** — если ответ > 3500 символов или ты попросишь, бот скинет файл или ZIP!\n"
        "6. **Полная стабильность** — авто-повтор запросов при сбоях ИИ.\n\n"
        "⚙️ Отправь `/settings` для настроек."
    )
    if user_id == SUPER_ADMIN:
        welcome_text += "\n\n👑 **Панель Суперадмина:** Тебе доступен `/model` (глобальное переключение модели для всех), `/setkey` (смена токена в памяти и в `.env`) и легендарный **Экстра Мод на 150 вариантов** с возможностью их объединения!"
        
    await message.reply(welcome_text, parse_mode="Markdown", reply_markup=get_settings_keyboard(user_id))

@dp.message(Command("settings"))
async def cmd_settings(message: types.Message):
    user_id = message.from_user.id
    await message.reply("⚙️ **Настройки твоего ИИ-ассистента:**", parse_mode="Markdown", reply_markup=get_settings_keyboard(user_id))

@dp.message(Command("clear"))
async def cmd_clear(message: types.Message):
    user_id = message.from_user.id
    clear_user_messages(user_id)
    user_variants.pop(user_id, None)
    await message.reply("🧹 **Контекст общения очищен.**")

# --- КОМАНДЫ АДМИНИСТРАТОРА ---
@dp.message(Command("model"))
async def cmd_model(message: types.Message):
    user_id = message.from_user.id
    if user_id != SUPER_ADMIN:
        await message.reply("⚠️ **Изменение модели разрешено только главному администратору.**")
        return
        
    args = message.text.split(maxsplit=1)
    if len(args) > 1:
        new_model = args[1].strip()
        if "/" not in new_model:
            await message.reply("❌ **Неверный формат.** Должно быть `автор/модель` (например, `openai/gpt-4o`).")
            return
            
        # Обновляем глобально для всех
        for u_id in user_settings:
            user_settings[u_id]["model"] = new_model
        os.environ["DEFAULT_MODEL"] = new_model
        save_to_env("DEFAULT_MODEL", new_model)
        await message.reply(f"✅ **Глобальная модель успешно обновлена для ВСЕХ на:** `{new_model}`", parse_mode="Markdown")
    else:
        settings = get_user_settings(user_id)
        current_model = settings["model"]
        kb = InlineKeyboardBuilder()
        for m in MODELS_LIST:
            short_name = m.split('/')[-1]
            kb.button(text=f"🤖 {short_name}", callback_data=f"set_model_{m}")
        kb.adjust(2)
        await message.reply(
            f"🤖 **Глобальное управление ИИ-моделями**\n\n"
            f"Текущая глобальная модель: `{current_model}`\n\n"
            f"Выбери предустановленную модель или отправь `/model автор/модель` для ручной смены.",
            parse_mode="Markdown",
            reply_markup=kb.as_markup()
        )

@dp.message(Command("setkey"))
async def cmd_setkey(message: types.Message):
    user_id = message.from_user.id
    if user_id != SUPER_ADMIN:
        await message.reply("⚠️ **Изменение API ключа разрешено только главному администратору.**")
        return
        
    args = message.text.split(maxsplit=1)
    if len(args) > 1:
        new_key = args[1].strip()
        global OPENROUTER_API_KEY
        OPENROUTER_API_KEY = new_key
        try:
            save_to_env("OPENROUTER_API_KEY", new_key)
            await message.reply("✅ **API Ключ OpenRouter глобально изменен и сохранен в `.env`!**", parse_mode="Markdown")
        except Exception as e:
            await message.reply(f"✅ **API Ключ изменен в памяти**, но при записи в `.env` возникла ошибка: `{e}`")
    else:
        await message.reply("🔑 **Смена API Ключа OpenRouter:**\n`/setkey sk-or-ваш-новый-ключ`", parse_mode="Markdown")

# --- CALLBACKS НАСТРОЕК ---
@dp.callback_query(F.data == "toggle_variants")
async def cb_toggle_variants(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    settings = get_user_settings(user_id)
    settings["variants_mode"] = not settings["variants_mode"]
    if not settings["variants_mode"]:
        settings["extra_mode"] = False
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    await callback.answer(f"Режим нескольких вариантов: {'ВКЛ' if settings['variants_mode'] else 'ВЫКЛ'}")

@dp.callback_query(F.data == "cycle_thinking")
async def cb_cycle_thinking(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    settings = get_user_settings(user_id)
    levels = ["none", "medium", "high"]
    curr_idx = levels.index(settings["thinking_level"])
    next_level = levels[(curr_idx + 1) % len(levels)]
    settings["thinking_level"] = next_level
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    th_names = {"none": "Без думки", "medium": "Средняя думка", "high": "Глубокая думка"}
    await callback.answer(f"Думка: {th_names[next_level]}")

@dp.callback_query(F.data == "toggle_extra_mode")
async def cb_toggle_extra_mode(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    if user_id != SUPER_ADMIN:
        await callback.answer("❌ Смена Экстра Мода доступна только Суперадмину!", show_alert=True)
        return
        
    settings = get_user_settings(user_id)
    settings["extra_mode"] = not settings.get("extra_mode", False)
    if settings["extra_mode"]:
        settings["variants_mode"] = True
        
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    await callback.answer(f"Экстра Мод (150 вар): {'ВКЛ' if settings['extra_mode'] else 'ВЫКЛ'}")

@dp.callback_query(F.data == "choose_model")
async def cb_choose_model(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    if user_id != SUPER_ADMIN:
        await callback.answer("❌ Только для Суперадмина!", show_alert=True)
        return
        
    settings = get_user_settings(user_id)
    curr_model = settings["model"]
    curr_idx = MODELS_LIST.index(curr_model) if curr_model in MODELS_LIST else 0
    next_model = MODELS_LIST[(curr_idx + 1) % len(MODELS_LIST)]
    
    for u_id in user_settings:
        user_settings[u_id]["model"] = next_model
    os.environ["DEFAULT_MODEL"] = next_model
    save_to_env("DEFAULT_MODEL", next_model)
    
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    await callback.answer(f"Глобальная модель: {next_model.split('/')[-1]}")

@dp.callback_query(F.data.startswith("set_model_"))
async def cb_set_model(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    if user_id != SUPER_ADMIN:
        await callback.answer("❌ Только для Суперадмина!", show_alert=True)
        return
        
    new_model = callback.data[len("set_model_"):]
    for u_id in user_settings:
        user_settings[u_id]["model"] = new_model
    os.environ["DEFAULT_MODEL"] = new_model
    save_to_env("DEFAULT_MODEL", new_model)
    
    kb = InlineKeyboardBuilder()
    for m in MODELS_LIST:
        short_name = m.split('/')[-1]
        kb.button(text=f"🤖 {short_name}", callback_data=f"set_model_{m}")
    kb.adjust(2)
    
    await callback.message.edit_text(
        f"🤖 **Глобальное управление ИИ-моделями**\n\n"
        f"Текущая глобальная модель: `{new_model}`\n\n"
        f"Модель успешно обновлена для всех пользователей!",
        parse_mode="Markdown",
        reply_markup=kb.as_markup()
    )
    await callback.answer(f"Модель: {new_model.split('/')[-1]}")

@dp.callback_query(F.data == "clear_history")
async def cb_clear_history(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    clear_user_messages(user_id)
    user_variants.pop(user_id, None)
    await callback.answer("🧹 Контекст очищен!")
    await callback.message.answer("🧹 **Контекст общения успешно очищен.**")

@dp.callback_query(F.data == "noop")
async def cb_noop(callback: types.CallbackQuery):
    await callback.answer()

# --- CALLBACKS НАВИГАЦИИ И ОБЪЕДИНЕНИЯ ---
@dp.callback_query(F.data.startswith("var_"))
async def cb_manage_variants(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    data = callback.data
    
    if user_id not in user_variants:
        await callback.answer("⚠️ Варианты устарели или стерлись из памяти. Сделай новый запрос.", show_alert=True)
        return
        
    cache = user_variants[user_id]
    variants = cache["variants"]
    current_idx = cache["current_index"]
    show_thinking = cache.get("show_thinking", False)
    
    if data.startswith("var_prev_") or data.startswith("var_next_"):
        new_idx = int(data.split("_")[-1])
        if data.startswith("var_prev_"):
            new_idx -= 1
        else:
            new_idx += 1
            
        if 0 <= new_idx < len(variants):
            cache["current_index"] = new_idx
            await display_variant(callback.message, user_id, new_idx, show_thinking)
        await callback.answer()
        
    elif data.startswith("var_toggle_th_"):
        parts = data.split("_")
        idx = int(parts[3])
        currently_shown = bool(int(parts[4]))
        cache["show_thinking"] = not currently_shown
        await display_variant(callback.message, user_id, idx, not currently_shown)
        await callback.answer()
        
    elif data.startswith("var_download_"):
        idx = int(data.split("_")[-1])
        variant = variants[idx]
        full_text = ""
        if variant["thinking"]:
            full_text += f"🧠 ХОД МЫСЛИ ИИ:\n{variant['thinking']}\n\n====================\n\n"
        full_text += f"💬 ОТВЕТ ИИ ({variant['type']}):\n{variant['answer']}"
        
        file_data = full_text.encode('utf-8')
        input_file = BufferedInputFile(file_data, filename=f"ai_response_variant_{idx+1}.txt")
        await callback.message.reply_document(
            document=input_file,
            caption=f"💾 Файл сгенерирован: Вариант {idx+1} ({variant['type']})"
        )
        await callback.answer("Файл успешно отправлен!")

    elif data == "var_combine_all":
        await callback.answer("⏳ Собираю и объединяю все варианты...")
        combined_text = (
            "========================================================================\n"
            f"ОБЪЕДИНЕННЫЙ ОТЧЕТ ИЗ {len(variants)} ВАРИАНТОВ ОТВЕТОВ ИИ\n"
            "========================================================================\n\n"
        )
        for i, var in enumerate(variants):
            combined_text += f"--- ВАРИАНТ {i+1} ({var['type']}) ---\n"
            if var["thinking"]:
                combined_text += f"🧠 ХОД МЫСЛИ:\n{var['thinking']}\n\n"
            combined_text += f"💬 ОТВЕТ:\n{var['answer']}\n"
            combined_text += "------------------------------------------------------------------------\n\n"
            
        file_data = combined_text.encode('utf-8')
        
        if len(variants) > 10:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                zip_file.writestr("combined_answers.txt", combined_text)
            file_bytes = zip_buffer.getvalue()
            input_file = BufferedInputFile(file_bytes, filename="combined_answers.zip")
            caption = f"📦 **Успешно объединено {len(variants)} вариантов в один ZIP-архив!**"
        else:
            input_file = BufferedInputFile(file_data, filename="combined_answers.txt")
            caption = f"📄 **Успешно объединено {len(variants)} вариантов в один текстовый файл!**"
            
        await callback.message.reply_document(
            document=input_file,
            caption=caption,
            parse_mode="Markdown"
        )

async def display_variant(message: types.Message, user_id: int, idx: int, show_thinking: bool):
    cache = user_variants[user_id]
    variant = cache["variants"][idx]
    header = f"💡 **Вариант {idx+1}/{len(cache['variants'])} ({variant['type']})**\n\n"
    thinking_text = ""
    if variant["thinking"] and show_thinking:
        thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{variant['thinking']}||\n\n"
        
    full_message = f"{header}{thinking_text}{variant['answer']}"
    if len(full_message) > 4000:
        full_message = full_message[:3900] + "\n\n⚠️ *Ответ обрезан для предпросмотра. Нажми кнопку ниже, чтобы скачать полный файл!*"
        
    has_thinking = bool(variant["thinking"])
    try:
        await message.edit_text(
            text=full_message,
            parse_mode="Markdown",
            reply_markup=get_variants_keyboard(user_id, idx, len(cache['variants']), show_thinking, has_thinking)
        )
    except Exception:
        await message.edit_text(
            text=full_message,
            reply_markup=get_variants_keyboard(user_id, idx, len(cache['variants']), show_thinking, has_thinking)
        )

# --- ЗАГРУЗКА ФАЙЛОВ ---
@dp.message(F.document)
async def handle_document(message: types.Message):
    user_id = message.from_user.id
    doc = message.document
    status_msg = await message.reply("📥 **Скачиваю и читаю файл...**")
    
    try:
        file_in_io = io.BytesIO()
        file_obj = await bot.get_file(doc.file_id)
        await bot.download_file(file_obj.file_path, file_in_io)
        file_bytes = file_in_io.getvalue()
        
        filename = doc.file_name
        ext = filename.lower().split('.')[-1]
        
        text_content = ""
        if ext == 'zip':
            text_content = extract_text_from_zip(file_bytes)
        elif ext == 'pdf':
            text_content = extract_text_from_pdf(file_bytes)
        elif ext in ['docx', 'doc']:
            text_content = extract_text_from_docx(file_bytes)
        else:
            text_content = decode_text(file_bytes)
            
        if not text_content.strip() or "[Ошибка" in text_content[:50]:
            await status_msg.edit_text(f"❌ **Не удалось извлечь текст из '{filename}'.**")
            return
            
        messages = get_user_messages(user_id)
        messages.append({
            "role": "user",
            "content": f"[Контекст пользователя из загруженного файла '{filename}']:\n\n{text_content}"
        })
        trim_context(messages)
        
        await status_msg.edit_text(
            f"📥 **Файл успешно добавлен в контекст!**\n\n"
            f"📄 **Имя:** `{filename}`\n"
            f"📏 **Размер извлеченного текста:** `{len(text_content)}` символов.\n\n"
            f"Теперь ты можешь задать ИИ любой вопрос по содержимому этого файла!",
            parse_mode="Markdown"
        )
    except Exception as e:
        await status_msg.edit_text(f"❌ **Ошибка при обработке файла:** `{str(e)}`")

# --- ОБРАБОТКА ТЕКСТА (ОСНОВНАЯ ЛОГИКА) ---
@dp.message(F.text)
async def handle_text_prompt(message: types.Message):
    user_id = message.from_user.id
    prompt = message.text
    
    settings = get_user_settings(user_id)
    messages = get_user_messages(user_id)
    
    # Детектируем, просит ли юзер файл или zip явно
    force_format = detect_file_request(prompt)
    
    messages.append({"role": "user", "content": prompt})
    trim_context(messages)
    
    status_msg = await message.reply("🧠 **ИИ думает... генерирую ответ...**")
    
    thinking_modifier = get_thinking_prompt_modifier(settings["thinking_level"])
    
    temp_messages = []
    system_prompt = (
        "Ты — самый продвинутый, сильный и незаменимый ИИ-ассистент, созданный для выполнения любых задач. "
        "Твои ответы должны быть глубокими, структурными и профессиональными. Всегда пиши на языке запроса пользователя."
    )
    if thinking_modifier:
        system_prompt += thinking_modifier
        
    temp_messages.append({"role": "system", "content": system_prompt})
    temp_messages.extend(messages)
    
    try:
        # РЕЖИМ ВАРИАНТОВ
        if settings["variants_mode"] or force_format:
            is_extra_mode = settings.get("extra_mode", False) and user_id == SUPER_ADMIN
            
            # А) Экстра Мод на 150 вариантов!
            if is_extra_mode and not force_format:
                total_variants = 150
                batch_size = 5
                parsed_variants = []
                
                await status_msg.edit_text(f"🚀 **Запуск Экстра-Мода!**\nГенерирую `{total_variants}` вариантов ответов...\n[░░░░░░░░░░] 0%")
                
                sem = asyncio.Semaphore(batch_size)
                
                async def worker(index: int):
                    async with sem:
                        temp = 0.2 + (index % 10) * 0.1  # Варьируем температуру от 0.2 до 1.1
                        p_var = list(temp_messages)
                        p_var.append({
                            "role": "system",
                            "content": f"Сгенерируй вариант №{index+1}. Твой ответ должен отличаться стилистически или аргументацией от других. Используй уникальную манеру изложения."
                        })
                        try:
                            resp = await call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p_var, temperature=temp)
                            thinking, answer = parse_thinking_and_answer(resp)
                            return {
                                "type": f"Вариант {index+1}",
                                "thinking": thinking,
                                "answer": answer,
                                "raw": resp
                            }
                        except Exception as ex:
                            logger.error(f"Ошибка в экстра варианте {index+1}: {ex}")
                            return None

                tasks = [worker(i) for i in range(total_variants)]
                completed_count = 0
                
                # Запускаем батчами, обновляем прогресс-бар
                for chunk_idx in range(0, total_variants, batch_size):
                    chunk_tasks = tasks[chunk_idx : chunk_idx + batch_size]
                    chunk_results = await asyncio.gather(*chunk_tasks)
                    
                    for res in chunk_results:
                        if res:
                            parsed_variants.append(res)
                    
                    completed_count += len(chunk_results)
                    percent = int((completed_count / total_variants) * 100)
                    filled_blocks = int(completed_count / (total_variants / 10))
                    bar = "█" * filled_blocks + "░" * (10 - filled_blocks)
                    
                    try:
                        await status_msg.edit_text(
                            f"⏳ **Генерация Экстра-Мода...**\n"
                            f"Завершено: `{completed_count}/{total_variants}` запросов\n"
                            f"Успешно получено: `{len(parsed_variants)}` вариантов\n\n"
                            f"`[{bar}] {percent}%`"
                        )
                    except Exception:
                        pass
                        
                if not parsed_variants:
                    raise RuntimeError("Не удалось сгенерировать ни одного варианта из 150.")
                    
                user_variants[user_id] = {
                    "variants": parsed_variants,
                    "current_index": 0,
                    "show_thinking": settings["thinking_level"] != "none"
                }
                
                messages.append({"role": "assistant", "content": parsed_variants[0]["raw"]})
                variant = parsed_variants[0]
                await status_msg.delete()
                
                header = f"🔥 **Экстра-Мод Вариант 1/{len(parsed_variants)}**\n\n"
                thinking_text = ""
                if variant["thinking"] and settings["thinking_level"] != "none":
                    thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{variant['thinking']}||\n\n"
                    
                await message.reply(
                    text=f"{header}{thinking_text}{variant['answer']}",
                    parse_mode="Markdown",
                    reply_markup=get_variants_keyboard(user_id, 0, len(parsed_variants), settings["thinking_level"] != "none", bool(variant["thinking"]))
                )
            
            # Б) Обычный режим вариантов (3 варианта) или принудительная выгрузка
            else:
                p1 = list(temp_messages)
                p2 = list(temp_messages)
                p2.append({"role": "system", "content": "ВАЖНО: Будь строго аналитичен, используй таблицы, списки и жесткую логику."})
                p3 = list(temp_messages)
                p3.append({"role": "system", "content": "ВАЖНО: Напиши развернуто, используй метафоры, прояви креативность."})
                
                tasks = [
                    call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p1, temperature=0.7),
                    call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p2, temperature=0.2),
                    call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p3, temperature=1.0)
                ]
                
                raw_responses = await asyncio.gather(*tasks, return_exceptions=True)
                parsed_variants = []
                labels = ["Баланс", "Аналитика", "Креатив"]
                
                for idx, resp in enumerate(raw_responses):
                    if isinstance(resp, Exception):
                        continue
                    thinking, answer = parse_thinking_and_answer(resp)
                    parsed_variants.append({
                        "type": labels[idx],
                        "thinking": thinking,
                        "answer": answer,
                        "raw": resp
                    })
                    
                if not parsed_variants:
                    raise RuntimeError("Все попытки генерации вариантов провалились.")
                    
                user_variants[user_id] = {
                    "variants": parsed_variants,
                    "current_index": 0,
                    "show_thinking": settings["thinking_level"] != "none"
                }
                
                messages.append({"role": "assistant", "content": parsed_variants[0]["raw"]})
                variant = parsed_variants[0]
                total_len = len(variant["answer"])
                
                # ЕСЛИ ПРИНУДИТЕЛЬНО ПРОСЯТ ZIP-АРХИВ
                if force_format == "zip":
                    await status_msg.delete()
                    # Собираем ZIP в памяти
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
                        for idx, v in enumerate(parsed_variants):
                            content = ""
                            if v["thinking"]:
                                content += f"🧠 ХОД МЫСЛИ:\n{v['thinking']}\n\n"
                            content += f"💬 ОТВЕТ:\n{v['answer']}"
                            zip_file.writestr(f"variant_{idx+1}_{v['type']}.txt", content)
                            
                    file_bytes = zip_buffer.getvalue()
                    input_file = BufferedInputFile(file_bytes, filename="ai_answers_archive.zip")
                    kb = get_variants_keyboard(user_id, 0, len(parsed_variants), False, bool(variant["thinking"]))
                    await message.reply_document(
                        document=input_file,
                        caption="📦 **Архив со всеми вариантами ответов успешно сгенерирован по твоему запросу!**",
                        reply_markup=kb
                    )
                # ЕСЛИ ПРИНУДИТЕЛЬНО ИЛИ ПО РАЗМЕРУ > 3500 ТРЕБУЕТСЯ ФАЙЛ
                elif force_format == "file" or total_len > 3500:
                    await status_msg.delete()
                    full_text = ""
                    if variant["thinking"]:
                        full_text += f"🧠 ХОД МЫСЛИ ИИ:\n{variant['thinking']}\n\n====================\n\n"
                    full_text += f"💬 ОТВЕТ ИИ ({variant['type']}):\n{variant['answer']}"
                    
                    file_data = full_text.encode('utf-8')
                    input_file = BufferedInputFile(file_data, filename="ai_response.txt")
                    kb = get_variants_keyboard(user_id, 0, len(parsed_variants), False, bool(variant["thinking"]))
                    
                    await message.reply_document(
                        document=input_file,
                        caption=f"📄 **Ответ отправлен файлом (размер: {total_len} символов) по запросу.** Используй навигацию ниже для просмотра других вариантов:",
                        reply_markup=kb
                    )
                else:
                    await status_msg.delete()
                    header = f"💡 **Вариант 1/{len(parsed_variants)} ({variant['type']})**\n\n"
                    thinking_text = ""
                    if variant["thinking"] and settings["thinking_level"] != "none":
                        thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{variant['thinking']}||\n\n"
                        
                    await message.reply(
                        text=f"{header}{thinking_text}{variant['answer']}",
                        parse_mode="Markdown",
                        reply_markup=get_variants_keyboard(user_id, 0, len(parsed_variants), settings["thinking_level"] != "none", bool(variant["thinking"]))
                    )
                    
        # ОДИНОЧНЫЙ РЕЖИМ (Без вариантов)
        else:
            raw_response = await call_openrouter_api(OPENROUTER_API_KEY, settings["model"], temp_messages, temperature=0.7)
            messages.append({"role": "assistant", "content": raw_response})
            thinking, answer = parse_thinking_and_answer(raw_response)
            total_len = len(answer)
            
            if total_len > 3500:
                await status_msg.delete()
                full_text = ""
                if thinking:
                    full_text += f"🧠 ХОД МЫСЛИ ИИ:\n{thinking}\n\n====================\n\n"
                full_text += f"💬 ОТВЕТ ИИ:\n{answer}"
                file_data = full_text.encode('utf-8')
                input_file = BufferedInputFile(file_data, filename="ai_response.txt")
                await message.reply_document(
                    document=input_file,
                    caption=f"📝 **Ответ превышает 3500 символов ({total_len}).** Сохранено в файл!"
                )
            else:
                await status_msg.delete()
                thinking_text = ""
                if thinking and settings["thinking_level"] != "none":
                    thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{thinking}||\n\n"
                await message.reply(text=f"{thinking_text}{answer}", parse_mode="Markdown")
                
    except Exception as e:
        logger.error(f"Фатальная ошибка обработки: {e}\n{traceback.format_exc()}")
        await status_msg.edit_text("❌ Произошел сбой при работе с ИИ. Пожалуйста, попробуйте еще раз.")

async def main():
    logger.info("Запуск Telegram-бота...")
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
