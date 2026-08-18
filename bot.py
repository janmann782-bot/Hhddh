import os
import io
import re
import json
import logging
import asyncio
import zipfile
import traceback
from typing import List, Dict, Any, Optional

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# Для работы с Telegram
from aiogram import Bot, Dispatcher, types, F, BaseMiddleware
from aiogram.filters import Command
from aiogram.types import InlineKeyboardButton, InlineKeyboardMarkup, BufferedInputFile
from aiogram.utils.keyboard import InlineKeyboardBuilder
from aiogram.fsm.storage.memory import MemoryStorage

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
# Разрешенные ID пользователей (Whitelist)
ALLOWED_USERS = {2046462689, 7787565361, 6115517123}

# Настройки OpenRouter по умолчанию
OPENROUTER_URL = "https://openrouter.ai/api/v1/chat/completions"
DEFAULT_MODEL = "google/gemini-2.5-flash"  # Дефолтная модель с контекстом 1M+ токенов
FALLBACK_MODEL = "anthropic/claude-3-haiku" # Резервная модель на случай сбоя

# Модели для циклического переключения и быстрого выбора (доступно только пользователю 7787565361)
MODELS_LIST = [
    "google/gemini-2.5-flash",
    "deepseek/deepseek-r1:free",
    "meta-llama/llama-3.1-70b-instruct",
    "anthropic/claude-3.5-sonnet",
    "openai/gpt-4o-mini",
    "google/gemini-2.5-pro"
]

# Примерный лимит контекста в символах (256к токенов ≈ 1,000,000 символов)
MAX_CONTEXT_CHARS = 1000000

# Максимальное количество попыток повторного запроса при ошибке API
MAX_API_RETRIES = 5
RETRY_DELAY_BASE = 1.5  # Базовая задержка для экспоненциального бэкоффа



def save_key_to_env(key_name: str, value: str):
    """Обновляет значение ключа в файле .env или создает его."""
    env_lines = []
    updated = False
    env_path = ".env"
    
    if os.path.exists(env_path):
        with open(env_path, "r", encoding="utf-8") as f:
            lines = f.readlines()
        for line in lines:
            if line.strip().startswith(f"{key_name}="):
                env_lines.append(f'{key_name}="{value}"\n')
                updated = True
            else:
                env_lines.append(line)
    
    if not updated:
        env_lines.append(f'{key_name}="{value}"\n')
        
    with open(env_path, "w", encoding="utf-8") as f:
        f.writelines(env_lines)


# --- МИДЛВАРЬ ДЛЯ БЕЛОГО СПИСКА (WHITELIST) ---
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
            # Полное игнорирование посторонних пользователей
            logger.warning(f"Игнорируем запрос от неавторизованного пользователя ID: {user_id}")
            return


# --- ХРАНИЛИЩЕ НАСТРОЕК И КОНТЕКСТА В ПАМЯТИ ---
user_settings = {} # user_id -> dict
user_context = {}  # user_id -> list of messages
user_variants = {} # user_id -> dict (текущие сгенерированные варианты ответов)

def get_user_settings(user_id: int) -> dict:
    if user_id not in user_settings:
        user_settings[user_id] = {
            "model": DEFAULT_MODEL,
            "variants_mode": True,  # Режим нескольких вариантов по умолчанию включен
            "thinking_level": "medium",  # none, medium, high
        }
    return user_settings[user_id]

def get_user_messages(user_id: int) -> list:
    if user_id not in user_context:
        user_context[user_id] = []
    return user_context[user_id]

def clear_user_messages(user_id: int):
    user_context[user_id] = []

def trim_context(messages: list) -> list:
    """Усекает контекст, если он превышает лимит символов, сохраняя системный промпт."""
    total_len = sum(len(msg.get("content", "")) for msg in messages)
    if total_len <= MAX_CONTEXT_CHARS:
        return messages
    
    logger.info(f"Превышен лимит контекста ({total_len} символов). Усекаем историю...")
    
    # Сохраняем системное сообщение, если оно есть на первом месте
    system_msg = None
    if messages and messages[0].get("role") == "system":
        system_msg = messages[0]
        messages = messages[1:]
        
    # Удаляем самые старые сообщения, пока не влезем в лимит
    while messages and sum(len(msg.get("content", "")) for msg in messages) > (MAX_CONTEXT_CHARS - 10000):
        messages.pop(0)
        
    if system_msg:
        messages.insert(0, system_msg)
        
    return messages


# --- ПАРСЕРЫ ФАЙЛОВ ---
def extract_text_from_pdf(file_bytes: bytes) -> str:
    if not pypdf:
        return "[Ошибка: библиотека pypdf не установлена на сервере]"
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
        logger.error(f"Ошибка чтения PDF: {e}")
        return f"[Ошибка чтения PDF-файла: {e}]"

def extract_text_from_docx(file_bytes: bytes) -> str:
    if not docx:
        return "[Ошибка: библиотека python-docx не установлена на сервере]"
    try:
        docx_file = io.BytesIO(file_bytes)
        doc = docx.Document(docx_file)
        text = [p.text for p in doc.paragraphs if p.text]
        # Извлекаем также таблицы
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                if row_text:
                    text.append(row_text)
        return "\n".join(text)
    except Exception as e:
        logger.error(f"Ошибка чтения DOCX: {e}")
        return f"[Ошибка чтения DOCX-файла: {e}]"

def extract_text_from_zip(file_bytes: bytes) -> str:
    try:
        zip_file = io.BytesIO(file_bytes)
        extracted_texts = []
        with zipfile.ZipFile(zip_file, 'r') as z:
            for file_info in z.infolist():
                if file_info.is_dir():
                    continue
                filename = file_info.filename
                # Игнорируем скрытые и системные файлы
                if filename.startswith('__MACOSX') or filename.split('/')[-1].startswith('.'):
                    continue
                
                try:
                    with z.open(file_info) as f:
                        content = f.read()
                        
                    # Определяем тип файла по расширению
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
                        extracted_texts.append(f"📦 Файл в архиве: {filename} (пропущен, неподдерживаемый бинарный формат)\n")
                except Exception as e:
                    extracted_texts.append(f"📦 Ошибка распаковки файла {filename} в архиве: {e}\n")
                    
        return "\n====================\n".join(extracted_texts)
    except Exception as e:
        logger.error(f"Ошибка распаковки ZIP: {e}")
        return f"[Ошибка распаковки ZIP-архива: {e}]"

def decode_text(content: bytes) -> str:
    """Пробует декодировать текст с использованием разных кодировок."""
    for encoding in ['utf-8', 'utf-8-sig', 'windows-1251', 'latin-1', 'cp866']:
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            continue
    return content.decode('utf-8', errors='replace')


# --- КЛИЕНТ OPENROUTER С ТИХИМИ ПОВТОРАМИ ---
async def call_openrouter_api(api_key: str, model: str, messages: list, temperature: float = 0.7) -> str:
    """Делает запрос к OpenRouter с экспоненциальным бэкоффом при ошибках."""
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
    
    # Для моделей глубоких размышлений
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


# --- ПАРСИНГ "ДУМКИ" ---
def parse_thinking_and_answer(raw_text: str) -> tuple:
    """Вычленяет блоки размышлений ИИ из текста."""
    thinking_patterns = [
        r"<thinking>(.*?)</thinking>",
        r"<thought>(.*?)</thought>",
        r"🧠\s*Размышления:(.*?)(?=💬\\s*Ответ:|$)",
        r"🧠\s*Ход мысли:(.*?)(?=💬\\s*Ответ:|$)"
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
    """Возвращает системную инструкцию для генерации хода мыслей."""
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
    
    # 🌟 ТРЕБОВАНИЕ: Модель в меню настроек доступна ТОЛЬКО для пользователя 7787565361
    if user_id == 7787565361:
        kb.button(text=f"🤖 Модель: {settings['model'].split('/')[-1]}", callback_data="choose_model")
    
    kb.button(text="🧹 Очистить историю", callback_data="clear_history")
    
    kb.adjust(1, 1, 1, 1)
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
    
    if has_thinking:
        th_btn_text = "🙈 Скрыть размышления" if show_thinking else "👁️ Показать размышления"
        kb.button(text=th_btn_text, callback_data=f"var_toggle_th_{current_idx}_{int(show_thinking)}")
        
    kb.button(text="💾 Скачать этот вариант как файл", callback_data=f"var_download_{current_idx}")
    kb.adjust(3, 1, 1)
    return kb.as_markup()


# --- СТАРТ БОТА И ХЕНДЛЕРЫ ---
# Токен бота и OpenRouter API Ключ берутся из переменных окружения
API_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
OPENROUTER_API_KEY = os.getenv("OPENROUTER_API_KEY")

if not API_TOKEN:
    raise ValueError("Пожалуйста, установите переменную окружения TELEGRAM_BOT_TOKEN")
if not OPENROUTER_API_KEY:
    raise ValueError("Пожалуйста, установите переменную окружения OPENROUTER_API_KEY")

bot = Bot(token=API_TOKEN)
dp = Dispatcher(storage=MemoryStorage())
dp.update.middleware(WhitelistMiddleware())


@dp.message(Command("start"))
async def cmd_start(message: types.Message):
    user_id = message.from_user.id
    logger.info(f"Пользователь {user_id} запустил бота.")
    
    get_user_settings(user_id) # Инициализируем дефолтные настройки
    
    welcome_text = (
        "🤖 **Привет! Я твой личный супер-ИИ бот нового поколения!**\n\n"
        "🔥 **Мои ключевые фичи:**\n"
        "1. **Загрузка любых файлов без ограничений** — кидай текстовые файлы, PDF, Word (DOCX) или ZIP-архивы. Бот всё прочитает, распакует в памяти и запишет в контекст ИИ!\n"
        "2. **Огромный контекст на 256k токенов** — ИИ помнит гигантские объемы информации и ведет диалог на их основе.\n"
        "3. **Режимы «Думки» (Мышления)** — 3 уровня мыслительного процесса: ИИ детально анализирует и показывает ход мысли в скрытом спойлере!\n"
        "4. **Режим «НЕСКОЛЬКО ВАРИАНТОВ»** — генерирует параллельно 3 разных ответа (Сбалансированный, Аналитический, Креативный), между которыми можно переключаться кнопками!\n"
        "5. **Умная выдача файлов** — если ответ превышает 3500 символов, бот незаметно для тебя упакует его в красивый текстовый файл.\n"
        "6. **Полная стабильность** — авто-повтор запросов при сбоях ИИ. Никаких ошибок в чате!\n\n"
        "⚙️ Отправь `/settings` для настройки бота."
    )
    
    # Добавляем инфо о команде /model только для 7787565361
    if user_id == 7787565361:
        welcome_text += "\n\n👑 **Панель Администратора:** Тебе доступна специальная команда `/model` для мгновенной смены любой ИИ-модели!"
        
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
    await message.reply("🧹 **Контекст беседы и история успешно очищены!** ИИ готов к новым задачам с чистого листа.")


# 🌟 ТРЕБОВАНИЕ: Команда /model доступна СТРОГО только пользователю 7787565361
@dp.message(Command("model"))
async def cmd_model(message: types.Message):
    user_id = message.from_user.id
    
    # Проверка на суперадмина
    if user_id != 7787565361:
        # Для других Whitelist пользователей пишем вежливый отказ
        await message.reply("⚠️ **Изменение модели разрешено только главному администратору (ID: 7787565361).**")
        return
        
    args = message.text.split(maxsplit=1)
    if len(args) > 1:
        new_model = args[1].strip()
        
        # Простая проверка формата ID модели OpenRouter
        if "/" not in new_model:
            await message.reply(
                "❌ **Неверный формат ID модели.**\n\n"
                "ID модели на OpenRouter должен быть вида `автор/модель`.\n"
                "Например: `openai/gpt-4o` или `deepseek/deepseek-r1`.",
                parse_mode="Markdown"
            )
            return
            
        settings = get_user_settings(user_id)
        settings["model"] = new_model
        await message.reply(f"✅ **Модель успешно обновлена на:** `{new_model}`", parse_mode="Markdown")
    else:
        # Без параметров - показываем меню с инлайн кнопками предустановленных моделей
        settings = get_user_settings(user_id)
        current_model = settings["model"]
        
        kb = InlineKeyboardBuilder()
        for m in MODELS_LIST:
            short_name = m.split('/')[-1]
            kb.button(text=f"🤖 {short_name}", callback_data=f"set_model_{m}")
        kb.adjust(2)
        
        await message.reply(
            f"🤖 **Управление ИИ-моделями (Доступно только тебе, хозяин!)**\n\n"
            f"Текущая активная модель: `{current_model}`\n\n"
            f"Ты можешь нажать на одну из кнопок ниже или задать **абсолютно любую** модель из каталога OpenRouter командой:\n"
            f"`/model автор/модель`\n\n"
            f"Например: `/model google/gemini-2.5-pro`",
            parse_mode="Markdown",
            reply_markup=kb.as_markup()
        )


# 🌟 ТРЕБОВАНИЕ: Команда /setkey для смены OpenRouter API-ключа "на лету" доступна СТРОГО только пользователю 7787565361
@dp.message(Command("setkey"))
async def cmd_setkey(message: types.Message):
    user_id = message.from_user.id
    
    # Проверка на суперадмина
    if user_id != 7787565361:
        await message.reply("⚠️ **Изменение API ключа разрешено только главному администратору (ID: 7787565361).**")
        return
        
    args = message.text.split(maxsplit=1)
    if len(args) > 1:
        new_key = args[1].strip()
        
        # Простая валидация ключа
        if not new_key.startswith("sk-or-"):
            await message.reply("⚠️ **Предупреждение:** Ключ OpenRouter обычно начинается с `sk-or-...`. Убедись, что ключ правильный!")
            
        global OPENROUTER_API_KEY
        OPENROUTER_API_KEY = new_key
        
        # Сохраняем в .env
        try:
            save_key_to_env("OPENROUTER_API_KEY", new_key)
            await message.reply(
                "✅ **API Ключ OpenRouter успешно обновлен!**\n\n"
                "Новый ключ применен в оперативной памяти и записан в конфигурационный файл `.env`.",
                parse_mode="Markdown"
            )
        except Exception as e:
            logger.error(f"Ошибка сохранения ключа в .env: {e}")
            await message.reply(
                f"✅ **API Ключ применен в памяти**, но при сохранении в `.env` возникла ошибка: `{e}`.",
                parse_mode="Markdown"
            )
    else:
        await message.reply(
            "🔑 **Смена API Ключа OpenRouter (Только для тебя, хозяин!)**\n\n"
            "Чтобы обновить ключ, введи команду вместе с новым ключом:\n"
            "`/setkey sk-or-v1-ваш-новый-ключ`",
            parse_mode="Markdown"
        )



# --- ОБРАБОТКА CALLBACK КНОПОК НАСТРОЕК ---
@dp.callback_query(F.data == "toggle_variants")
async def cb_toggle_variants(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    settings = get_user_settings(user_id)
    settings["variants_mode"] = not settings["variants_mode"]
    
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    await callback.answer(f"Режим нескольких вариантов {'ВКЛЮЧЕН' if settings['variants_mode'] else 'ВЫКЛЮЧЕН'}")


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
    await callback.answer(f"Уровень размышлений изменен на: {th_names[next_level]}")


# 🌟 ТРЕБОВАНИЕ: Изменение модели через меню настроек доступно только для 7787565361
@dp.callback_query(F.data == "choose_model")
async def cb_choose_model(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    
    if user_id != 7787565361:
        await callback.answer("❌ Смена модели разрешена только главному администратору!", show_alert=True)
        return
        
    settings = get_user_settings(user_id)
    curr_model = settings["model"]
    curr_idx = MODELS_LIST.index(curr_model) if curr_model in MODELS_LIST else 0
    next_model = MODELS_LIST[(curr_idx + 1) % len(MODELS_LIST)]
    settings["model"] = next_model
    
    await callback.message.edit_reply_markup(reply_markup=get_settings_keyboard(user_id))
    await callback.answer(f"Выбрана модель: {next_model.split('/')[-1]}")


# 🌟 ТРЕБОВАНИЕ: Обработчик быстрого выбора моделей по кнопкам (доступно только для 7787565361)
@dp.callback_query(F.data.startswith("set_model_"))
async def cb_set_model(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    
    if user_id != 7787565361:
        await callback.answer("❌ Изменять модель разрешено только пользователю 7787565361!", show_alert=True)
        return
        
    new_model = callback.data[len("set_model_"):]
    settings = get_user_settings(user_id)
    settings["model"] = new_model
    
    kb = InlineKeyboardBuilder()
    for m in MODELS_LIST:
        short_name = m.split('/')[-1]
        kb.button(text=f"🤖 {short_name}", callback_data=f"set_model_{m}")
    kb.adjust(2)
    
    await callback.message.edit_text(
        f"🤖 **Управление ИИ-моделями (Доступно только тебе, хозяин!)**\n\n"
        f"Текущая активная модель: `{new_model}`\n\n"
        f"Модель успешно обновлена! Ты также можешь задать абсолютно любую модель командой:\n"
        f"`/model автор/модель`",
        parse_mode="Markdown",
        reply_markup=kb.as_markup()
    )
    await callback.answer(f"Модель изменена на {new_model.split('/')[-1]}")


@dp.callback_query(F.data == "clear_history")
async def cb_clear_history(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    clear_user_messages(user_id)
    user_variants.pop(user_id, None)
    await callback.answer("🧹 История общения очищена!")
    await callback.message.answer("🧹 **Контекст общения очищен.**")


@dp.callback_query(F.data == "noop")
async def cb_noop(callback: types.CallbackQuery):
    await callback.answer()


# --- ОБРАБОТКА НАВИГАЦИИ ПО ВАРИАНТАМ ОТВЕТОВ ---
@dp.callback_query(F.data.startswith("var_"))
async def cb_manage_variants(callback: types.CallbackQuery):
    user_id = callback.from_user.id
    data = callback.data
    
    if user_id not in user_variants:
        await callback.answer("⚠️ Варианты ответа устарели или были удалены. Повтори запрос.", show_alert=True)
        return
        
    cache = user_variants[user_id]
    variants = cache["variants"]
    current_idx = cache["current_index"]
    show_thinking = cache.get("show_thinking", False)
    
    # 1. Листание вперед/назад
    if data.startswith("var_prev_") or data.startswith("var_next_"):
        new_idx = int(data.split("_")[-1])
        if data.startswith("var_prev_"):
            new_idx -= 1
        else:
            new_idx += 1
            
        if 0 <= new_idx < len(variants):
            cache["current_index"] = new_idx
            # Обновляем сообщение с новым вариантом
            await display_variant(callback.message, user_id, new_idx, show_thinking)
        await callback.answer()
        
    # 2. Показать/скрыть размышления
    elif data.startswith("var_toggle_th_"):
        # Формат: var_toggle_th_{idx}_{is_currently_shown}
        parts = data.split("_")
        idx = int(parts[3])
        currently_shown = bool(int(parts[4]))
        
        cache["show_thinking"] = not currently_shown
        await display_variant(callback.message, user_id, idx, not currently_shown)
        await callback.answer()
        
    # 3. Принудительное скачивание в файл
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
        await callback.answer("Файл отправлен!")


async def display_variant(message: types.Message, user_id: int, idx: int, show_thinking: bool):
    """Обновляет текст сообщения под выбранный вариант ответа."""
    cache = user_variants[user_id]
    variant = cache["variants"][idx]
    
    header = f"💡 **Вариант {idx+1}/{len(cache['variants'])} ({variant['type']})**\n\n"
    
    thinking_text = ""
    if variant["thinking"] and show_thinking:
        thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{variant['thinking']}||\n\n"
        
    answer_text = variant["answer"]
    
    full_message = f"{header}{thinking_text}{answer_text}"
    
    # Ограничение Telegram на отправку сообщений (4096 символов)
    if len(full_message) > 4000:
        full_message = full_message[:3900] + "\n\n⚠️ *Ответ обрезан для предпросмотра. Полный ответ доступен для скачивания по кнопке ниже!*"
        
    has_thinking = bool(variant["thinking"])
    
    try:
        await message.edit_text(
            text=full_message,
            parse_mode="Markdown",
            reply_markup=get_variants_keyboard(user_id, idx, len(cache['variants']), show_thinking, has_thinking)
        )
    except Exception as e:
        logger.error(f"Ошибка обновления сообщения варианта: {e}")
        # Если Markdown сломал разметку, пробуем отправить простым текстом
        await message.edit_text(
            text=full_message,
            reply_markup=get_variants_keyboard(user_id, idx, len(cache['variants']), show_thinking, has_thinking)
        )


# --- ОБРАБОТКА ЗАГРУЗКИ ФАЙЛОВ ---
@dp.message(F.document)
async def handle_document(message: types.Message):
    user_id = message.from_user.id
    doc = message.document
    
    status_msg = await message.reply("📥 **Скачиваю и читаю файл...**")
    
    try:
        # Скачиваем файл в байты в память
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
            # Считаем файл текстовым
            text_content = decode_text(file_bytes)
            
        if not text_content.strip() or "[Ошибка" in text_content[:50]:
            await status_msg.edit_text(f"❌ **Не удалось извлечь полезный текст из файла '{filename}'.** Возможно, файл поврежден или пуст.")
            return
            
        # Добавляем содержимое файла в контекст пользователя
        messages = get_user_messages(user_id)
        messages.append({
            "role": "user",
            "content": f"[Контекст пользователя из загруженного файла '{filename}']:\n\n{text_content}"
        })
        
        # Обрезаем контекст, если он стал больше 256к токенов
        trim_context(messages)
        
        await status_msg.edit_text(
            f"📥 **Файл успешно добавлен в контекст!**\n\n"
            f"📄 **Имя:** `{filename}`\n"
            f"📏 **Размер извлеченного текста:** `{len(text_content)}` символов.\n\n"
            f"Теперь ты можешь задать ИИ любой вопрос по содержимому этого файла!",
            parse_mode="Markdown"
        )
        
    except Exception as e:
        logger.error(f"Ошибка обработки документа: {e}\n{traceback.format_exc()}")
        await status_msg.edit_text(f"❌ **Ошибка при обработке файла:** `{str(e)}`")


# --- ОБРАБОТКА ТЕКСТОВЫХ ЗАПРОСОВ (ОСНОВНАЯ ЛОГИКА) ---
@dp.message(F.text)
async def handle_text_prompt(message: types.Message):
    user_id = message.from_user.id
    prompt = message.text
    
    settings = get_user_settings(user_id)
    messages = get_user_messages(user_id)
    
    # Добавляем запрос пользователя в историю
    messages.append({"role": "user", "content": prompt})
    trim_context(messages)
    
    status_msg = await message.reply("🧠 **ИИ думает... генерирую ответ...**")
    
    # Получаем модификатор системного промпта в зависимости от уровня "думки"
    thinking_modifier = get_thinking_prompt_modifier(settings["thinking_level"])
    
    # Копируем историю, чтобы временно добавить системные инструкции, не засоряя постоянную историю
    temp_messages = []
    
    # Задаем системные инструкции в зависимости от модели
    system_prompt = (
        "Ты — самый продвинутый, сильный и незаменимый ИИ-ассистент, созданный для выполнения любых задач. "
        "Твои ответы должны быть глубокими, структурными и профессиональными. Всегда пиши на языке запроса пользователя."
    )
    
    if thinking_modifier:
        system_prompt += thinking_modifier
        
    temp_messages.append({"role": "system", "content": system_prompt})
    temp_messages.extend(messages)
    
    try:
        # Проверяем, включен ли режим "Несколько вариантов"
        if settings["variants_mode"]:
            # Генерируем 3 варианта параллельно!
            # Вариант 1: Сбалансированный
            # Вариант 2: Аналитический, фактологический
            # Вариант 3: Креативный, подробный
            
            # Строим индивидуальные промпты для вариантов
            p1 = list(temp_messages) # Balance
            
            p2 = list(temp_messages) # Analytical
            p2.append({"role": "system", "content": "ВАЖНО: Будь предельно структурированным, строгим, аналитическим и кратким. Опирайся исключительно на твердые факты."})
            
            p3 = list(temp_messages) # Creative
            p3.append({"role": "system", "content": "ВАЖНО: Предложи нестандартное, глубокое и развернутое решение, разбери неочевидные детали и креативные подходы."})
            
            # Запускаем параллельные асинхронные запросы к OpenRouter
            tasks = [
                call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p1, temperature=0.7),
                call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p2, temperature=0.2),
                call_openrouter_api(OPENROUTER_API_KEY, settings["model"], p3, temperature=1.0)
            ]
            
            raw_responses = await asyncio.gather(*tasks, return_exceptions=True)
            
            parsed_variants = []
            types_labels = ["Баланс", "Аналитика", "Креатив"]
            
            for idx, resp in enumerate(raw_responses):
                if isinstance(resp, Exception):
                    logger.error(f"Ошибка при генерации варианта {idx+1}: {resp}")
                    continue
                
                thinking, answer = parse_thinking_and_answer(resp)
                parsed_variants.append({
                    "type": types_labels[idx],
                    "thinking": thinking,
                    "answer": answer,
                    "raw": resp
                })
                
            if not parsed_variants:
                raise RuntimeError("Не удалось сгенерировать ни одного варианта ответа из-за ошибок API.")
                
            # Сохраняем в кеш вариантов
            user_variants[user_id] = {
                "variants": parsed_variants,
                "current_index": 0,
                "show_thinking": settings["thinking_level"] != "none"
            }
            
            # Записываем первый (Баланс) вариант ответа в историю бота для поддержания контекста диалога
            messages.append({"role": "assistant", "content": parsed_variants[0]["raw"]})
            
            # Отправляем первый вариант
            variant = parsed_variants[0]
            
            # Требование: "Ответ > 3500 символов? Кидает ответ файлом"
            total_answer_len = len(variant["answer"])
            if total_answer_len > 3500:
                await status_msg.delete()
                
                # Отправляем файл
                full_text = ""
                if variant["thinking"]:
                    full_text += f"🧠 ХОД МЫСЛИ ИИ:\n{variant['thinking']}\n\n====================\n\n"
                full_text += f"💬 ОТВЕТ ИИ ({variant['type']}):\n{variant['answer']}"
                
                file_data = full_text.encode('utf-8')
                input_file = BufferedInputFile(file_data, filename="ai_long_response.txt")
                
                # Создаем кнопки навигации, даже если первый ответ ушел файлом
                kb = get_variants_keyboard(user_id, 0, len(parsed_variants), False, bool(variant["thinking"]))
                
                await message.reply_document(
                    document=input_file,
                    caption=f"📝 **Ответ превышает 3500 символов ({total_answer_len}).** Он автоматически сохранен в файл!\n\nИспользуй кнопки ниже для переключения на другие варианты.",
                    reply_markup=kb
                )
            else:
                await status_msg.delete()
                # Выводим текстовое сообщение со встроенным спойлером для хода мыслей
                header = f"💡 **Вариант 1/{len(parsed_variants)} ({variant['type']})**\n\n"
                thinking_text = ""
                if variant["thinking"] and settings["thinking_level"] != "none":
                    thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{variant['thinking']}||\n\n"
                
                await message.reply(
                    text=f"{header}{thinking_text}{variant['answer']}",
                    parse_mode="Markdown",
                    reply_markup=get_variants_keyboard(user_id, 0, len(parsed_variants), settings["thinking_level"] != "none", bool(variant["thinking"]))
                )
                
        else:
            # Одиночный режим генерации
            raw_response = await call_openrouter_api(OPENROUTER_API_KEY, settings["model"], temp_messages, temperature=0.7)
            messages.append({"role": "assistant", "content": raw_response})
            
            thinking, answer = parse_thinking_and_answer(raw_response)
            
            total_answer_len = len(answer)
            if total_answer_len > 3500:
                await status_msg.delete()
                
                full_text = ""
                if thinking:
                    full_text += f"🧠 ХОД МЫСЛИ ИИ:\n{thinking}\n\n====================\n\n"
                full_text += f"💬 ОТВЕТ ИИ:\n{answer}"
                
                file_data = full_text.encode('utf-8')
                input_file = BufferedInputFile(file_data, filename="ai_response.txt")
                
                await message.reply_document(
                    document=input_file,
                    caption=f"📝 **Ответ превышает 3500 символов ({total_answer_len}).** Сохранено в файл!"
                )
            else:
                await status_msg.delete()
                
                thinking_text = ""
                if thinking and settings["thinking_level"] != "none":
                    thinking_text = f"🧠 **Ход мыслей ИИ:**\n||{thinking}||\n\n"
                    
                await message.reply(
                    text=f"{thinking_text}{answer}",
                    parse_mode="Markdown"
                )
                
    except Exception as e:
        logger.error(f"Фатальная ошибка обработки запроса: {e}\n{traceback.format_exc()}")
        await status_msg.edit_text("❌ Извини, произошел технический сбой на стороне нейросети. Попробуй отправить запрос еще раз.")


# --- ЗАПУСК БОТА ---
async def main():
    logger.info("Запуск Telegram-бота...")
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
