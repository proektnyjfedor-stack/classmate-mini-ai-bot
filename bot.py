import os
import base64
import tempfile

from dotenv import load_dotenv
from telegram import (
    Update,
    ReplyKeyboardMarkup,
    KeyboardButton,
)
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters,
)
from openai import OpenAI

import PyPDF2
import docx  # python-docx

# ---------- КОНФИГ ----------

FREE_MESSAGES_PER_USER = 20      # сколько бесплатных сообщений даём
MAX_HISTORY_TURNS = 6            # сколько последних реплик диалога хранить

# Режимы бота
MODE_CHAT = "chat"
MODE_SCHOOL = "school"
MODE_REWRITE = "rewrite"
MODE_IDEAS = "ideas"
MODE_SHORT = "short"
MODE_TRANSLATE = "translate"
MODE_MATH = "math"
MODE_BIO = "bio"
MODE_GEO = "geo"
MODE_HISTORY = "history"
MODE_PHYS = "phys"

# Подписи кнопок
BTN_SCHOOL = "🧠 Объяснить тему"
BTN_REWRITE = "✍️ Переписать текст"
BTN_IDEAS = "💡 Придумать идеи"
BTN_SHORT = "⚡ Краткий ответ"
BTN_TRANSLATE = "🌍 Переводчик"
BTN_CHAT = "🎓 Обычный режим"

# Память в RAM: user_id -> {mode, count, history}
# history: список словарей {"role": "user"/"assistant", "content": "..."}
user_state: dict[int, dict] = {}

# ---------- ЗАГРУЗКА .env И КЛИЕНТ OpenAI ----------

load_dotenv()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")

if not TELEGRAM_BOT_TOKEN:
    raise RuntimeError("Не найден TELEGRAM_BOT_TOKEN в .env")
if not OPENAI_API_KEY:
    raise RuntimeError("Не найден OPENAI_API_KEY в .env")

client = OpenAI(api_key=OPENAI_API_KEY)


# ---------- ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ----------

def get_keyboard() -> ReplyKeyboardMarkup:
    """Клавиатура с основными режимами."""
    keyboard = [
        [KeyboardButton(BTN_SCHOOL), KeyboardButton(BTN_REWRITE)],
        [KeyboardButton(BTN_IDEAS), KeyboardButton(BTN_SHORT)],
        [KeyboardButton(BTN_TRANSLATE), KeyboardButton(BTN_CHAT)],
    ]
    return ReplyKeyboardMarkup(
        keyboard,
        resize_keyboard=True,
        one_time_keyboard=False,
    )


def ensure_user_state(user_id: int) -> None:
    if user_id not in user_state:
        user_state[user_id] = {
            "mode": MODE_CHAT,
            "count": 0,
            "history": [],
        }


def get_user_mode(user_id: int) -> str:
    ensure_user_state(user_id)
    return user_state[user_id]["mode"]


def set_user_mode(user_id: int, mode: str) -> None:
    ensure_user_state(user_id)
    user_state[user_id]["mode"] = mode
    # при смене режима очищаем историю, чтобы не мешалась
    user_state[user_id]["history"] = []


def inc_user_count(user_id: int) -> int:
    ensure_user_state(user_id)
    user_state[user_id]["count"] += 1
    return user_state[user_id]["count"]


def add_history(user_id: int, role: str, content: str) -> None:
    """Сохраняем сообщение в историю пользователя."""
    ensure_user_state(user_id)
    history = user_state[user_id]["history"]
    history.append({"role": role, "content": content})
    # обрезаем историю, чтобы она не разрасталась
    excess = len(history) - MAX_HISTORY_TURNS * 2
    if excess > 0:
        del history[0:excess]


def get_history_messages(user_id: int):
    ensure_user_state(user_id)
    return user_state[user_id]["history"]


def extract_text_from_file(path: str, ext: str) -> str:
    """Читаем текст из PDF / DOCX / TXT (упрощённо)."""
    ext = ext.lower()
    text = ""

    try:
        if ext.endswith(".pdf"):
            with open(path, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                for page in reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"

        elif ext.endswith(".docx"):
            doc = docx.Document(path)
            text = "\n".join(p.text for p in doc.paragraphs)

        elif ext.endswith(".txt"):
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                text = f.read()

    except Exception as e:
        print("Ошибка при чтении файла:", e)
        return ""

    # ограничим, чтобы не отправлять гигантский текст
    if len(text) > 8000:
        text = text[:8000]
    return text.strip()


def build_messages_for_mode(user_id: int, mode: str, user_text: str):
    """Формируем messages для OpenAI в зависимости от режима + история диалога."""
    base_system = (
        "Ты умный, практичный и честный помощник для школьника. "
        "Отвечай просто, по делу и без воды. Если используешь сложный термин — "
        "объясни его простыми словами."
    )

    if mode == MODE_SCHOOL:
        system = (
            base_system
            + " Ты объясняешь школьные темы простым языком, как другу. "
              "Делай короткие объяснения с понятными примерами."
        )
        user_msg = f"Объясни тему простыми словами: {user_text}"

    elif mode == MODE_REWRITE:
        system = (
            base_system
            + " Ты переформулируешь текст так, чтобы он звучал лучше, "
              "грамотно и естественно, но не меняешь смысл."
        )
        user_msg = f"Перепиши этот текст лучше, но с тем же смыслом:\n\n{user_text}"

    elif mode == MODE_IDEAS:
        system = (
            base_system
            + " Ты придумываешь конкретные и реалистичные идеи. "
              "Дай нумерованный список из 5–10 вариантов."
        )
        user_msg = f"Нужно придумать идеи по запросу:\n{user_text}"

    elif mode == MODE_SHORT:
        system = (
            base_system
            + " Отвечай максимально коротко: 1–3 предложения, только суть."
        )
        user_msg = user_text

    elif mode == MODE_TRANSLATE:
        system = (
            base_system
            + " Ты переводчик. Если текст на русском — переведи на английский. "
              "Если на английском — переведи на русский. Сохраняй смысл и стиль."
        )
        user_msg = f"Переведи текст:\n{user_text}"

    elif mode == MODE_MATH:
        system = (
            base_system
            + " Ты учитель математики. Объясняй формулы, задачи и решения "
              "максимально просто, пошагово, с примерами."
        )
        user_msg = f"Математика. Помоги с этим запросом:\n{user_text}"

    elif mode == MODE_BIO:
        system = (
            base_system
            + " Ты учитель биологии. Объясняй термины и процессы простыми "
              "словами и при необходимости приводи жизненные примеры."
        )
        user_msg = f"Биология. Помоги с этим запросом:\n{user_text}"

    elif mode == MODE_GEO:
        system = (
            base_system
            + " Ты учитель географии. Объясняй явления, страны, климат, карты "
              "простыми словами."
        )
        user_msg = f"География. Помоги с этим запросом:\n{user_text}"

    elif mode == MODE_HISTORY:
        system = (
            base_system
            + " Ты учитель истории. Объясняй события, даты и причины "
              "простым языком, без лишней воды."
        )
        user_msg = f"История. Помоги с этим запросом:\n{user_text}"

    elif mode == MODE_PHYS:
        system = (
            base_system
            + " Ты учитель физики. Объясняй формулы, законы и задачи "
              "простыми словами, по шагам."
        )
        user_msg = f"Физика. Помоги с этим запросом:\n{user_text}"

    else:  # MODE_CHAT
        system = base_system
        user_msg = user_text

    messages = [{"role": "system", "content": system}]

    # добавляем историю диалога
    history = get_history_messages(user_id)
    messages.extend(history)

    # текущее сообщение пользователя
    messages.append({"role": "user", "content": user_msg})
    return messages


# ---------- КОМАНДЫ ----------

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    text = (
        "👋 Привет! Я ClassMate Mini AI.\n\n"
        "Я могу:\n"
        "• 🧠 Объяснять школьные темы простыми словами\n"
        "• ✍️ Переписывать тексты\n"
        "• 💡 Придумывать идеи\n"
        "• ⚡ Делать краткие конспекты\n"
        "• 🌍 Переводить RU ↔ EN\n"
        "• 🖼 Понимать фото задач\n"
        "• 📄 Разбирать файлы (PDF / DOCX / TXT)\n\n"
        "Отдельные предметы:\n"
        "• /math — математика\n"
        "• /bio — биология\n"
        "• /geo — география\n"
        "• /hist — история\n"
        "• /phys — физика\n\n"
        "Дополнительно:\n"
        "• /stats — статистика\n"
        "• /summary — конспект по нашему диалогу\n\n"
        f"У тебя есть {FREE_MESSAGES_PER_USER} бесплатных сообщений.\n"
        "Выбери режим ниже или просто напиши свой вопрос 👇"
    )

    await update.message.reply_text(
        text,
        reply_markup=get_keyboard(),
    )


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    ensure_user_state(user_id)
    used = user_state[user_id]["count"]
    remaining = max(FREE_MESSAGES_PER_USER - used, 0)

    text = (
        "ℹ️ Я — твой учебный AI-помощник.\n\n"
        "Команды:\n"
        "/start — перезапуск и меню\n"
        "/help — эта подсказка\n"
        "/stats — статистика по сообщениям\n"
        "/summary — сделать конспект по недавнему диалогу\n"
        "/math — математика\n"
        "/bio — биология\n"
        "/geo — география\n"
        "/hist — история\n"
        "/phys — физика\n\n"
        "Можно:\n"
        "• писать текст\n"
        "• отправлять голосовые\n"
        "• отправлять фото задач\n"
        "• отправлять файлы (PDF / DOCX / TXT)\n\n"
        f"Сейчас ты использовал {used} сообщений, осталось ~{remaining} бесплатных."
    )
    await update.message.reply_text(text, reply_markup=get_keyboard())


async def stats_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    used = user_state[user_id]["count"]
    remaining = max(FREE_MESSAGES_PER_USER - used, 0)

    text = (
        "📊 Статистика:\n"
        f"Отправлено сообщений (текст/голос/фото/файлы): {used}\n"
        f"Осталось бесплатных: {remaining}\n\n"
        "После бесплатного лимита можно будет сделать платный доступ или подписку."
    )
    await update.message.reply_text(text, reply_markup=get_keyboard())


async def summary_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Краткий конспект по недавнему диалогу."""
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    history = get_history_messages(user_id)
    if not history:
        await update.message.reply_text(
            "У нас ещё нет истории диалога, нечего конспектировать 🙂",
            reply_markup=get_keyboard(),
        )
        return

    conversation_text = ""
    for item in history:
        role = "Ты" if item["role"] == "user" else "Бот"
        conversation_text += f"{role}: {item['content']}\n"

    await update.message.chat.send_action(action="typing")

    try:
        completion = client.chat.completions.create(
            model="gpt-4.1-mini",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Ты делаешь краткий, структурированный конспект по диалогу "
                        "между учеником и помощником. Выдели главное, можно списком."
                    ),
                },
                {
                    "role": "user",
                    "content": (
                        "Сделай конспект по этому диалогу:\n\n" + conversation_text
                    ),
                },
            ],
            max_tokens=300,
        )
        summary = completion.choices[0].message.content.strip()
        await update.message.reply_text(
            f"📝 Краткий конспект:\n\n{summary}",
            reply_markup=get_keyboard(),
        )
    except Exception as e:
        print("Ошибка при создании конспекта:", e)
        await update.message.reply_text(
            "Не получилось сделать конспект. Попробуй ещё раз позже.",
            reply_markup=get_keyboard(),
        )


# --- Команды-предметы ---

async def math_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    set_user_mode(user_id, MODE_MATH)
    await update.message.reply_text(
        "Режим 📐 Математика.\nНапиши задачу или тему, и я помогу разобраться.",
        reply_markup=get_keyboard(),
    )


async def bio_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    set_user_mode(user_id, MODE_BIO)
    await update.message.reply_text(
        "Режим 🧬 Биология.\nНапиши термин или тему, и я объясню.",
        reply_markup=get_keyboard(),
    )


async def geo_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    set_user_mode(user_id, MODE_GEO)
    await update.message.reply_text(
        "Режим 🌍 География.\nНапиши страну, явление или тему, и я объясню.",
        reply_markup=get_keyboard(),
    )


async def hist_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    set_user_mode(user_id, MODE_HISTORY)
    await update.message.reply_text(
        "Режим 📜 История.\nНапиши событие или период, и я разберу по полочкам.",
        reply_markup=get_keyboard(),
    )


async def phys_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    set_user_mode(user_id, MODE_PHYS)
    await update.message.reply_text(
        "Режим 🔬 Физика.\nНапиши задачу или закон, и я объясню.",
        reply_markup=get_keyboard(),
    )


# ---------- КНОПКИ РЕЖИМОВ ----------

async def handle_mode_buttons(update: Update, user_text: str) -> bool:
    """Обрабатываем нажатия на кнопки."""
    user_id = update.effective_user.id

    if user_text == BTN_SCHOOL:
        set_user_mode(user_id, MODE_SCHOOL)
        await update.message.reply_text(
            "Режим 🧠 Школа.\nНапиши тему, и я объясню её простыми словами.",
            reply_markup=get_keyboard(),
        )
        return True

    if user_text == BTN_REWRITE:
        set_user_mode(user_id, MODE_REWRITE)
        await update.message.reply_text(
            "Режим ✍️ Переписать текст.\nПришли текст, и я улучшу его.",
            reply_markup=get_keyboard(),
        )
        return True

    if user_text == BTN_IDEAS:
        set_user_mode(user_id, MODE_IDEAS)
        await update.message.reply_text(
            "Режим 💡 Идеи.\nОпиши, для чего нужны идеи (проект, бот, канал и т.п.).",
            reply_markup=get_keyboard(),
        )
        return True

    if user_text == BTN_SHORT:
        set_user_mode(user_id, MODE_SHORT)
        await update.message.reply_text(
            "Режим ⚡ Краткий ответ.\nБуду отвечать очень коротко, только суть.",
            reply_markup=get_keyboard(),
        )
        return True

    if user_text == BTN_TRANSLATE:
        set_user_mode(user_id, MODE_TRANSLATE)
        await update.message.reply_text(
            "Режим 🌍 Переводчик.\nНапиши текст на русском или английском — я переведу.",
            reply_markup=get_keyboard(),
        )
        return True

    if user_text == BTN_CHAT:
        set_user_mode(user_id, MODE_CHAT)
        await update.message.reply_text(
            "Режим 🎓 Обычный чат.\nМожешь задавать любые вопросы.",
            reply_markup=get_keyboard(),
        )
        return True

    return False


# ---------- ТЕКСТОВЫЕ СООБЩЕНИЯ ----------

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.message
    user_text = message.text
    user_id = update.effective_user.id

    if not user_text:
        await message.reply_text("Напиши текст, с которым нужно помочь.")
        return

    ensure_user_state(user_id)

    # 1) Проверяем, не нажата ли кнопка-режим
    if await handle_mode_buttons(update, user_text):
        return

    # 2) Проверка лимита
    count = inc_user_count(user_id)
    if count > FREE_MESSAGES_PER_USER:
        await message.reply_text(
            "Бесплатный лимит сообщений закончился 😊\n\n"
            "Сейчас бот в демо-режиме. Дальше можно будет добавить оплату "
            "и сделать платный доступ."
        )
        return

    await message.chat.send_action(action="typing")

    mode = get_user_mode(user_id)
    messages = build_messages_for_mode(user_id, mode, user_text)

    try:
        completion = client.chat.completions.create(
            model="gpt-4.1-mini",
            messages=messages,
            max_tokens=200,
        )
        answer = completion.choices[0].message.content.strip()

        add_history(user_id, "user", user_text)
        add_history(user_id, "assistant", answer)

        await message.reply_text(answer, reply_markup=get_keyboard())
    except Exception as e:
        print("Ошибка OpenAI (text):", e)
        await message.reply_text(
            "Что-то пошло не так с AI. Попробуй ещё раз позже.",
            reply_markup=get_keyboard(),
        )


# ---------- ГОЛОСОВЫЕ ----------

async def handle_voice(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    count = inc_user_count(user_id)
    if count > FREE_MESSAGES_PER_USER:
        await update.message.reply_text(
            "Бесплатный лимит сообщений закончился 😊\n\n"
            "Сейчас бот в демо-режиме. Дальше можно будет добавить оплату "
            "и сделать платный доступ."
        )
        return

    voice = update.message.voice
    if not voice:
        await update.message.reply_text("Не получилось получить голосовое.")
        return

    await update.message.chat.send_action(action="typing")

    try:
        tg_file = await context.bot.get_file(voice.file_id)
        with tempfile.NamedTemporaryFile(delete=False, suffix=".ogg") as tmp:
            file_path = tmp.name
        await tg_file.download_to_drive(file_path)

        with open(file_path, "rb") as audio_f:
            transcript = client.audio.transcriptions.create(
                model="whisper-1",
                file=audio_f,
            )
        user_text = transcript.text.strip() if hasattr(transcript, "text") else ""
    except Exception as e:
        print("Ошибка при распознавании голоса:", e)
        await update.message.reply_text(
            "Не смог распознать голос. Попробуй ещё раз.",
            reply_markup=get_keyboard(),
        )
        return
    finally:
        try:
            os.remove(file_path)
        except Exception:
            pass

    if not user_text:
        await update.message.reply_text(
            "Не удалось распознать текст из голосового.",
            reply_markup=get_keyboard(),
        )
        return

    mode = get_user_mode(user_id)
    messages = build_messages_for_mode(user_id, mode, user_text)

    try:
        completion = client.chat.completions.create(
            model="gpt-4.1-mini",
            messages=messages,
            max_tokens=200,
        )
        answer = completion.choices[0].message.content.strip()

        add_history(user_id, "user", user_text)
        add_history(user_id, "assistant", answer)

        await update.message.reply_text(
            f"🗣 Ты сказал: {user_text}\n\n💬 Мой ответ:\n{answer}",
            reply_markup=get_keyboard(),
        )
    except Exception as e:
        print("Ошибка OpenAI (voice):", e)
        await update.message.reply_text(
            "Что-то пошло не так с AI. Попробуй ещё раз позже.",
            reply_markup=get_keyboard(),
        )


# ---------- ФОТО (VISION) ----------

async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Решение задач/анализ по фото."""
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    count = inc_user_count(user_id)
    if count > FREE_MESSAGES_PER_USER:
        await update.message.reply_text(
            "Бесплатный лимит сообщений закончился 😊\n\n"
            "Сейчас бот в демо-режиме. Дальше можно будет добавить оплату "
            "и сделать платный доступ."
        )
        return

    photos = update.message.photo
    if not photos:
        await update.message.reply_text("Не удалось получить фото.")
        return

    await update.message.chat.send_action(action="typing")

    try:
        # Берём самое большое по размеру фото
        file = await photos[-1].get_file()
        with tempfile.NamedTemporaryFile(delete=False, suffix=".jpg") as tmp:
            file_path = tmp.name
        await file.download_to_drive(file_path)

        with open(file_path, "rb") as f:
            img_bytes = f.read()
        b64 = base64.b64encode(img_bytes).decode("utf-8")
        data_url = f"data:image/jpeg;base64,{b64}"

        # Используем Responses API для Vision
        response = client.responses.create(
            model="gpt-4.1-mini",
            input=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "input_text",
                            "text": (
                                "На изображении может быть задача или учебный материал. "
                                "Определи, что на картинке, постарайся решить задачу "
                                "и объясни решение по шагам простым языком."
                            ),
                        },
                        {
                            "type": "input_image",
                            "image_url": data_url,
                        },
                    ],
                }
            ],
            max_output_tokens=400,
        )

        # У новой библиотеки есть удобный shortcut
        answer = response.output_text
    except Exception as e:
        print("Ошибка при обработке фото:", e)
        await update.message.reply_text(
            "Не получилось разобрать изображение. Попробуй ещё раз или пришли текст задачи.",
            reply_markup=get_keyboard(),
        )
        return
    finally:
        try:
            os.remove(file_path)
        except Exception:
            pass

    add_history(user_id, "user", "[фото задачи]")
    add_history(user_id, "assistant", answer)

    await update.message.reply_text(answer, reply_markup=get_keyboard())


# ---------- ФАЙЛЫ (PDF / DOCX / TXT) ----------

async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка файлов: PDF / DOCX / TXT."""
    user_id = update.effective_user.id
    ensure_user_state(user_id)

    count = inc_user_count(user_id)
    if count > FREE_MESSAGES_PER_USER:
        await update.message.reply_text(
            "Бесплатный лимит сообщений закончился 😊\n\n"
            "Сейчас бот в демо-режиме. Дальше можно будет добавить оплату "
            "и сделать платный доступ."
        )
        return

    doc = update.message.document
    if not doc:
        await update.message.reply_text("Не удалось получить файл.")
        return

    file_name = doc.file_name or "file"
    ext = os.path.splitext(file_name)[1].lower()

    await update.message.chat.send_action(action="typing")

    try:
        tg_file = await context.bot.get_file(doc.file_id)
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
            file_path = tmp.name
        await tg_file.download_to_drive(file_path)

        text = extract_text_from_file(file_path, ext)
        if not text:
            await update.message.reply_text(
                "Я пока не смог вытащить текст из этого файла. "
                "Поддерживаю PDF, DOCX и TXT.",
                reply_markup=get_keyboard(),
            )
            return

        # Готовим запрос: конспект + объяснение
        prompt = (
            f"Вот содержимое файла ({file_name}). "
            "Сделай короткий конспект, выдели главное и объясни тему простыми словами. "
            "Если это задачи — разберись по шагам.\n\n"
            + text
        )

        completion = client.chat.completions.create(
            model="gpt-4.1-mini",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "Ты помогаешь школьнику разобраться в файлах: конспекты, "
                        "рефераты, задания. Дай сжатое, но понятное объяснение."
                    ),
                },
                {"role": "user", "content": prompt},
            ],
            max_tokens=300,
        )
        answer = completion.choices[0].message.content.strip()

    except Exception as e:
        print("Ошибка при обработке файла:", e)
        await update.message.reply_text(
            "Не получилось обработать файл. Попробуй другой формат или поменьше размер.",
            reply_markup=get_keyboard(),
        )
        return
    finally:
        try:
            os.remove(file_path)
        except Exception:
            pass

    add_history(user_id, "user", f"[файл: {file_name}]")
    add_history(user_id, "assistant", answer)

    await update.message.reply_text(
        f"📄 Я посмотрел файл *{file_name}*.\n\n{answer}",
        reply_markup=get_keyboard(),
    )


# ---------- ТОЧКА ВХОДА ----------

def main():
    app = ApplicationBuilder().token(TELEGRAM_BOT_TOKEN).build()

    # Команды
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("stats", stats_command))
    app.add_handler(CommandHandler("summary", summary_command))
    app.add_handler(CommandHandler("math", math_command))
    app.add_handler(CommandHandler("bio", bio_command))
    app.add_handler(CommandHandler("geo", geo_command))
    app.add_handler(CommandHandler("hist", hist_command))
    app.add_handler(CommandHandler("phys", phys_command))

    # Текст
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    # Голос
    app.add_handler(MessageHandler(filters.VOICE, handle_voice))

    # Фото
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))

    # Файлы
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))

    print("Бот запущен...")
    app.run_polling()


if __name__ == "__main__":
    main()
