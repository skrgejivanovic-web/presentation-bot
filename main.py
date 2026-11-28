import asyncio
import base64
import io
import json
import logging
import os
import re
import ssl
import time
import uuid
from datetime import datetime

import aiohttp
from aiohttp import web
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

logging.basicConfig(
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    level=logging.INFO,
)
log = logging.getLogger("presentation-bot")

VER = "28"

BOT_TOKEN = os.getenv("BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN", "")
GIGACHAT_CLIENT_ID = os.getenv("GIGACHAT_CLIENT_ID", "")
GIGACHAT_AUTH_KEY = os.getenv("GIGACHAT_AUTH_KEY", "")
GIGACHAT_SCOPE = os.getenv("GIGACHAT_SCOPE", "GIGACHAT_API_PERS")

PORT = int(os.getenv("PORT", "10000"))

GIGACHAT_OAUTH_URL = "https://ngw.devices.sberbank.ru:9443/api/v2/oauth"
GIGACHAT_API_BASE = "https://gigachat.devices.sberbank.ru/api/v1"

GIGACHAT_SSL = ssl.create_default_context()
GIGACHAT_SSL.check_hostname = False
GIGACHAT_SSL.verify_mode = ssl.CERT_NONE

COMMONS_API = "https://commons.wikimedia.org/w/api.php"
WIKI_API = "https://ru.wikipedia.org/w/api.php"
EN_WIKI_API = "https://en.wikipedia.org/w/api.php"
OPENVERSE_API = "https://api.openverse.org/v1/images/"
HTTP_HEADERS = {"User-Agent": "presentation-bot/3.0 (telegram bot)"}

COUNTS = (3, 5, 7, 10, 12, 15)

TYPO_FIXES = {
    "удин": "ужин", "ужинн": "ужин", "завтракк": "завтрак", "обедд": "обед",
    "интелект": "интеллект", "искуственный": "искусственный", "искусствнный": "искусственный",
    "презинтация": "презентация", "приготвить": "приготовить",
    "расказать": "рассказать", "росказать": "рассказать",
    "касмас": "космос", "космас": "космос", "спотр": "спорт", "футболл": "футбол",
}


def normalize_topic(text):
    text = re.sub(r"\s+", " ", (text or "").strip())
    words = text.split(" ")
    fixed = []
    for w in words:
        key = w.lower().strip(".,!?;:")
        if key in TYPO_FIXES and TYPO_FIXES[key] != key:
            fixed.append(TYPO_FIXES[key])
        else:
            fixed.append(w)
    return " ".join(fixed)


PALETTE_NAMES = {
    "dark": "🌙 тёмная", "light": "☀️ светлая", "color": "🎨 яркая",
    "med": "💊 медицинская", "space": "🚀 космическая",
    "nature": "🌿 природная", "finance": "💰 деловая",
    "tech": "🤖 техно", "edu": "🎓 учебная",
    "sport": "🏆 спортивная", "art": "🎭 творческая",
    "food": "🍳 кулинарная", "travel": "✈️ путешествия",
    "history": "📜 история", "science": "🔬 наука",
    "music": "🎵 музыка", "gaming": "🎮 игры",
    "fashion": "👗 мода", "auto": "🚗 авто",
    "real_estate": "🏠 недвижимость", "psychology": "🧠 психология",
}

PALETTES = {
    "dark": {"bg": RGBColor(0x17, 0x17, 0x20), "panel": RGBColor(0x26, 0x26, 0x33), "accent": RGBColor(0x00, 0xB8, 0xD4), "accent2": RGBColor(0x7C, 0x4D, 0xFF), "text": RGBColor(0xF2, 0xF2, 0xF5), "muted": RGBColor(0xC0, 0xC0, 0xD0)},
    "light": {"bg": RGBColor(0xFA, 0xFA, 0xFC), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x1F, 0x6F, 0xEB), "accent2": RGBColor(0x0F, 0x9D, 0x58), "text": RGBColor(0x1E, 0x1E, 0x28), "muted": RGBColor(0x5A, 0x5A, 0x6A)},
    "color": {"bg": RGBColor(0xFD, 0xF6, 0xEC), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0xFF, 0x6B, 0x35), "accent2": RGBColor(0x2E, 0x86, 0xAB), "text": RGBColor(0x2B, 0x2B, 0x2B), "muted": RGBColor(0x6A, 0x60, 0x55)},
    "med": {"bg": RGBColor(0xF2, 0xFA, 0xF8), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x00, 0x96, 0x88), "accent2": RGBColor(0x00, 0x69, 0x5C), "text": RGBColor(0x16, 0x38, 0x32), "muted": RGBColor(0x4A, 0x60, 0x5A)},
    "space": {"bg": RGBColor(0x0B, 0x10, 0x26), "panel": RGBColor(0x16, 0x1D, 0x3A), "accent": RGBColor(0x8A, 0xB4, 0xFF), "accent2": RGBColor(0x7C, 0x4D, 0xFF), "text": RGBColor(0xEE, 0xF0, 0xFF), "muted": RGBColor(0xAB, 0xB2, 0xD8)},
    "nature": {"bg": RGBColor(0xF3, 0xF8, 0xEE), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x55, 0x8B, 0x2F), "accent2": RGBColor(0x33, 0x69, 0x1E), "text": RGBColor(0x26, 0x30, 0x1C), "muted": RGBColor(0x55, 0x60, 0x4A)},
    "finance": {"bg": RGBColor(0x14, 0x18, 0x1D), "panel": RGBColor(0x1E, 0x24, 0x2B), "accent": RGBColor(0xD4, 0xAF, 0x37), "accent2": RGBColor(0x2E, 0x7D, 0x32), "text": RGBColor(0xF0, 0xED, 0xE6), "muted": RGBColor(0xB8, 0xBE, 0xC8)},
    "tech": {"bg": RGBColor(0x10, 0x14, 0x18), "panel": RGBColor(0x1A, 0x20, 0x26), "accent": RGBColor(0x00, 0xE5, 0xFF), "accent2": RGBColor(0x7C, 0x4D, 0xFF), "text": RGBColor(0xE8, 0xF6, 0xF8), "muted": RGBColor(0xA8, 0xBB, 0xC5)},
    "edu": {"bg": RGBColor(0xFD, 0xFD, 0xF7), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x1E, 0x88, 0xE5), "accent2": RGBColor(0xFB, 0x8C, 0x00), "text": RGBColor(0x21, 0x21, 0x21), "muted": RGBColor(0x55, 0x55, 0x55)},
    "sport": {"bg": RGBColor(0x1A, 0x1A, 0x1A), "panel": RGBColor(0x26, 0x26, 0x26), "accent": RGBColor(0xFF, 0x6D, 0x00), "accent2": RGBColor(0x00, 0xC8, 0x53), "text": RGBColor(0xFF, 0xFF, 0xFF), "muted": RGBColor(0xC8, 0xC8, 0xC8)},
    "art": {"bg": RGBColor(0xFF, 0xF7, 0xF0), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0xE9, 0x1E, 0x63), "accent2": RGBColor(0x6A, 0x1B, 0x9A), "text": RGBColor(0x3A, 0x24, 0x30), "muted": RGBColor(0x7A, 0x65, 0x70)},
    "food": {"bg": RGBColor(0xFF, 0xF8, 0xF0), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0xE8, 0x5D, 0x04), "accent2": RGBColor(0xBC, 0x47, 0x49), "text": RGBColor(0x3D, 0x40, 0x5B), "muted": RGBColor(0x7D, 0x85, 0x9E)},
    "travel": {"bg": RGBColor(0xE0, 0xF7, 0xFA), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x00, 0x97, 0xA7), "accent2": RGBColor(0x00, 0x60, 0x64), "text": RGBColor(0x26, 0x32, 0x38), "muted": RGBColor(0x58, 0x70, 0x7C)},
    "history": {"bg": RGBColor(0x3E, 0x27, 0x23), "panel": RGBColor(0x4E, 0x34, 0x2E), "accent": RGBColor(0xFF, 0xD5, 0x4F), "accent2": RGBColor(0xB7, 0x1C, 0x1C), "text": RGBColor(0xFF, 0xEC, 0xB3), "muted": RGBColor(0xDD, 0xCC, 0xAA)},
    "science": {"bg": RGBColor(0x1A, 0x23, 0x7E), "panel": RGBColor(0x28, 0x35, 0x93), "accent": RGBColor(0x7C, 0x4D, 0xFF), "accent2": RGBColor(0x53, 0x6D, 0xFE), "text": RGBColor(0xE8, 0xEA, 0xF6), "muted": RGBColor(0xBF, 0xC8, 0xF6)},
    "music": {"bg": RGBColor(0x4A, 0x14, 0x8C), "panel": RGBColor(0x6A, 0x1B, 0x9A), "accent": RGBColor(0xE0, 0x40, 0xFB), "accent2": RGBColor(0xAA, 0x00, 0xFF), "text": RGBColor(0xF3, 0xE5, 0xF5), "muted": RGBColor(0xDE, 0xB3, 0xE8)},
    "gaming": {"bg": RGBColor(0x0D, 0x11, 0x17), "panel": RGBColor(0x16, 0x1B, 0x22), "accent": RGBColor(0x39, 0xD3, 0x53), "accent2": RGBColor(0x00, 0xFF, 0x88), "text": RGBColor(0xC9, 0xD1, 0xD9), "muted": RGBColor(0xAB, 0xB4, 0xBE)},
    "fashion": {"bg": RGBColor(0xFA, 0xFA, 0xFA), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x00, 0x00, 0x00), "accent2": RGBColor(0x33, 0x33, 0x33), "text": RGBColor(0x1A, 0x1A, 0x1A), "muted": RGBColor(0x55, 0x55, 0x55)},
    "auto": {"bg": RGBColor(0x21, 0x21, 0x21), "panel": RGBColor(0x30, 0x30, 0x30), "accent": RGBColor(0xFF, 0x17, 0x44), "accent2": RGBColor(0xC5, 0x11, 0x62), "text": RGBColor(0xF5, 0xF5, 0xF5), "muted": RGBColor(0xBE, 0xBE, 0xBE)},
    "real_estate": {"bg": RGBColor(0xF1, 0xF8, 0xE9), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x55, 0x8B, 0x2F), "accent2": RGBColor(0x33, 0x69, 0x1E), "text": RGBColor(0x1B, 0x5E, 0x20), "muted": RGBColor(0x48, 0x7F, 0x38)},
    "psychology": {"bg": RGBColor(0xE3, 0xF2, 0xFD), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x19, 0x76, 0xD2), "accent2": RGBColor(0x0D, 0x47, 0xA1), "text": RGBColor(0x0D, 0x47, 0xA1), "muted": RGBColor(0x44, 0x75, 0xB6)},
}

THEME_FONTS = {
    "dark": ("Segoe UI", "Calibri"), "light": ("Georgia", "Calibri"),
    "color": ("Verdana", "Trebuchet MS"), "med": ("Segoe UI", "Calibri"),
    "space": ("Consolas", "Segoe UI"), "nature": ("Palatino Linotype", "Georgia"),
    "finance": ("Palatino Linotype", "Calibri"), "tech": ("Consolas", "Calibri"),
    "edu": ("Verdana", "Calibri"), "sport": ("Impact", "Arial"),
    "art": ("Palatino Linotype", "Georgia"), "food": ("Georgia", "Calibri"),
    "travel": ("Trebuchet MS", "Calibri"), "history": ("Palatino Linotype", "Georgia"),
    "science": ("Consolas", "Calibri"), "music": ("Georgia", "Calibri"),
    "gaming": ("Consolas", "Arial"), "fashion": ("Georgia", "Calibri"),
    "auto": ("Impact", "Arial"), "real_estate": ("Georgia", "Calibri"),
    "psychology": ("Georgia", "Calibri"),
}

THEME_KEYWORDS = (
    (("медиц", "здоров", "врач", "больн", "лекар", "health", "medical", "doctor", "hospital"), "med"),
    (("косм", "звезд", "планет", "вселен", "галакт", "orbit", "rocket", "moon", "mars"), "space"),
    (("природ", "экол", "лес", "растен", "животн", "климат", "ocean", "wildlife", "eco"), "nature"),
    (("финанс", "деньг", "банк", "инвест", "эконом", "бизнес", "budget", "stock", "profit"), "finance"),
    (("техно", "робот", "программ", "нейросет", "интеллект", "computer", "digital", "code", " ai "), "tech"),
    (("школ", "учеб", "образован", "курс", "student", "lesson", "exam", "теплиц", "урожай", "проект"), "edu"),
    (("спорт", "футбол", "fitness", "olympic", "match"), "sport"),
    (("искусств", "культур", "музык", "театр", "design", "paint"), "art"),
    (("еда", "кулинар", "рецепт", "готов", "ужин", "обед", "завтрак", "food", "cook", "dish", "dinner"), "food"),
    (("путешеств", "туризм", "отпуск", "travel", "trip", "city"), "travel"),
    (("истор", "древн", "войн", "импер", "history", "war", "king"), "history"),
    (("наук", "физик", "хим", "биолог", "math", "physics", "bio"), "science"),
    (("игр", "геймер", "video game", "quest"), "gaming"),
    (("мода", "стиль", "одежд", "fashion", "wear"), "fashion"),
    (("авто", "машин", "автомобил", "car", "drive", "transport"), "auto"),
    (("недвижим", "дом", "квартир", "rent", "house", "flat"), "real_estate"),
    (("психолог", "мозг", "сознан", "mind", "brain", "emotion"), "psychology"),
)

WHITE = RGBColor(0xFF, 0xFF, 0xFF)


class Session:
    def __init__(self):
        self.topic = ""
        self.source = ""
        self.count = 10
        self.lang = "ru"
        self.style = "auto"
        self.busy = False
        self.last_content = None
        self.last_imgs = None
        self.last_title_img = None
        self.editing_slide = None
        self.history = []


sessions = {}


def get_session(user_id):
    if user_id not in sessions:
        sessions[user_id] = Session()
    return sessions[user_id]


def auto_style(topic):
    low = " " + (topic or "").lower() + " "
    scores = {}
    for keywords, theme_key in THEME_KEYWORDS:
        score = 0
        for kw in keywords:
            if kw.lower() in low:
                score += min(len(kw), 15) / 10
        if score > 0:
            scores[theme_key] = score
    if scores:
        best = max(scores.items(), key=lambda x: x[1])[0]
        log.info("Theme matched: %s", best)
        return best
    pool = ("dark", "light", "color", "art", "space", "tech")
    return pool[sum(ord(ch) for ch in low) % len(pool)]


def resolve_style(s):
    return auto_style(s.topic) if s.style == "auto" else s.style


def style_label(s):
    if s.style == "auto":
        key = auto_style(s.topic)
        return "🪄 авто → " + PALETTE_NAMES.get(key, key)
    return PALETTE_NAMES.get(s.style, s.style)


def mark(selected, text):
    return ("✅ " + text) if selected else text


def settings_keyboard(s):
    rows = []
    for row in (COUNTS[:3], COUNTS[3:]):
        rows.append([InlineKeyboardButton(mark(s.count == n, str(n)), callback_data="n:" + str(n)) for n in row])
    rows.append([
        InlineKeyboardButton(mark(s.lang == "ru", "🇷🇺 Русский"), callback_data="lang:ru"),
        InlineKeyboardButton(mark(s.lang == "en", "🇬🇧 English"), callback_data="lang:en"),
    ])
    rows.append([
        InlineKeyboardButton(mark(s.style == "auto", "🪄 Авто"), callback_data="style:auto"),
        InlineKeyboardButton(mark(s.style == "dark", "🌙 Тёмная"), callback_data="style:dark"),
        InlineKeyboardButton(mark(s.style == "light", "☀️ Светлая"), callback_data="style:light"),
        InlineKeyboardButton(mark(s.style == "color", "🎨 Яркая"), callback_data="style:color"),
    ])
    if s.history:
        hist_row = []
        for i, h in enumerate(s.history[-3:], start=1):
            short_name = h[:12] + "..." if len(h) > 12 else h
            hist_row.append(InlineKeyboardButton(short_name, callback_data="hidx:" + str(i)))
        if hist_row:
            rows.append(hist_row)
    rows.append([InlineKeyboardButton("🚀 Создать презентацию", callback_data="go")])
    return InlineKeyboardMarkup(rows)


def settings_text(s):
    extra = ""
    if s.source:
        extra = "\n📄 Текст-основа: " + str(len(s.source)) + " символов (презентация будет по нему)"
    return (
        "📌 Тема: " + s.topic + extra + "\n\n"
        "Слайдов: " + str(s.count) + "   Оформление: " + style_label(s) + "\n"
        "Настрой и жми «Создать». Или напиши новую тему сообщением.\n"
        "Команды: /help, /status, /content"
    )


async def refresh(q, s):
    try:
        await q.edit_message_text(settings_text(s), reply_markup=settings_keyboard(s))
    except Exception:
        pass


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    sessions[update.effective_user.id] = Session()
    if GIGACHAT_AUTH_KEY:
        status = "✅ Ключи GigaChat на месте. Проверить связь: /status"
    else:
        status = "⚠️ Ключи GigaChat не найдены в Environment!"
    await update.message.reply_text(
        "Привет! Я делаю презентации .pptx строго по твоему запросу.\n\n"
        "• Короткое сообщение = тема презентации\n"
        "• Длинный текст (220+ символов) = презентация по этому тексту\n\n"
        "Например: «Что приготовить на ужин» или «Искусственный интеллект в медицине».\n\n"
        + status + "\n\n(версия " + VER + ")"
    )


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = await update.message.reply_text("🔑 Проверяю связь с GigaChat...")
    if not GIGACHAT_AUTH_KEY:
        await msg.edit_text("❌ Переменная GIGACHAT_AUTH_KEY пуста. Добавь её в Render → Environment.")
        return
    try:
        token = await get_gigachat_access_token(force=True)
        models = await get_available_models(token)
        text = "✅ GigaChat работает!\n\n🔑 Токен получен (автообновление каждые 30 мин)\n🤖 Доступные модели:\n"
        text += "\n".join("• " + m for m in models[:8]) if models else "• (список пуст, пробуем GigaChat)"
        await msg.edit_text(text)
    except Exception as e:
        await msg.edit_text("❌ GigaChat недоступен.\nПричина: " + str(e)[:300])


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📚 Справка\n\n"
        "1. Напиши тему ИЛИ пришли длинный текст-основу\n"
        "2. Выбери число слайдов, язык, стиль\n3. Жми «Создать»\n\n"
        "Команды:\n/start — заново\n/status — проверить GigaChat\n"
        "/content — текст последней презентации\n/cancel — отменить правку\n\n"
        "После генерации можно нажать номер слайда и поменять заголовок.\n\nВерсия " + VER
    )


async def cmd_content(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    if not s.last_content:
        await update.message.reply_text("❌ Сначала создай презентацию")
        return
    text = "📋 " + str(s.last_content.get("title", s.topic)) + "\n\n"
    for i, slide in enumerate(s.last_content.get("slides", []), 1):
        text += str(i) + ". " + str(slide.get("title", "")) + "\n"
        for b in slide.get("bullets", [])[:3]:
            text += "• " + str(b) + "\n"
        text += "\n"
    if len(text) > 4000:
        text = text[:4000] + "..."
    await update.message.reply_text(text)


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    s.editing_slide = None
    await update.message.reply_text("❌ Отменено")


async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    text = (update.message.text or "").strip()
    if not text:
        return
    if s.editing_slide:
        if s.last_content and 1 <= s.editing_slide <= len(s.last_content.get("slides", [])):
            s.last_content["slides"][s.editing_slide - 1]["title"] = text[:120]
            s.editing_slide = None
            await rebuild_and_send(update, context, s)
        else:
            s.editing_slide = None
            await update.message.reply_text("❌ Слайд не найден, отменено")
        return
    if s.busy:
        await update.message.reply_text("⏳ Подожди, я ещё делаю предыдущую презентацию.")
        return

    if len(text) > 220:
        s.source = text[:4000]
        first_line = text.split("\n")[0].strip()
        s.topic = normalize_topic(first_line[:80]) or "Презентация по тексту"
    else:
        s.source = ""
        s.topic = normalize_topic(text[:300])

    if s.topic not in s.history:
        s.history.append(s.topic)
        if len(s.history) > 5:
            s.history.pop(0)
    await update.message.reply_text(settings_text(s), reply_markup=settings_keyboard(s))


async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    s = get_session(q.from_user.id)
    data = q.data or ""

    if data.startswith("n:"):
        try:
            s.count = int(data.split(":", 1)[1])
        except ValueError:
            pass
        await q.answer()
        await refresh(q, s)
    elif data.startswith("lang:"):
        s.lang = data.split(":", 1)[1]
        await q.answer()
        await refresh(q, s)
    elif data.startswith("style:"):
        s.style = data.split(":", 1)[1]
        await q.answer()
        await refresh(q, s)
    elif data.startswith("hidx:"):
        try:
            idx = int(data.split(":", 1)[1]) - 1
            recent = s.history[-3:]
            if 0 <= idx < len(recent):
                s.topic = recent[idx]
                s.source = ""
                await q.answer()
                await refresh(q, s)
            else:
                await q.answer("Тема уже удалена из истории")
        except ValueError:
            await q.answer("Ошибка данных")
    elif data.startswith("edit:"):
        if not s.last_content:
            await q.answer("Сначала создай презентацию")
            return
        try:
            s.editing_slide = int(data.split(":", 1)[1])
        except ValueError:
            await q.answer("Ошибка")
            return
        await q.answer()
        await q.message.reply_text("✏️ Напиши новый заголовок для слайда " + str(s.editing_slide) + " (или /cancel)")
    elif data == "go":
        if s.busy:
            await q.answer("Уже генерирую, подожди 🙂")
            return
        if not s.topic:
            await q.answer("Сначала напиши тему сообщением.")
            return
        await q.answer()
        await generate_simple_flow(update, context, s)
    elif data == "regen":
        if s.busy:
            await q.answer("Уже генерирую")
            return
        if not s.topic:
            await q.answer("Нет темы")
            return
        await q.answer()
        await generate_simple_flow(update, context, s)


PROMPT_TEMPLATE = """You are a professional presentation designer and expert content writer.
Return ONLY valid JSON, no markdown fences, no explanations outside JSON.

THE USER'S REQUEST (build the presentation EXACTLY about this, do not replace or broaden it):
"__TOPIC__"

JSON structure:
{
  "title": "clean presentation title that preserves the EXACT meaning of the user request; fix typos",
  "subtitle": "one catchy phrase",
  "img": "3-5 ENGLISH words for the title slide photo",
  "intro": "2-3 engaging sentences introducing exactly this topic",
  "slides": [ EXACTLY __COUNT__ objects, each:
    {
      "title": "2-5 words, SPECIFIC to this topic, not generic",
      "lead": "ONE compelling sentence",
      "img": "3-5 ENGLISH words, specific visual subject first",
      "bullets": ["exactly 4 strings, 10-20 words each, REAL facts/numbers/examples directly about the user request"],
      "scheme": ["exactly 3 short strings, 3-8 words each, logical steps of this slide"],
      "fact": "one surprising statistic or memorable fact about this slide",
      "speaker_notes": "2-3 sentences for the presenter"
    }
  ],
  "stats": [3 objects with "value" and "label"],
  "chart": {"title": "string", "type": "pie or bar", "data": [4-6 objects with "label" and numeric "value"]},
  "conclusion": "2-3 closing sentences that answer the user request"
}

RULES:
1. Write EVERYTHING strictly in __LANG__. Never mix languages.
2. The presentation MUST answer/cover the user request precisely. If it is a question, every slide must give concrete answers.
3. Slide titles SPECIFIC (e.g. 'Паста карбонара за 20 минут', NOT 'Основная часть').
4. Bullets: concrete info - numbers, names, dates, examples. No filler.
5. Create EXACTLY __COUNT__ slides. Count them before responding."""


def extract_json(text):
    text = text.strip()
    m = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", text)
    if m:
        text = m.group(1)
    start = text.find("{")
    end = text.rfind("}")
    if start == -1 or end <= start:
        return None
    return text[start:end + 1]


def _normalized_auth_key():
    k = (GIGACHAT_AUTH_KEY or "").strip()
    if k.lower().startswith("basic "):
        k = k[6:].strip()
    if ":" in k:
        k = base64.b64encode(k.encode()).decode()
    return k


_token_cache = {"token": "", "expires": 0.0}
_models_cache = {"models": [], "ts": 0.0}


async def get_gigachat_access_token(force=False):
    now = time.time()
    if not force and _token_cache["token"] and now < _token_cache["expires"]:
        return _token_cache["token"]

    auth_key = _normalized_auth_key()
    if not auth_key:
        raise ValueError("GIGACHAT_AUTH_KEY пуст")

    headers = {
        "Authorization": "Basic " + auth_key,
        "RqUID": str(uuid.uuid4()),
        "Content-Type": "application/x-www-form-urlencoded",
        "Accept": "application/json",
    }
    timeout = aiohttp.ClientTimeout(total=20)
    async with aiohttp.ClientSession(timeout=timeout) as sess:
        async with sess.post(
            GIGACHAT_OAUTH_URL,
            data={"scope": GIGACHAT_SCOPE},
            headers=headers,
            ssl=GIGACHAT_SSL,
        ) as r:
            body = await r.text()
            if r.status != 200:
                log.error("GigaChat OAuth %s: %s", r.status, body[:300])
                raise RuntimeError("OAuth HTTP " + str(r.status) + ": " + body[:150])
            data = json.loads(body)
            token = data.get("access_token")
            if not token:
                raise RuntimeError("В ответе OAuth нет access_token")
            exp_ms = data.get("expires_at")
            if exp_ms:
                _token_cache["expires"] = float(exp_ms) / 1000.0 - 60
            else:
                _token_cache["expires"] = now + 25 * 60
            _token_cache["token"] = token
            log.info("GigaChat token OK")
            return token


async def get_available_models(token):
    now = time.time()
    if _models_cache["models"] and now - _models_cache["ts"] < 3600:
        return _models_cache["models"]
    try:
        timeout = aiohttp.ClientTimeout(total=15)
        async with aiohttp.ClientSession(timeout=timeout) as sess:
            async with sess.get(
                GIGACHAT_API_BASE + "/models",
                headers={"Authorization": "Bearer " + token, "Accept": "application/json"},
                ssl=GIGACHAT_SSL,
            ) as r:
                if r.status != 200:
                    return []
                data = await r.json(content_type=None)
        ids = []
        for m in data.get("data", []):
            mid = str(m.get("id", ""))
            if mid and "embed" not in mid.lower():
                ids.append(mid)
        _models_cache["models"] = ids
        _models_cache["ts"] = now
        log.info("Available models: %s", ids)
        return ids
    except Exception as e:
        log.warning("models list failed: %s", e)
        return []


def _model_priority(available):
    preferred = [
        "GigaChat", "GigaChat-2", "GigaChat-Lite", "GigaChat-Plus",
        "GigaChat-2-Pro", "GigaChat-Pro", "GigaChat-2-Max", "GigaChat-Max",
    ]
    if not available:
        return preferred
    ordered = [m for m in preferred if m in available]
    ordered += [m for m in available if m not in ordered]
    return ordered


async def ask_gigachat(prompt_text):
    token = await get_gigachat_access_token()
    available = await get_available_models(token)
    candidates = _model_priority(available)

    messages = [
        {"role": "system", "content": "You are an expert presentation writer. Respond with valid JSON only. Follow the user's topic exactly."},
        {"role": "user", "content": prompt_text},
    ]
    last_err = "no models tried"
    timeout = aiohttp.ClientTimeout(total=120)

    for model_name in candidates:
        payload = {
            "model": model_name,
            "messages": messages,
            "temperature": 0.4,
            "max_tokens": 4500,
        }
        try:
            async with aiohttp.ClientSession(timeout=timeout) as sess:
                async with sess.post(
                    GIGACHAT_API_BASE + "/chat/completions",
                    json=payload,
                    headers={
                        "Authorization": "Bearer " + token,
                        "Content-Type": "application/json",
                        "Accept": "application/json",
                    },
                    ssl=GIGACHAT_SSL,
                ) as r:
                    body = await r.text()
                    if r.status == 200:
                        data = json.loads(body)
                        choices = data.get("choices") or []
                        content = choices[0].get("message", {}).get("content", "") if choices else ""
                        if content:
                            log.info("GigaChat [%s] answered: %d chars", model_name, len(content))
                            return content, model_name
                        last_err = model_name + ": empty content"
                        continue
                    if r.status == 401:
                        token = await get_gigachat_access_token(force=True)
                        last_err = model_name + ": 401, token refreshed"
                        continue
                    last_err = model_name + ": HTTP " + str(r.status) + " " + body[:120]
                    log.warning("GigaChat %s", last_err)
                    continue
        except asyncio.TimeoutError:
            last_err = model_name + ": timeout 120s"
            log.warning(last_err)
            continue
        except Exception as e:
            last_err = model_name + ": " + str(e)[:150]
            log.warning("GigaChat call error: %s", last_err)
            continue

    raise RuntimeError("Все модели GigaChat отказали. Последняя ошибка: " + last_err)


async def ask_ai_multi(s):
    lang = "Russian" if s.lang == "ru" else "English"
    prompt = (
        PROMPT_TEMPLATE
        .replace("__COUNT__", str(s.count))
        .replace("__LANG__", lang)
        .replace("__TOPIC__", s.topic)
    )
    if s.source:
        prompt += (
            "\n\nSOURCE MATERIAL FROM THE USER. Base ALL slides strictly on this text, "
            "do not invent unrelated content:\n" + s.source
        )

    best = None
    for attempt in range(2):
        try:
            raw, model_name = await ask_gigachat(prompt)
            js = extract_json(raw)
            if not js:
                log.warning("attempt %d: no JSON", attempt + 1)
                continue
            content = json.loads(js)
            slides = content.get("slides", [])
            if not isinstance(slides, list) or not slides:
                continue
            content["_model"] = model_name
            if len(slides) >= s.count:
                return content
            best = content
            log.warning("attempt %d: %d slides of %d", attempt + 1, len(slides), s.count)
        except Exception as e:
            log.warning("attempt %d failed: %s", attempt + 1, e)
            if attempt == 1 and best is None:
                raise
    if best is not None and len(best.get("slides", [])) >= 3:
        return best
    raise RuntimeError("GigaChat не вернул достаточно слайдов")


async def smart_fallback_from_wikipedia(s):
    api = WIKI_API if s.lang == "ru" else EN_WIKI_API
    params = {
        "action": "query", "format": "json", "generator": "search",
        "gsrsearch": s.topic, "gsrlimit": "1", "gsrnamespace": "0",
        "prop": "extracts|pageimages", "explaintext": "1",
        "piprop": "thumbnail", "pithumbsize": "900",
    }
    timeout = aiohttp.ClientTimeout(total=15)
    async with aiohttp.ClientSession(timeout=timeout, headers=HTTP_HEADERS) as sess:
        async with sess.get(api, params=params) as r:
            data = await r.json(content_type=None)
    pages = (data.get("query") or {}).get("pages") or {}
    if not pages:
        raise ValueError("no Wikipedia article found")
    page = list(pages.values())[0]
    article_title = page.get("title", s.topic)
    full_extract = (page.get("extract") or "").strip()
    thumbnail_url = (page.get("thumbnail") or {}).get("source")

    all_sentences = [x.strip() for x in re.split(r"(?<=[.!?])\s+", full_extract) if x.strip()]
    good = [x for x in all_sentences if 25 < len(x) < 250]
    if not good:
        good = ["Основные сведения по запросу «" + s.topic + "»",
                "Практическое значение и применение",
                "Ключевые аспекты и перспективы"]

    slides = []
    sections = re.split(r"\n==+\s*(.+?)\s*==+\n?", full_extract)
    if len(sections) >= 4:
        sec_titles, sec_texts = [], []
        for i in range(1, len(sections), 2):
            t = sections[i].strip().replace("=", "").strip()
            body = sections[i + 1] if i + 1 < len(sections) else ""
            if t and len(body) > 50:
                sec_titles.append(t)
                sec_texts.append(body)
        for i in range(min(s.count, len(sec_titles), 10)):
            sents = [x.strip() for x in re.split(r"(?<=[.!?])\s+", sec_texts[i]) if x.strip()]
            bullets = [x for x in sents if 25 < len(x) < 220][:4]
            if len(bullets) < 2:
                bullets += [x for x in good if x not in bullets][:2 - len(bullets)]
            slides.append({
                "title": sec_titles[i][:80],
                "lead": bullets[0][:150] if bullets else sec_titles[i],
                "img": article_title + " " + sec_titles[i],
                "bullets": bullets[:4],
                "scheme": [b[:55] for b in bullets[:3]],
                "fact": "", "speaker_notes": "Расскажите про раздел «" + sec_titles[i] + "».",
            })
    if len(slides) < 3:
        slides = []
        chunk = max(3, len(good) // max(s.count, 1))
        titles = ["Определение и суть", "История возникновения", "Ключевые принципы",
                  "Практическое применение", "Преимущества и возможности",
                  "Вызовы и ограничения", "Тренды и будущее", "Известные примеры",
                  "Методы и технологии", "Влияние на общество", "Интересные факты",
                  "Сравнение подходов", "Экономика вопроса", "Перспективы", "Итоги"]
        for i in range(min(s.count, max(3, len(good) // chunk))):
            part = good[i * chunk:(i + 1) * chunk]
            bullets = [x for x in part if 25 < len(x) < 220][:4]
            if len(bullets) < 2:
                bullets += [x for x in good if x not in bullets][:2 - len(bullets)]
            title = titles[i] if i < len(titles) else "Аспект " + str(i + 1)
            slides.append({
                "title": title,
                "lead": bullets[0][:150] if bullets else title,
                "img": article_title + " " + title,
                "bullets": bullets[:4],
                "scheme": [b[:55] for b in bullets[:3]],
                "fact": "", "speaker_notes": "Раскройте тему «" + title + "».",
            })

    result = {
        "title": s.topic,
        "subtitle": "По материалам открытых источников • " + datetime.now().strftime("%d.%m.%Y"),
        "img": article_title,
        "intro": "Обзор по запросу «" + s.topic + "».",
        "slides": slides[:s.count],
        "stats": [],
        "chart": None,
        "conclusion": "Мы рассмотрели основные стороны запроса «" + s.topic + "».",
    }
    log.info("Wikipedia fallback: %d slides", len(result["slides"]))
    return result, thumbnail_url


def prepare_image(raw, w=900, h=600, quality=85):
    img = Image.open(io.BytesIO(raw)).convert("RGB")
    ar = w / h
    iw, ih = img.size
    if iw / ih > ar:
        new_w = int(ih * ar)
        left = (iw - new_w) // 2
        img = img.crop((left, 0, left + new_w, ih))
    else:
        new_h = int(iw / ar)
        top = (ih - new_h) // 2
        img = img.crop((0, top, iw, top + new_h))
    img = img.resize((w, h), Image.LANCZOS)
    out = io.BytesIO()
    img.save(out, format="JPEG", quality=quality)
    return out.getvalue()


def _tokens(q):
    return set(re.findall(r"[a-zа-яё]{3,}", (q or "").lower()))


def _relevant(query, title):
    qw, tw = _tokens(query), _tokens(title)
    if not qw or not tw:
        return True
    return bool(qw & tw)


async def _download_image(sess, url, quality=85):
    try:
        async with sess.get(url) as r:
            if r.status != 200:
                return None
            ct = r.headers.get("content-type", "")
            if "image" not in ct and "octet-stream" not in ct:
                return None
            raw = await r.read()
        if not raw or len(raw) < 5000:
            return None
        return prepare_image(raw, quality=quality)
    except Exception:
        return None


async def fetch_topic_image(query, quality=85):
    timeout = aiohttp.ClientTimeout(total=6, connect=3)
    async with aiohttp.ClientSession(timeout=timeout, headers=HTTP_HEADERS) as sess:
        try:
            params = {
                "action": "query", "format": "json", "generator": "search",
                "gsrnamespace": "6", "gsrsearch": "filetype:bitmap " + query,
                "gsrlimit": "8", "prop": "imageinfo",
                "iiprop": "url|mime|size", "iiurlwidth": "900",
            }
            async with sess.get(COMMONS_API, params=params) as r:
                data = await r.json(content_type=None)
            pages = ((data.get("query") or {}).get("pages") or {}).values()
            for page in pages:
                if not _relevant(query, page.get("title", "")):
                    continue
                info = (page.get("imageinfo") or [{}])[0]
                if info.get("mime") not in ("image/jpeg", "image/png"):
                    continue
                if info.get("width", 0) < 400:
                    continue
                url = info.get("thumburl") or info.get("url")
                if url:
                    img = await _download_image(sess, url, quality)
                    if img:
                        return img
        except Exception:
            pass
        try:
            params = {
                "action": "query", "format": "json", "generator": "search",
                "gsrsearch": query, "gsrlimit": "5", "gsrnamespace": "0",
                "prop": "pageimages", "piprop": "thumbnail", "pithumbsize": "900",
            }
            async with sess.get(WIKI_API, params=params) as r:
                data = await r.json(content_type=None)
            for page in ((data.get("query") or {}).get("pages") or {}).values():
                url = (page.get("thumbnail") or {}).get("source", "")
                if url:
                    img = await _download_image(sess, url, quality)
                    if img:
                        return img
        except Exception:
            pass
        try:
            async with sess.get(OPENVERSE_API, params={"q": query, "page_size": "8"}) as r:
                if r.status == 200:
                    data = await r.json(content_type=None)
                    for res in data.get("results") or []:
                        url = res.get("url") or ""
                        if url.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                            img = await _download_image(sess, url, quality)
                            if img:
                                return img
        except Exception:
            pass
    return None


async def fetch_images_parallel(queries, limit=6, quality=85):
    tasks, indices = [], []
    for i, q in enumerate(queries):
        if i >= limit or not q:
            continue
        tasks.append(fetch_topic_image(q, quality))
        indices.append(i)
    out = [None] * len(queries)
    if not tasks:
        return out
    try:
        results = await asyncio.wait_for(
            asyncio.gather(*tasks, return_exceptions=True), timeout=20
        )
    except asyncio.TimeoutError:
        results = [None] * len(tasks)
    for idx, r in zip(indices, results):
        out[idx] = None if isinstance(r, BaseException) else r
    return out


def set_bg(slide, color):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def mix(c1, c2, t):
    return RGBColor(
        int(c1[0] + (c2[0] - c1[0]) * t),
        int(c1[1] + (c2[1] - c1[1]) * t),
        int(c1[2] + (c2[2] - c1[2]) * t),
    )


def add_rect(slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, x, y, w, h)
    sp.fill.solid()
    sp.fill.fore_color.rgb = color
    sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def add_rounded_rect(slide, x, y, w, h, fill_color, border_color=None, border_width=Pt(1)):
    sp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    sp.fill.solid()
    sp.fill.fore_color.rgb = fill_color
    if border_color:
        sp.line.color.rgb = border_color
        sp.line.width = border_width
    else:
        sp.line.fill.background()
    sp.shadow.inherit = False
    return sp


def add_text_box(slide, x, y, w, h, text, size, color, bold=False, italic=False,
                 align=PP_ALIGN.LEFT, font="Calibri", line_spacing=1.15):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.runs[0] if p.runs else p.add_run()
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = font
    return tb


def truncate_text(text, max_chars):
    text = str(text)
    if len(text) <= max_chars:
        return text
    cut = text[:max_chars]
    sp = cut.rfind(" ")
    if sp > max_chars * 0.6:
        cut = cut[:sp]
    return cut.rstrip(",.;:!?") + "..."


def fit_font_size(text, box_width_inches, target_height_pt, base_size, min_size=10):
    chars_per_line = max(1, int(box_width_inches * 72 / (base_size * 0.55)))
    lines = max(1, len(text) // chars_per_line + 1)
    est = lines * base_size * 1.3
    if est <= target_height_pt:
        return base_size
    return max(min_size, int(base_size * target_height_pt / est))


def fmt_val(v):
    return str(int(v)) if abs(v - int(v)) < 0.01 else "{:.1f}".format(v)


def clean_bullets(raw, limit=4):
    out = []
    for b in raw or []:
        t = str(b).strip().strip('"\'«»`·—– ')
        if len(t) < 5:
            continue
        out.append(t[:250])
        if len(out) >= limit:
            break
    return out


def chart_rows(chart):
    rows = []
    for d in (chart or {}).get("data") or []:
        if not isinstance(d, dict):
            continue
        label = str(d.get("label", "")).strip()[:40]
        try:
            value = float(d.get("value", 0))
        except (TypeError, ValueError):
            continue
        if label and value > 0:
            rows.append((label, value))
        if len(rows) >= 6:
            break
    return rows if len(rows) >= 2 else []


def add_title_slide(prs, content, pal, s, img, date_str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, pal["bg"])
    add_rect(slide, Inches(-1.8), Inches(4.8), Inches(5.5), Inches(5.5), pal["accent2"], MSO_SHAPE.OVAL)
    add_rect(slide, Inches(10.8), Inches(-2.5), Inches(5.5), Inches(5.5), pal["accent"], MSO_SHAPE.OVAL)

    title_text = str(content.get("title") or s.topic)
    subtitle_text = str(content.get("subtitle") or "")
    intro_text = str(content.get("intro") or "")

    if img:
        tw = Inches(7.0)
        ts = fit_font_size(title_text, 7.0, 180, 54, min_size=28)
        add_text_box(slide, Inches(0.8), Inches(1.2), tw, Inches(2.8),
                     title_text, ts, pal["text"], bold=True, font=pal["hfont"], line_spacing=1.1)
        add_rect(slide, Inches(0.85), Inches(4.1), Inches(3.2), Inches(0.08), pal["accent"])
        if subtitle_text:
            ss = fit_font_size(subtitle_text, 7.0, 50, 22, min_size=14)
            add_text_box(slide, Inches(0.85), Inches(4.35), tw, Inches(0.7),
                         subtitle_text, ss, pal["muted"], font=pal["bfont"])
        if intro_text:
            it = truncate_text(intro_text, 200)
            ist = fit_font_size(it, 7.0, 80, 18, min_size=12)
            add_text_box(slide, Inches(0.85), Inches(5.1), tw, Inches(1.2),
                         it, ist, pal["accent"], italic=True, font=pal["bfont"])
        px, py, pw, ph = Inches(8.2), Inches(1.0), Inches(4.6), Inches(5.2)
        add_rect(slide, px - Inches(0.06), py - Inches(0.06), pw + Inches(0.12), ph + Inches(0.12), pal["accent"])
        slide.shapes.add_picture(io.BytesIO(img), px, py, width=pw, height=ph)
    else:
        ts = fit_font_size(title_text, 11.5, 200, 60, min_size=32)
        add_text_box(slide, Inches(0.9), Inches(1.5), Inches(11.5), Inches(3.0),
                     title_text, ts, pal["text"], bold=True, align=PP_ALIGN.CENTER,
                     font=pal["hfont"], line_spacing=1.1)
        add_rect(slide, Inches(5.0), Inches(4.6), Inches(3.3), Inches(0.08), pal["accent"])
        if subtitle_text:
            ss = fit_font_size(subtitle_text, 11.5, 50, 24, min_size=16)
            add_text_box(slide, Inches(0.9), Inches(4.85), Inches(11.5), Inches(0.8),
                         subtitle_text, ss, pal["muted"], align=PP_ALIGN.CENTER, font=pal["bfont"])
        if intro_text:
            it = truncate_text(intro_text, 250)
            ist = fit_font_size(it, 11.5, 80, 20, min_size=14)
            add_text_box(slide, Inches(1.5), Inches(5.7), Inches(10.3), Inches(1.0),
                         it, ist, pal["accent"], italic=True, align=PP_ALIGN.CENTER, font=pal["bfont"])
    add_text_box(slide, Inches(0.5), Inches(7.05), Inches(5.0), Inches(0.35),
                 "📅 " + date_str, 11, pal["muted"], font=pal["bfont"])


def add_content_slide(prs, item, pal, num, total, img, date_str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, pal["bg"])
    add_rect(slide, 0, 0, Inches(0.15), prs.slide_height, pal["accent2"])
    add_rect(slide, 0, 0, prs.slide_width, Inches(0.08), pal["accent"])

    title_text = str(item.get("title") or ("Слайд " + str(num)))
    lead_text = str(item.get("lead") or "")
    bullets = clean_bullets(item.get("bullets"), 4)
    scheme_raw = item.get("scheme") or []
    fact_text = str(item.get("fact") or "")

    header = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(12.5), Inches(0.95))
    htf = header.text_frame
    htf.word_wrap = True
    hp = htf.paragraphs[0]
    r1 = hp.add_run()
    r1.text = "{:02d}  ".format(num - 1)
    r1.font.size = Pt(36)
    r1.font.bold = True
    r1.font.color.rgb = pal["accent"]
    r1.font.name = pal["hfont"]
    r2 = hp.add_run()
    r2.text = truncate_text(title_text, 60)
    r2.font.size = Pt(36)
    r2.font.bold = True
    r2.font.color.rgb = pal["text"]
    r2.font.name = pal["hfont"]
    add_rect(slide, Inches(0.55), Inches(1.18), Inches(2.8), Inches(0.06), pal["accent"])

    current_y = Inches(1.35)
    if lead_text:
        lt = truncate_text(lead_text, 180)
        ls = fit_font_size(lt, 12.0, 35, 17, min_size=13)
        add_text_box(slide, Inches(0.55), current_y, Inches(12.0), Inches(0.5),
                     lt, ls, pal["muted"], italic=True, font=pal["bfont"])
        current_y = Inches(1.85)

    if img:
        bullets_w = Inches(7.8)
        pic_x, pic_y, pic_w, pic_h = Inches(8.6), current_y, Inches(4.2), Inches(3.0)
    else:
        bullets_w = Inches(12.0)
        pic_x = None

    if bullets:
        avail_emu = Inches(3.2) if img else Inches(4.5)
        avail_pt = avail_emu / 12700
        per_pt = avail_pt / max(len(bullets), 1)
        bsize = min(17, max(13, int(per_pt / 3.5)))
        tb = slide.shapes.add_textbox(Inches(0.55), current_y, bullets_w, avail_emu)
        tf = tb.text_frame
        tf.word_wrap = True
        for bi, bullet in enumerate(bullets):
            p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
            p.space_after = Pt(8)
            p.line_spacing = 1.2
            rb1 = p.add_run()
            rb1.text = "▸ "
            rb1.font.size = Pt(bsize)
            rb1.font.bold = True
            rb1.font.color.rgb = pal["accent"]
            rb1.font.name = pal["bfont"]
            rb2 = p.add_run()
            rb2.text = truncate_text(bullet, 160 if img else 200)
            rb2.font.size = Pt(bsize)
            rb2.font.color.rgb = pal["text"]
            rb2.font.name = pal["bfont"]

    if img and pic_x is not None:
        add_rect(slide, pic_x - Inches(0.05), pic_y - Inches(0.05),
                 pic_w + Inches(0.1), pic_h + Inches(0.1), pal["panel"])
        add_rect(slide, pic_x - Inches(0.03), pic_y - Inches(0.03),
                 pic_w + Inches(0.06), pic_h + Inches(0.06), pal["accent"])
        slide.shapes.add_picture(io.BytesIO(img), pic_x, pic_y, width=pic_w, height=pic_h)

    scheme_y = Inches(5.0)
    valid_scheme = []
    for si in scheme_raw:
        clean = str(si).strip()
        if len(clean) >= 5 and not clean.startswith("Шаг"):
            valid_scheme.append(truncate_text(clean, 40))

    if len(valid_scheme) >= 2:
        n = min(len(valid_scheme), 4)
        box_w, gap, arrow_w = Inches(2.6), Inches(0.5), Inches(0.35)
        total_w = n * box_w + (n - 1) * (gap + arrow_w)
        start_x = int((Inches(13.333) - total_w) / 2)
        for si, step in enumerate(valid_scheme[:4]):
            bx = start_x + si * (box_w + gap + arrow_w)
            box = add_rounded_rect(slide, bx, scheme_y, box_w, Inches(1.1),
                                   pal["panel"], pal["accent"], Pt(1.5))
            btf = box.text_frame
            btf.word_wrap = True
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            btf.margin_left = Inches(0.1)
            btf.margin_right = Inches(0.1)
            pnum = btf.paragraphs[0]
            rn = pnum.add_run()
            rn.text = str(si + 1) + ". "
            rn.font.size = Pt(14)
            rn.font.bold = True
            rn.font.color.rgb = pal["accent"]
            rn.font.name = pal["bfont"]
            ptxt = btf.add_paragraph()
            rt = ptxt.add_run()
            rt.text = step
            rt.font.size = Pt(13)
            rt.font.bold = True
            rt.font.color.rgb = pal["text"]
            rt.font.name = pal["bfont"]
            ptxt.alignment = PP_ALIGN.CENTER
            if si < n - 1:
                add_rect(slide, bx + box_w + Inches(0.05), scheme_y + Inches(0.4),
                         arrow_w, Inches(0.25), pal["accent"], MSO_SHAPE.RIGHT_ARROW)
        if fact_text:
            fy = Inches(4.55)
            add_rect(slide, Inches(0.5), fy, Inches(12.3), Inches(0.35), pal["panel"], MSO_SHAPE.ROUNDED_RECTANGLE)
            add_text_box(slide, Inches(0.7), fy + Inches(0.03), Inches(11.9), Inches(0.3),
                         "💡 " + truncate_text(fact_text, 150), 13, pal["accent"], italic=True, font=pal["bfont"])
    elif fact_text:
        add_rounded_rect(slide, Inches(0.5), scheme_y, Inches(12.3), Inches(1.0),
                         pal["panel"], pal["accent2"], Pt(1.5))
        add_text_box(slide, Inches(0.8), scheme_y + Inches(0.15), Inches(11.7), Inches(0.7),
                     "💡 " + truncate_text(fact_text, 200), 16, pal["text"], italic=True, font=pal["bfont"])

    add_text_box(slide, Inches(11.9), Inches(7.1), Inches(1.3), Inches(0.3),
                 str(num) + " / " + str(total), 11, pal["muted"], align=PP_ALIGN.RIGHT, font=pal["bfont"])
    notes = slide.notes_slide.notes_text_frame
    notes.text = str(item.get("speaker_notes") or title_text)


def add_stats_slide(prs, stats, pal, num, total, date_str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, pal["bg"])
    add_rect(slide, 0, 0, Inches(0.15), prs.slide_height, pal["accent2"])
    add_rect(slide, 0, 0, prs.slide_width, Inches(0.08), pal["accent"])
    add_text_box(slide, Inches(0.6), Inches(0.3), Inches(12.1), Inches(0.8),
                 "Ключевые цифры", 36, pal["text"], bold=True, font=pal["hfont"])
    add_rect(slide, Inches(0.62), Inches(1.15), Inches(2.4), Inches(0.06), pal["accent"])
    n = min(len(stats), 3)
    card_w, gap = Inches(3.6), Inches(0.5)
    total_w = n * card_w + (n - 1) * gap
    start_x = int((prs.slide_width - total_w) / 2)
    for i, st in enumerate(stats[:3]):
        cx, cy, ch = start_x + i * (card_w + gap), Inches(1.8), Inches(3.5)
        add_rounded_rect(slide, cx, cy, card_w, ch, pal["panel"], pal["accent"], Pt(2))
        add_rect(slide, cx + Inches(0.25), cy + Inches(0.25), Inches(0.6), Inches(0.07), pal["accent"])
        value = str(st.get("value", "?")) if isinstance(st, dict) else str(st)
        label = str(st.get("label", "")) if isinstance(st, dict) else ""
        vs = fit_font_size(value, 3.2, 80, 52, min_size=28)
        add_text_box(slide, cx + Inches(0.2), cy + Inches(0.6), card_w - Inches(0.4), Inches(1.5),
                     value, vs, pal["accent"], bold=True, align=PP_ALIGN.CENTER, font=pal["hfont"])
        lsz = fit_font_size(label, 3.2, 60, 18, min_size=12)
        add_text_box(slide, cx + Inches(0.2), cy + Inches(2.2), card_w - Inches(0.4), Inches(1.0),
                     label, lsz, pal["muted"], align=PP_ALIGN.CENTER, font=pal["bfont"])
    add_text_box(slide, Inches(11.9), Inches(7.1), Inches(1.3), Inches(0.3),
                 str(num) + " / " + str(total), 11, pal["muted"], align=PP_ALIGN.RIGHT, font=pal["bfont"])


# НОВЫЙ ДАШБОРД вместо уродливой диаграммы: всё рисуется фигурами в цветах темы
def add_data_slide(prs, chart, rows, pal, num, total, date_str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, pal["bg"])
    add_rect(slide, 0, 0, Inches(0.15), prs.slide_height, pal["accent2"])
    add_rect(slide, 0, 0, prs.slide_width, Inches(0.08), pal["accent"])

    title = str(chart.get("title") or "Данные в цифрах")
    add_text_box(slide, Inches(0.6), Inches(0.3), Inches(12.1), Inches(0.8),
                 truncate_text(title, 55), 36, pal["text"], bold=True, font=pal["hfont"])
    add_rect(slide, Inches(0.62), Inches(1.15), Inches(2.4), Inches(0.06), pal["accent"])
    add_text_box(slide, Inches(0.62), Inches(1.28), Inches(12.0), Inches(0.4),
                 "Наглядное распределение значений", 15, pal["muted"], italic=True, font=pal["bfont"])

    total_sum = sum(v for _, v in rows)
    max_val = max(v for _, v in rows)
    leader_label, leader_val = max(rows, key=lambda r: r[1])
    leader_pct = (leader_val / total_sum * 100) if total_sum > 0 else 0
    is_pie = str(chart.get("type", "")).lower() == "pie"

    # Левая карточка "ВСЕГО" + инсайт
    lx, ly, lw, lh = Inches(0.6), Inches(1.85), Inches(3.3), Inches(5.0)
    add_rounded_rect(slide, lx, ly, lw, lh, pal["panel"], pal["accent"], Pt(1.5))
    add_text_box(slide, lx + Inches(0.25), ly + Inches(0.3), lw - Inches(0.5), Inches(0.35),
                 "ВСЕГО", 13, pal["muted"], bold=True, font=pal["bfont"])
    if is_pie and 95 <= total_sum <= 105:
        total_display = "100%"
        total_label = "сумма долей"
    else:
        total_display = fmt_val(total_sum)
        total_label = "по всем категориям"
    ts = fit_font_size(total_display, 2.8, 70, 46, min_size=26)
    add_text_box(slide, lx + Inches(0.2), ly + Inches(0.7), lw - Inches(0.4), Inches(1.1),
                 total_display, ts, pal["accent"], bold=True, font=pal["hfont"])
    add_text_box(slide, lx + Inches(0.25), ly + Inches(1.85), lw - Inches(0.5), Inches(0.35),
                 total_label, 12, pal["muted"], font=pal["bfont"])
    add_rect(slide, lx + Inches(0.25), ly + Inches(2.35), lw - Inches(0.5), Inches(0.03),
             mix(pal["accent"], pal["bg"], 0.6))
    add_text_box(slide, lx + Inches(0.25), ly + Inches(2.55), lw - Inches(0.5), Inches(0.3),
                 "🏆 ЛИДЕР", 12, pal["muted"], bold=True, font=pal["bfont"])
    add_text_box(slide, lx + Inches(0.25), ly + Inches(2.9), lw - Inches(0.5), Inches(0.7),
                 truncate_text(leader_label, 26), 17, pal["text"], bold=True, font=pal["bfont"])
    add_text_box(slide, lx + Inches(0.25), ly + Inches(3.6), lw - Inches(0.5), Inches(0.5),
                 "{:.0f}% всех значений".format(leader_pct), 20, pal["accent"], bold=True, font=pal["hfont"])
    add_text_box(slide, lx + Inches(0.25), ly + Inches(4.25), lw - Inches(0.5), Inches(0.5),
                 "Категорий: " + str(len(rows)), 13, pal["muted"], font=pal["bfont"])

    # Правая зона: полосы с крупными цифрами
    rx, rw = Inches(4.35), Inches(8.35)
    track_color = mix(pal["accent"], pal["bg"], 0.85)
    bar_other = mix(pal["accent"], pal["bg"], 0.45)
    step = 0.85
    for i, (label, value) in enumerate(rows[:6]):
        ry = Inches(1.85 + i * step)
        pct = (value / total_sum * 100) if total_sum > 0 else 0
        is_leader = (label == leader_label and value == leader_val)
        add_text_box(slide, rx, ry, Inches(5.6), Inches(0.32),
                     truncate_text(label, 34), 15, pal["text"], bold=True, font=pal["bfont"])
        val_color = pal["accent"] if is_leader else pal["text"]
        add_text_box(slide, rx + rw - Inches(2.6), ry - Inches(0.04), Inches(2.6), Inches(0.4),
                     fmt_val(value), 19, val_color, bold=True, align=PP_ALIGN.RIGHT, font=pal["hfont"])
        bar_y = ry + Inches(0.38)
        add_rounded_rect(slide, rx, bar_y, rw, Inches(0.26), track_color)
        fill_w = max(Inches(0.35), int(rw * (value / max_val)))
        fill_color = pal["accent"] if is_leader else bar_other
        add_rounded_rect(slide, rx, bar_y, fill_w, Inches(0.26), fill_color)
        add_text_box(slide, rx, bar_y + Inches(0.28), rw, Inches(0.2),
                     "{:.0f}%".format(pct), 11, pal["muted"], font=pal["bfont"])

    add_text_box(slide, Inches(11.9), Inches(7.1), Inches(1.3), Inches(0.3),
                 str(num) + " / " + str(total), 11, pal["muted"], align=PP_ALIGN.RIGHT, font=pal["bfont"])
    notes = slide.notes_slide.notes_text_frame
    notes.text = "Подчеркните лидера: " + leader_label + " ({:.0f}%).".format(leader_pct)


def add_final_slide(prs, content, pal, num, total, date_str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, pal["accent2"])
    add_rect(slide, Inches(-1.5), Inches(-2.0), Inches(5.0), Inches(5.0), pal["accent"], MSO_SHAPE.OVAL)
    add_rect(slide, Inches(10.0), Inches(5.0), Inches(5.0), Inches(5.0), pal["bg"], MSO_SHAPE.OVAL)
    conclusion = truncate_text(str(content.get("conclusion") or "Спасибо за внимание!"), 300)
    cs = fit_font_size(conclusion, 10.0, 120, 26, min_size=18)
    add_text_box(slide, Inches(1.5), Inches(1.8), Inches(10.3), Inches(2.0),
                 conclusion, cs, WHITE, align=PP_ALIGN.CENTER, font=pal["bfont"], line_spacing=1.3)
    add_text_box(slide, Inches(1.5), Inches(4.0), Inches(10.3), Inches(1.5),
                 "СПАСИБО ЗА ВНИМАНИЕ!", 52, WHITE, bold=True, align=PP_ALIGN.CENTER, font=pal["hfont"])
    add_text_box(slide, Inches(11.9), Inches(7.1), Inches(1.3), Inches(0.3),
                 str(num) + " / " + str(total), 11, WHITE, align=PP_ALIGN.RIGHT, font=pal["bfont"])


def build_pptx(content, s, slide_imgs, title_img):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = str(content.get("title") or s.topic)
    prs.core_properties.subject = s.topic
    prs.core_properties.author = "Presentation Bot v" + VER
    prs.core_properties.created = datetime.now()
    date_str = datetime.now().strftime("%d.%m.%Y")

    key = resolve_style(s)
    pal = dict(PALETTES.get(key, PALETTES["dark"]))
    hfont, bfont = THEME_FONTS.get(key, ("Segoe UI", "Calibri"))
    pal["hfont"], pal["bfont"] = hfont, bfont

    slides = content.get("slides", [])[:s.count]
    stats = content.get("stats") or []
    has_stats = isinstance(stats, list) and bool(stats)
    rows = chart_rows(content.get("chart"))
    has_chart = bool(rows)
    total = 1 + len(slides) + (1 if has_stats else 0) + (1 if has_chart else 0) + 1

    add_title_slide(prs, content, pal, s, title_img, date_str)
    num = 2
    for i, item in enumerate(slides):
        img = slide_imgs[i] if i < len(slide_imgs) else None
        add_content_slide(prs, item, pal, num, total, img, date_str)
        num += 1
    if has_stats:
        add_stats_slide(prs, stats, pal, num, total, date_str)
        num += 1
    if has_chart:
        add_data_slide(prs, content.get("chart"), rows, pal, num, total, date_str)
        num += 1
    add_final_slide(prs, content, pal, num, total, date_str)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


async def rebuild_and_send(update, context, s):
    if not s.last_content or s.last_imgs is None:
        await update.message.reply_text("❌ Нет данных для пересборки")
        return
    try:
        data = build_pptx(s.last_content, s, s.last_imgs, s.last_title_img)
        name = re.sub(r"[^\w\- ]+", "", s.topic).strip()[:40] or "presentation"
        await context.bot.send_document(
            chat_id=update.effective_chat.id,
            document=InputFile(io.BytesIO(data), filename=name + ".pptx"),
            caption="✅ Слайд обновлён, новый файл выше 👆",
        )
    except Exception as e:
        log.exception("rebuild failed")
        await update.message.reply_text("😔 Ошибка пересборки: " + str(e)[:200])


STAGE_MESSAGES = [
    "🧠 GigaChat пишет текст по твоему запросу…",
    "🖼 Ищу подходящие фотографии…",
    "🎨 Оформляю слайды…",
    "📦 Готовлю файл…",
    "✅ Презентация готова!",
]


async def send_stage(status_msg, idx):
    try:
        await status_msg.edit_text(STAGE_MESSAGES[min(idx, len(STAGE_MESSAGES) - 1)])
    except Exception:
        pass


async def generate_simple_flow(update, context, s):
    chat_id = update.effective_chat.id
    status_msg = update.effective_message
    s.busy = True
    t0 = time.monotonic()
    try:
        await send_stage(status_msg, 0)
        source = "AI"
        ai_error = ""
        wiki_thumb = None
        try:
            content = await ask_ai_multi(s)
        except Exception as e:
            ai_error = str(e)[:150]
            log.warning("AI failed: %s", e)
            try:
                content, wiki_thumb = await smart_fallback_from_wikipedia(s)
                source = "wiki"
            except Exception as we:
                log.error("Wiki fallback failed: %s", we)
                content = {
                    "title": s.topic,
                    "subtitle": "Обзор темы",
                    "img": s.topic,
                    "intro": "Презентация по запросу «" + s.topic + "».",
                    "slides": [
                        {"title": "Введение в тему", "lead": "Знакомство с предметом",
                         "img": s.topic,
                         "bullets": ["Актуальность темы в современном мире",
                                     "Основные понятия и определения области",
                                     "Исторический контекст возникновения вопроса",
                                     "Цели и задачи нашего рассмотрения"],
                         "scheme": ["Определение термина", "Контекст проблемы", "Актуальность сегодня"],
                         "fact": "", "speaker_notes": "Представьте тему."},
                        {"title": "Ключевые аспекты", "lead": "Основные стороны вопроса",
                         "img": s.topic + " details",
                         "bullets": ["Первый аспект требует детального изучения",
                                     "Второй компонент играет значительную роль",
                                     "Третий фактор определяет развитие области",
                                     "Все элементы образуют целостную систему"],
                         "scheme": ["Анализ компонентов", "Взаимосвязи элементов", "Системный подход"],
                         "fact": "", "speaker_notes": "Раскройте аспекты."},
                        {"title": "Практическое значение", "lead": "Применение в реальной жизни",
                         "img": s.topic + " application",
                         "bullets": ["Внедрение даёт измеримые результаты",
                                     "Реальные кейсы подтверждают эффективность",
                                     "Экономический эффект значителен и растёт",
                                     "Влияние распространяется на многие сферы"],
                         "scheme": ["Теория к практике", "Пилотные проекты", "Масштабирование"],
                         "fact": "", "speaker_notes": "Приведите примеры."},
                        {"title": "Выводы и перспективы", "lead": "Итоги рассмотрения",
                         "img": s.topic,
                         "bullets": ["Тема обладает высоким потенциалом развития",
                                     "Необходим мониторинг новых тенденций",
                                     "Междисциплинарный подход усиливает понимание",
                                     "Каждый может внести вклад в область"],
                         "scheme": ["Обобщение знаний", "Оценка перспектив", "Призыв к действию"],
                         "fact": "", "speaker_notes": "Подведите итог."},
                    ],
                    "stats": [], "chart": None,
                    "conclusion": "Мы рассмотрели ключевые аспекты запроса «" + s.topic + "».",
                }
                source = "stub"

        raw_slides = content.get("slides", [])[:s.count]
        good_slides = [sl for sl in raw_slides if sl.get("title") and len(sl.get("bullets") or []) >= 2]
        slides = good_slides if len(good_slides) >= 2 else raw_slides
        content["slides"] = slides
        s.last_content = content

        await send_stage(status_msg, 1)
        queries = [str(it.get("img") or it.get("title") or s.topic) for it in slides]
        slide_imgs = await fetch_images_parallel(queries, limit=6, quality=85)

        title_img = None
        if wiki_thumb:
            try:
                async with aiohttp.ClientSession(headers=HTTP_HEADERS, timeout=aiohttp.ClientTimeout(total=8)) as sess:
                    title_img = await _download_image(sess, wiki_thumb, 85)
            except Exception:
                pass
        if not title_img:
            try:
                res = await fetch_images_parallel([str(content.get("img") or s.topic)], limit=1, quality=85)
                title_img = res[0] if res else None
            except Exception:
                pass

        pics = sum(1 for x in slide_imgs if x) + (1 if title_img else 0)
        s.last_imgs = slide_imgs
        s.last_title_img = title_img

        await send_stage(status_msg, 2)
        data = build_pptx(content, s, slide_imgs, title_img)
        size_mb = len(data) / (1024 * 1024)
        if size_mb > 7:
            slide_imgs = await fetch_images_parallel(queries, limit=6, quality=55)
            s.last_imgs = slide_imgs
            data = build_pptx(content, s, slide_imgs, title_img)
            size_mb = len(data) / (1024 * 1024)

        await send_stage(status_msg, 3)
        name = re.sub(r"[^\w\- ]+", "", s.topic).strip()[:40] or "presentation"
        secs = int(time.monotonic() - t0)
        words = sum(len(str(b).split()) for sl in slides for b in sl.get("bullets", []))
        caption = "✅ Готово за " + str(secs) + "с!\n"
        caption += "🎨 " + PALETTE_NAMES.get(resolve_style(s), "") + " | 🖼 " + str(pics) + " фото | 📝 " + str(words) + " слов\n"
        caption += "v" + VER + " | " + str(len(slides)) + " слайдов | " + "{:.1f}".format(size_mb) + " MB"
        if source == "AI":
            caption += "\n🤖 GigaChat: " + str(content.get("_model", "")) + " — текст по твоему запросу"
        elif source == "wiki":
            caption += "\n⚠️ GigaChat недоступен (" + ai_error + ") → Википедия"
        else:
            caption += "\n⚠️ Резервная генерация"

        await context.bot.send_document(
            chat_id=chat_id,
            document=InputFile(io.BytesIO(data), filename=name + ".pptx"),
            caption=caption,
        )

        kb_rows, btn_row = [], []
        for i in range(1, min(len(slides), 8) + 1):
            btn_row.append(InlineKeyboardButton(str(i), callback_data="edit:" + str(i)))
            if len(btn_row) == 4:
                kb_rows.append(btn_row)
                btn_row = []
        if btn_row:
            kb_rows.append(btn_row)
        kb_rows.append([InlineKeyboardButton("🔄 Перегенерировать", callback_data="regen")])
        await context.bot.send_message(
            chat_id, "✏️ Нажми номер слайда и напиши новый заголовок:",
            reply_markup=InlineKeyboardMarkup(kb_rows),
        )
        await send_stage(status_msg, 4)
    except Exception as e:
        log.exception("generation failed")
        try:
            await status_msg.edit_text(
                "😔 Не получилось создать презентацию.\nПричина: "
                + (type(e).__name__ + ": " + str(e))[:300] + "\n\nПопробуй: /start"
            )
        except Exception:
            pass
    finally:
        s.busy = False


async def health(_request):
    return web.Response(text="OK")


async def main():
    log.info("=" * 50)
    log.info("Version %s | BOT_TOKEN: %s | CLIENT_ID: %s | AUTH_KEY: %s",
             VER,
             "YES" if BOT_TOKEN else "NO",
             "YES" if GIGACHAT_CLIENT_ID else "NO",
             "YES" if GIGACHAT_AUTH_KEY else "NO")
    log.info("=" * 50)
    if not BOT_TOKEN:
        log.error("Set BOT_TOKEN!")
        return
    if not GIGACHAT_AUTH_KEY:
        log.error("Set GIGACHAT_AUTH_KEY!")
        return

    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("status", cmd_status))
    app.add_handler(CommandHandler("content", cmd_content))
    app.add_handler(CommandHandler("cancel", cmd_cancel))
    app.add_handler(CallbackQueryHandler(on_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_message))

    await app.initialize()
    await app.start()
    await app.updater.start_polling(drop_pending_updates=True)
    log.info("Bot started, version %s", VER)

    webapp = web.Application()
    webapp.router.add_get("/", health)
    webapp.router.add_get("/health", health)
    runner = web.AppRunner(webapp)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    log.info("Web server on port %s", PORT)

    try:
        await asyncio.Event().wait()
    finally:
        await runner.cleanup()
        await app.updater.stop()
        await app.stop()
        await app.shutdown()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        pass