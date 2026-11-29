import asyncio
import base64
import io
import json
import logging
import math
import os
import re
import ssl
import time
import uuid
import zlib
from datetime import datetime

import aiohttp
from aiohttp import web
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile, Update
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler, ContextTypes, MessageHandler, filters,
)

logging.basicConfig(format="%(asctime)s %(levelname)s %(name)s: %(message)s", level=logging.INFO)
log = logging.getLogger("presentation-bot")

VER = "32"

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
HTTP_HEADERS = {"User-Agent": "presentation-bot/7.0 (telegram bot)"}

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
    return " ".join(TYPO_FIXES.get(w.lower().strip(".,!?;:"), w) for w in text.split(" "))


PALETTE_NAMES = {
    "dark": "🌙 тёмная", "light": "☀️ светлая", "color": "🎨 яркая",
    "med": "💊 медицинская", "space": "🚀 космическая", "nature": "🌿 природная",
    "finance": "💰 деловая", "tech": "🤖 техно", "edu": "🎓 учебная",
    "sport": "🏆 спортивная", "art": "🎭 творческая", "food": "🍳 кулинарная",
    "travel": "✈️ путешествия", "history": "📜 история", "science": "🔬 наука",
    "music": "🎵 музыка", "gaming": "🎮 игры", "fashion": "👗 мода",
    "auto": "🚗 авто", "real_estate": "🏠 недвижимость", "psychology": "🧠 психология",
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

THEME_RULES = (
    ("med", 2, ("медиц", "здоров", "врач", "больн", "лекар", "клиник", "диагност", "пациент", "болезн", "хирург", "health", "medical", "doctor", "hospital")),
    ("food", 2, ("еда", "кулинар", "рецепт", "готов", "приготов", "ужин", "обед", "завтрак", "блюд", "паст", "cook", "dinner", "food", "dish", "pasta")),
    ("space", 2, ("косм", "звезд", "планет", "вселен", "галакт", "ракет", "луна", "марс", "orbit", "rocket", "moon", "mars", "space")),
    ("nature", 2, ("природ", "экол", "лес", "растен", "животн", "климат", "океан", "forest", "animal", "climate", "nature")),
    ("finance", 2, ("финанс", "деньг", "банк", "инвест", "эконом", "бизнес", "прибыл", "акци", "крипт", "budget", "stock", "profit", "finance")),
    ("sport", 2, ("спорт", "футбол", "фитнес", "олимп", "хокке", "баскетбол", "теннис", "match", "fitness", "sport")),
    ("travel", 2, ("путешеств", "туризм", "отпуск", "экскурс", "город", "стран", "travel", "trip", "tourism")),
    ("history", 2, ("истор", "древн", "войн", "импер", "цар", "средневек", "history", "war", "empire")),
    ("science", 2, ("наук", "физик", "хим", "биолог", "математ", "геолог", "астроном", "physics", "chemistry", "biology", "science")),
    ("auto", 2, ("авто", "машин", "автомобил", "транспорт", "электрокар", "car", "vehicle", "transport")),
    ("real_estate", 2, ("недвижим", "квартир", "аренд", "ипотек", "дом", "строитель", "property", "mortgage", "house")),
    ("psychology", 2, ("психолог", "мозг", "сознан", "эмоц", "терап", "стресс", "mind", "brain", "emotion", "psychology")),
    ("edu", 2, ("школ", "учеб", "образован", "курс", "студент", "преподав", "лекция", "экзамен", "теплиц", "урожай", "school", "student", "education")),
    ("gaming", 2, ("игр", "геймер", "видеоигр", "консол", "квест", "game", "gaming", "quest")),
    ("fashion", 2, ("мода", "стиль", "одежд", "бренд", "fashion", "style", "wear")),
    ("music", 2, ("музык", "песн", "концерт", "альбом", "music", "song", "concert")),
    ("art", 2, ("искусство", "искусства", "искусстве", "живопис", "театр", "кино", "скульптур", "галере", "art", "painting", "theatre", "cinema")),
    ("tech", 1, ("техно", "робот", "программ", "нейросет", "искусственн", "интеллект", "компьютер", "интернет", "цифров", "ии", "ai", "computer", "digital", "code", "robot")),
)


def auto_style(topic):
    words = re.findall(r"[a-zа-яё]+", (topic or "").lower())
    best, bs, bt = None, 0.0, 0
    for theme, tier, kws in THEME_RULES:
        sc = 0.0
        for kw in kws:
            for w in words:
                if (len(kw) >= 3 and w.startswith(kw)) or (len(kw) < 3 and w == kw):
                    sc += tier * 2 + min(len(kw), 10) / 10.0
                    break
        if sc > 0 and (tier > bt or (tier == bt and sc > bs)):
            best, bs, bt = theme, sc, tier
    if best:
        return best
    pool = ("dark", "light", "color", "space", "tech", "nature")
    return pool[zlib.crc32((topic or "").encode("utf-8")) % len(pool)]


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


def get_session(uid):
    if uid not in sessions:
        sessions[uid] = Session()
    return sessions[uid]


def resolve_style(s):
    return auto_style(s.topic) if s.style == "auto" else s.style


def style_label(s):
    if s.style == "auto":
        return "🪄 авто → " + PALETTE_NAMES.get(auto_style(s.topic), "")
    return PALETTE_NAMES.get(s.style, s.style)


def mark(sel, t):
    return ("✅ " + t) if sel else t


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
        hr = []
        for i, h in enumerate(s.history[-3:], 1):
            hr.append(InlineKeyboardButton(h[:12] + "..." if len(h) > 12 else h, callback_data="hidx:" + str(i)))
        if hr:
            rows.append(hr)
    rows.append([InlineKeyboardButton("🚀 Создать презентацию", callback_data="go")])
    return InlineKeyboardMarkup(rows)


def settings_text(s):
    extra = "\n📄 Текст-основа: " + str(len(s.source)) + " символов" if s.source else ""
    return ("📌 Тема: " + s.topic + extra + "\n\n🔢 Слайдов: " + str(s.count) +
            " (ровно столько в файле)\n🎨 Оформление: " + style_label(s) +
            "\n\nНастрой и жми «Создать».\nКоманды: /help, /status, /content")


async def refresh(q, s):
    try:
        await q.edit_message_text(settings_text(s), reply_markup=settings_keyboard(s))
    except Exception:
        pass


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    sessions[update.effective_user.id] = Session()
    st = "✅ Ключи GigaChat на месте. Проверка: /status" if GIGACHAT_AUTH_KEY else "⚠️ Ключи GigaChat не найдены!"
    await update.message.reply_text(
        "Привет! Я делаю презентации .pptx строго по твоему запросу.\n\n"
        "• Короткое сообщение = тема\n• Длинный текст (220+ символов) = презентация по нему\n"
        "• Число слайдов = точное количество страниц\n• Фото только по точной теме слайда\n\n"
        + st + "\n\n(версия " + VER + ")")


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    m = await update.message.reply_text("🔑 Проверяю GigaChat...")
    if not GIGACHAT_AUTH_KEY:
        await m.edit_text("❌ GIGACHAT_AUTH_KEY пуста. Добавь в Render → Environment.")
        return
    try:
        tok = await get_gigachat_access_token(force=True)
        models = await get_available_models(tok)
        t = "✅ GigaChat работает!\n\n🔑 Токен получен\n🤖 Модели:\n"
        t += "\n".join("• " + x for x in models[:8]) if models else "• (пробуем GigaChat)"
        await m.edit_text(t)
    except Exception as e:
        await m.edit_text("❌ GigaChat недоступен.\n" + str(e)[:300])


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📚 Справка\n\n1. Тема или длинный текст\n2. Настройки\n3. «Создать»\n\n"
        "/start /status /content /cancel\n\nВерсия " + VER)


async def cmd_content(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    if not s.last_content:
        await update.message.reply_text("❌ Сначала создай презентацию")
        return
    t = "📋 " + str(s.last_content.get("title", s.topic)) + "\n\n"
    for i, sl in enumerate(s.last_content.get("slides", []), 1):
        t += str(i) + ". " + str(sl.get("title", "")) + "\n"
        for b in sl.get("bullets", [])[:3]:
            t += "• " + str(b) + "\n"
        t += "\n"
    await update.message.reply_text(t[:4000])


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    get_session(update.effective_user.id).editing_slide = None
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
            await update.message.reply_text("❌ Слайд не найден")
        return
    if s.busy:
        await update.message.reply_text("⏳ Подожди, я ещё делаю предыдущую.")
        return
    if len(text) > 220:
        s.source = text[:4000]
        s.topic = normalize_topic(text.split("\n")[0].strip()[:80]) or "Презентация по тексту"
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
    d = q.data or ""
    if d.startswith("n:"):
        try:
            s.count = int(d.split(":", 1)[1])
        except ValueError:
            pass
        await q.answer(); await refresh(q, s)
    elif d.startswith("lang:"):
        s.lang = d.split(":", 1)[1]; await q.answer(); await refresh(q, s)
    elif d.startswith("style:"):
        s.style = d.split(":", 1)[1]; await q.answer(); await refresh(q, s)
    elif d.startswith("hidx:"):
        try:
            i = int(d.split(":", 1)[1]) - 1
            rec = s.history[-3:]
            if 0 <= i < len(rec):
                s.topic = rec[i]; s.source = ""
                await q.answer(); await refresh(q, s)
            else:
                await q.answer("Тема удалена")
        except ValueError:
            await q.answer("Ошибка")
    elif d.startswith("edit:"):
        if not s.last_content:
            await q.answer("Сначала создай презентацию"); return
        try:
            s.editing_slide = int(d.split(":", 1)[1])
        except ValueError:
            await q.answer("Ошибка"); return
        await q.answer()
        await q.message.reply_text("✏️ Новый заголовок слайда " + str(s.editing_slide) + " (или /cancel)")
    elif d == "go":
        if s.busy:
            await q.answer("Уже генерирую 🙂"); return
        if not s.topic:
            await q.answer("Сначала напиши тему."); return
        await q.answer(); await generate_simple_flow(update, context, s)
    elif d == "regen":
        if s.busy:
            await q.answer("Уже генерирую"); return
        if not s.topic:
            await q.answer("Нет темы"); return
        await q.answer(); await generate_simple_flow(update, context, s)


PROMPT_TEMPLATE = """You are a professional presentation designer and expert content writer.
Return ONLY valid JSON, no markdown fences, no explanations outside JSON.

THE USER'S REQUEST (build the presentation EXACTLY about this):
"__TOPIC__"

JSON structure:
{
  "title": "clean title preserving the EXACT meaning of the request",
  "subtitle": "one catchy phrase",
  "img": "concrete English Wikipedia-style name of the visual subject, 2-4 words, NO decorative adjectives",
  "intro": "2-3 engaging sentences",
  "slides": [ EXACTLY __COUNT__ objects, each:
    {
      "title": "2-5 words, SPECIFIC",
      "lead": "ONE compelling sentence",
      "img": "concrete English Wikipedia-style name of THIS slide's visual subject (exact dish/object/place), 2-4 words, NO words like beautiful/delicious/amazing",
      "bullets": ["exactly 4 strings, 10-18 words, REAL facts/numbers/examples"],
      "scheme": ["exactly 3 strings, 3-7 words, logical steps"],
      "fact": "one surprising fact, max 20 words",
      "speaker_notes": "2-3 sentences"
    }
  ],
  "stats": [3 objects: {"value": "number WITH unit if any", "label": "WHAT it measures, with unit and context"}],
  "chart": {
    "title": "what is measured + unit, e.g. 'Популярность блюд, % заказов'",
    "type": "pie or bar",
    "unit": "string: the measurement unit, e.g. '% заказов' or 'порций за вечер'",
    "data": [4-6 objects with "label" and numeric "value" in that unit]
  },
  "conclusion": "2-3 closing sentences"
}

RULES:
1. Everything strictly in __LANG__ (except img fields which are English).
2. Cover the request precisely; questions get concrete answers.
3. Titles SPECIFIC, never generic.
4. Concrete numbers/names/dates in bullets.
5. Chart and stats MUST state their units so a reader understands what each number means.
6. EXACTLY __COUNT__ slides."""


def extract_json(text):
    text = text.strip()
    m = re.search(r"```(?:json)?\s*([\s\S]*?)\s*```", text)
    if m:
        text = m.group(1)
    a, b = text.find("{"), text.rfind("}")
    return text[a:b + 1] if a != -1 and b > a else None


def _norm_key():
    k = (GIGACHAT_AUTH_KEY or "").strip()
    if k.lower().startswith("basic "):
        k = k[6:].strip()
    if ":" in k:
        k = base64.b64encode(k.encode()).decode()
    return k


_tok = {"t": "", "e": 0.0}
_mod = {"m": [], "ts": 0.0}


async def get_gigachat_access_token(force=False):
    now = time.time()
    if not force and _tok["t"] and now < _tok["e"]:
        return _tok["t"]
    key = _norm_key()
    if not key:
        raise ValueError("GIGACHAT_AUTH_KEY пуст")
    h = {"Authorization": "Basic " + key, "RqUID": str(uuid.uuid4()),
         "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"}
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=20)) as sess:
        async with sess.post(GIGACHAT_OAUTH_URL, data={"scope": GIGACHAT_SCOPE}, headers=h, ssl=GIGACHAT_SSL) as r:
            body = await r.text()
            if r.status != 200:
                raise RuntimeError("OAuth " + str(r.status) + ": " + body[:150])
            d = json.loads(body)
            t = d.get("access_token")
            if not t:
                raise RuntimeError("нет access_token")
            exp = d.get("expires_at")
            _tok["e"] = float(exp) / 1000.0 - 60 if exp else now + 1500
            _tok["t"] = t
            return t


async def get_available_models(token):
    now = time.time()
    if _mod["m"] and now - _mod["ts"] < 3600:
        return _mod["m"]
    try:
        async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=15)) as sess:
            async with sess.get(GIGACHAT_API_BASE + "/models",
                                headers={"Authorization": "Bearer " + token}, ssl=GIGACHAT_SSL) as r:
                if r.status != 200:
                    return []
                d = await r.json(content_type=None)
        ids = [str(x.get("id", "")) for x in d.get("data", [])
               if x.get("id") and "embed" not in str(x.get("id")).lower()]
        _mod["m"], _mod["ts"] = ids, now
        return ids
    except Exception:
        return []


def _prio(av):
    p = ["GigaChat", "GigaChat-2", "GigaChat-Lite", "GigaChat-Plus",
         "GigaChat-2-Pro", "GigaChat-Pro", "GigaChat-2-Max", "GigaChat-Max"]
    if not av:
        return p
    return [x for x in p if x in av] + [x for x in av if x not in p]


async def ask_gigachat(prompt):
    token = await get_gigachat_access_token()
    cands = _prio(await get_available_models(token))
    msgs = [{"role": "system", "content": "Expert presentation writer. Valid JSON only. Follow topic exactly."},
            {"role": "user", "content": prompt}]
    last = "no models"
    for model in cands:
        pay = {"model": model, "messages": msgs, "temperature": 0.4, "max_tokens": 4500}
        try:
            async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=120)) as sess:
                async with sess.post(GIGACHAT_API_BASE + "/chat/completions", json=pay,
                                     headers={"Authorization": "Bearer " + token,
                                              "Content-Type": "application/json"}, ssl=GIGACHAT_SSL) as r:
                    body = await r.text()
                    if r.status == 200:
                        ch = json.loads(body).get("choices") or []
                        c = ch[0].get("message", {}).get("content", "") if ch else ""
                        if c:
                            return c, model
                        last = model + ": empty"; continue
                    if r.status == 401:
                        token = await get_gigachat_access_token(force=True)
                        last = model + ": 401"; continue
                    last = model + ": " + str(r.status) + " " + body[:100]; continue
        except asyncio.TimeoutError:
            last = model + ": timeout"; continue
        except Exception as e:
            last = model + ": " + str(e)[:120]; continue
    raise RuntimeError("GigaChat отказал: " + last)


async def ask_ai_multi(s):
    lang = "Russian" if s.lang == "ru" else "English"
    ai_count = max(1, s.count - 2)
    prompt = (PROMPT_TEMPLATE.replace("__COUNT__", str(ai_count))
              .replace("__LANG__", lang).replace("__TOPIC__", s.topic))
    if s.source:
        prompt += "\n\nSOURCE MATERIAL FROM USER. Base ALL slides