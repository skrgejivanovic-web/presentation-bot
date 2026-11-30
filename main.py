import asyncio
import base64
import io
import json
import logging
import math
import os
import random
import re
import ssl
import time
import urllib.parse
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

VER = "39"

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
FLICKR_FEED = "https://www.flickr.com/services/feeds/photos_public.gne"
HTTP_HEADERS = {"User-Agent": "presentation-bot/14.0 (telegram bot)"}

COUNTS = (3, 5, 7, 10, 12, 15)
MIN_PHOTOS = 5

TYPO_FIXES = {
    "удин": "ужин", "ужинн": "ужин", "завтракк": "завтрак", "обедд": "обед",
    "интелект": "интеллект", "искуственный": "искусственный", "искусствнный": "искусственный",
    "презинтация": "презентация", "приготвить": "приготовить",
    "расказать": "рассказать", "росказать": "рассказать",
    "касмас": "космос", "космас": "космос", "спотр": "спорт", "футболл": "футбол",
    "поликлинека": "поликлиника", "больнеца": "больница",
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
    "ocean": "🌊 морская", "sunset": "🌇 закатная", "candy": "🍬 конфетная",
    "neon": "💚 неоновая", "royal": "👑 королевская", "paper": "📜 бумажная",
    "mint": "🌿 мятная", "lava": "🌋 лавовая", "coffee": "☕ кофейная", "mono": "⬛ монохром",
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
    "ocean": {"bg": RGBColor(0x04, 0x2A, 0x3C), "panel": RGBColor(0x0A, 0x3A, 0x50), "accent": RGBColor(0x2E, 0xD3, 0xC6), "accent2": RGBColor(0x1F, 0x8A, 0xD8), "text": RGBColor(0xE6, 0xF7, 0xF9), "muted": RGBColor(0x9F, 0xC6, 0xD4)},
    "sunset": {"bg": RGBColor(0x2B, 0x10, 0x35), "panel": RGBColor(0x3A, 0x1B, 0x47), "accent": RGBColor(0xFF, 0x7A, 0x59), "accent2": RGBColor(0xFF, 0xC9, 0x4D), "text": RGBColor(0xFF, 0xF0, 0xE6), "muted": RGBColor(0xD8, 0xB8, 0xC8)},
    "candy": {"bg": RGBColor(0xFF, 0xF0, 0xF6), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0xFF, 0x4F, 0x9A), "accent2": RGBColor(0x7A, 0x5C, 0xFF), "text": RGBColor(0x40, 0x20, 0x38), "muted": RGBColor(0x8A, 0x6A, 0x80)},
    "neon": {"bg": RGBColor(0x0A, 0x0A, 0x12), "panel": RGBColor(0x14, 0x14, 0x22), "accent": RGBColor(0x39, 0xFF, 0x8E), "accent2": RGBColor(0xFF, 0x3D, 0xF0), "text": RGBColor(0xE8, 0xFF, 0xF2), "muted": RGBColor(0x9A, 0xB8, 0xA8)},
    "royal": {"bg": RGBColor(0x14, 0x10, 0x2A), "panel": RGBColor(0x20, 0x1A, 0x3C), "accent": RGBColor(0xE8, 0xC4, 0x68), "accent2": RGBColor(0x8A, 0x5C, 0xFF), "text": RGBColor(0xF6, 0xF0, 0xE0), "muted": RGBColor(0xC0, 0xB4, 0xD0)},
    "paper": {"bg": RGBColor(0xF6, 0xF1, 0xE7), "panel": RGBColor(0xFF, 0xFC, 0xF5), "accent": RGBColor(0xB4, 0x55, 0x2D), "accent2": RGBColor(0x4A, 0x6B, 0x57), "text": RGBColor(0x33, 0x2A, 0x20), "muted": RGBColor(0x7A, 0x6E, 0x5E)},
    "mint": {"bg": RGBColor(0xE8, 0xF7, 0xF0), "panel": RGBColor(0xFF, 0xFF, 0xFF), "accent": RGBColor(0x0E, 0xA5, 0x7A), "accent2": RGBColor(0x0A, 0x7A, 0xB0), "text": RGBColor(0x12, 0x38, 0x2C), "muted": RGBColor(0x4E, 0x70, 0x62)},
    "lava": {"bg": RGBColor(0x1A, 0x0A, 0x0A), "panel": RGBColor(0x2A, 0x12, 0x12), "accent": RGBColor(0xFF, 0x4D, 0x2E), "accent2": RGBColor(0xFF, 0xB0, 0x2E), "text": RGBColor(0xFF, 0xEC, 0xE6), "muted": RGBColor(0xD0, 0xA8, 0x9C)},
    "coffee": {"bg": RGBColor(0x2A, 0x1E, 0x16), "panel": RGBColor(0x3A, 0x2C, 0x22), "accent": RGBColor(0xD8, 0x9C, 0x5C), "accent2": RGBColor(0x8A, 0x5C, 0x3C), "text": RGBColor(0xF4, 0xE8, 0xDC), "muted": RGBColor(0xC4, 0xAE, 0x98)},
    "mono": {"bg": RGBColor(0x10, 0x10, 0x10), "panel": RGBColor(0x1C, 0x1C, 0x1C), "accent": RGBColor(0xF2, 0xF2, 0xF2), "accent2": RGBColor(0x8A, 0x8A, 0x8A), "text": RGBColor(0xFA, 0xFA, 0xFA), "muted": RGBColor(0xB0, 0xB0, 0xB0)},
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
    "ocean": ("Segoe UI", "Calibri"), "sunset": ("Georgia", "Calibri"),
    "candy": ("Verdana", "Trebuchet MS"), "neon": ("Consolas", "Segoe UI"),
    "royal": ("Palatino Linotype", "Georgia"), "paper": ("Georgia", "Calibri"),
    "mint": ("Segoe UI", "Calibri"), "lava": ("Impact", "Arial"),
    "coffee": ("Georgia", "Calibri"), "mono": ("Segoe UI", "Calibri"),
}

THEME_RULES = (
    ("ocean", 2, ("море", "океан", "подвод", "волн", "пляж", "sea", "ocean", "underwater", "beach")),
    ("med", 2, ("медиц", "здоров", "врач", "больн", "поликлиник", "лекар", "клиник", "диагност", "пациент", "болезн", "хирург", "health", "medical", "doctor", "hospital", "clinic")),
    ("food", 2, ("еда", "кулинар", "рецепт", "готов", "приготов", "ужин", "обед", "завтрак", "блюд", "паст", "cook", "dinner", "food", "dish", "pasta")),
    ("space", 2, ("косм", "звезд", "планет", "вселен", "галакт", "ракет", "луна", "марс", "orbit", "rocket", "moon", "mars", "space")),
    ("nature", 2, ("природ", "экол", "лес", "растен", "животн", "климат", "forest", "animal", "climate", "nature")),
    ("finance", 2, ("финанс", "деньг", "банк", "инвест", "эконом", "бизнес", "прибыл", "акци", "крипт", "budget", "stock", "profit", "finance")),
    ("sport", 2, ("спорт", "футбол", "фитнес", "олимп", "хокке", "баскетбол", "теннис", "match", "fitness", "sport")),
    ("travel", 2, ("путешеств", "туризм", "отпуск", "экскурс", "город", "стран", "travel", "trip", "tourism")),
    ("history", 2, ("истор", "древн", "войн", "импер", "цар", "средневек", "history", "war", "empire")),
    ("science", 2, ("наук", "физик", "хим", "биолог", "математ", "геолог", "астроном", "physics", "chemistry", "biology", "science")),
    ("auto", 2, ("авто", "машин", "автомобил", "транспорт", "электрокар", "car", "vehicle", "transport")),
    ("real_estate", 2, ("недвижим", "квартир", "аренд", "ипотек", "дом", "строитель", "армир", "бетон", "конструкц", "property", "mortgage", "house", "construction", "concrete")),
    ("psychology", 2, ("психолог", "мозг", "сознан", "эмоц", "терап", "стресс", "mind", "brain", "emotion", "psychology")),
    ("edu", 2, ("школ", "учеб", "образован", "курс", "студент", "преподав", "лекция", "экзамен", "теплиц", "урожай", "school", "student", "education")),
    ("gaming", 2, ("игр", "геймер", "видеоигр", "консол", "квест", "game", "gaming", "quest")),
    ("fashion", 2, ("мода", "стиль", "одежд", "бренд", "fashion", "style", "wear")),
    ("music", 2, ("музык", "песн", "концерт", "альбом", "music", "song", "concert")),
    ("art", 2, ("искусство", "искусства", "искусстве", "живопис", "театр", "кино", "скульптур", "галере", "art", "painting", "theatre", "cinema")),
    ("candy", 2, ("детск", "дети", "игруш", "конфет", "сладост", "kids", "candy", "toy")),
    ("royal", 2, ("роскош", "премиум", "люкс", "корол", "элегант", "luxury", "royal", "elegant")),
    ("tech", 1, ("техно", "робот", "программ", "нейросет", "искусственн", "интеллект", "компьютер", "интернет", "цифров", "ии", "ai", "computer", "digital", "code", "robot")),
    ("neon", 1, ("кибер", "неон", "cyber", "neon")),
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
    pool = ("dark", "light", "color", "space", "tech", "nature", "ocean", "sunset", "mono", "coffee")
    return pool[zlib.crc32((topic or "").encode("utf-8")) % len(pool)]


HERO_BG = [0, 1, 9, 10, 15, 20, 25, 29, 33]
SUBTLE_BG = [3, 4, 6, 8, 11, 12, 14, 16, 18, 19, 23, 26, 28, 30, 31, 32, 34]
THEME_BG = {
    "ocean": [1, 13, 25, 29, 24, 7], "space": [1, 13, 25, 29, 16, 21],
    "tech": [19, 18, 6, 26, 31, 4], "neon": [19, 18, 6, 26, 31, 4], "gaming": [19, 18, 6, 26, 31, 4],
    "med": [32, 3, 26, 11, 17, 4], "mint": [32, 3, 26, 11, 17, 4], "psychology": [3, 26, 11, 17, 10, 1],
    "food": [16, 9, 8, 14, 28, 22], "candy": [16, 9, 8, 14, 28, 22], "coffee": [22, 12, 24, 27, 14, 2],
    "finance": [12, 22, 34, 2, 27, 11], "royal": [12, 22, 34, 2, 27, 15],
    "mono": [19, 31, 11, 32, 4, 17], "paper": [19, 31, 11, 32, 4, 17],
    "nature": [5, 27, 24, 7, 20, 3], "real_estate": [5, 27, 24, 7, 20, 3],
    "history": [22, 12, 27, 2, 15, 20], "science": [13, 25, 29, 1, 19, 6],
    "travel": [10, 20, 24, 7, 28, 16], "sport": [18, 30, 12, 2, 23, 4], "auto": [18, 30, 12, 2, 23, 4],
    "music": [9, 16, 28, 14, 21, 10], "art": [9, 16, 28, 14, 21, 10],
    "fashion": [11, 31, 17, 4, 19, 32], "edu": [3, 8, 26, 11, 17, 19], "light": [3, 8, 26, 11, 17, 19],
    "dark": [0, 1, 10, 15, 20, 25], "color": [9, 16, 8, 14, 28, 22],
    "sunset": [0, 10, 20, 25, 2, 23], "lava": [0, 10, 20, 25, 2, 23],
}


def pick_bg(theme, seed, idx, kind):
    base = THEME_BG.get(theme, SUBTLE_BG)
    if kind == "hero":
        pool = [v for v in base if v in HERO_BG] or HERO_BG
    else:
        pool = [v for v in base if v in SUBTLE_BG] or base
    return pool[(seed + idx * 7) % len(pool)]


WHITE = RGBColor(0xFF, 0xFF, 0xFF)


class Session:
    def __init__(self):
        self.topic = ""
        self.source = ""
        self.count = 10
        self.lang = "ru"
        self.style = "auto"
        self.busy = False
        self.bg_shift = 0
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
        InlineKeyboardButton(mark(s.style == "ocean", "🌊 Морская"), callback_data="style:ocean"),
        InlineKeyboardButton(mark(s.style == "sunset", "🌇 Закат"), callback_data="style:sunset"),
    ])
    rows.append([
        InlineKeyboardButton(mark(s.style == "royal", "👑 Royal"), callback_data="style:royal"),
        InlineKeyboardButton(mark(s.style == "neon", "💚 Неон"), callback_data="style:neon"),
        InlineKeyboardButton(mark(s.style == "paper", "📜 Бумага"), callback_data="style:paper"),
        InlineKeyboardButton(mark(s.style == "mono", "⬛ Моно"), callback_data="style:mono"),
    ])
    rows.append([InlineKeyboardButton("🎲 Случайная тема", callback_data="rand")])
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
        "• 7 сервисов фото работают параллельно\n"
        "• Гарантия: минимум 5 фото на презентацию\n\n"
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
        "/start /status /content /cancel\n\nПосле файла: 🎭 фон, 🎲 тема, 🔄 перегенерация.\n\nВерсия " + VER)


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
    elif d == "rand":
        s.style = random.choice(list(PALETTES.keys()))
        await q.answer("🎲 " + PALETTE_NAMES.get(s.style, ""))
        if s.last_content:
            await rebuild_and_send(update, context, s)
        else:
            await refresh(q, s)
    elif d == "bg":
        s.bg_shift += 1
        await q.answer("🎭 Меняю обои…")
        if s.last_content:
            await rebuild_and_send(update, context, s)
        else:
            await refresh(q, s)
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
Return ONLY valid JSON, no markdown fences.

THE USER'S REQUEST (build EXACTLY about this):
"__TOPIC__"

JSON:
{
  "title": "clean title preserving exact meaning, max 6 words",
  "subtitle": "one catchy phrase",
  "img": "2-3 ENGLISH words naming the MAIN concrete object (e.g. 'rebar concrete')",
  "intro": "2-3 engaging sentences",
  "slides": [ EXACTLY __COUNT__ objects:
    {
      "title": "2-4 words SPECIFIC, short",
      "lead": "ONE compelling sentence",
      "img": "2-3 ENGLISH words naming the concrete visual object of THIS slide",
      "bullets": ["exactly 4 strings, 10-18 words each, REAL facts/numbers/examples"],
      "details": ["2-3 strings, 8-16 words each, EXTRA interesting details"],
      "scheme": ["3-4 short strings, 3-7 words each, logical steps or types"],
      "fact": "one surprising fact, max 20 words",
      "speaker_notes": "2-3 sentences for the presenter"
    }
  ],
  "stats": [3 objects: "value" includes unit or % in __LANG__, "label" explains],
  "chart": {"title": "specific subject title, max 7 words", "type": "pie or bar",
            "data": [4-6 objects concrete "label" + numeric "value"],
            "chart_note": "one sentence: what is measured, values are illustrative estimates"},
  "takeaways": ["3 short final key messages, max 10 words each"],
  "conclusion": "2-3 closing sentences"
}

RULES:
1. All text in __LANG__ (img fields English). Units inside stats values also in __LANG__.
2. img fields SHORT (2-3 words), name a real photographable object.
3. Absurd/fictional topics: invent consistent playful details ABOUT EXACTLY the topic.
4. Titles SHORT and specific; bullets concrete.
5. EXACTLY __COUNT__ slides."""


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
        pay = {"model": model, "messages": msgs, "temperature": 0.4, "max_tokens": 6000}
        try:
            async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=150)) as sess:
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
        prompt += "\n\nSOURCE MATERIAL FROM USER. Base ALL slides strictly on it:\n" + s.source
    best = None
    for attempt in range(2):
        try:
            raw, model = await ask_gigachat(prompt)
            js = extract_json(raw)
            if not js:
                continue
            c = json.loads(js)
            sl = c.get("slides", [])
            if not isinstance(sl, list) or not sl:
                continue
            c["_model"] = model
            if len(sl) >= ai_count:
                return c
            best = c
        except Exception as e:
            log.warning("attempt %d: %s", attempt + 1, e)
            if attempt == 1 and best is None:
                raise
    if best and best.get("slides"):
        return best
    raise RuntimeError("мало слайдов от GigaChat")


def _sig_overlap(a, b):
    ta = [x[:5] for x in re.findall(r"[a-zа-яё]{4,}", (a or "").lower())]
    tb = [x[:5] for x in re.findall(r"[a-zа-яё]{4,}", (b or "").lower())]
    return any(x == y or x.startswith(y) or y.startswith(x) for x in ta for y in tb)


async def wiki_fallback(s):
    api = WIKI_API if s.lang == "ru" else EN_WIKI_API
    p = {"action": "query", "format": "json", "generator": "search", "gsrsearch": s.topic,
         "gsrlimit": "1", "gsrnamespace": "0", "prop": "extracts|pageimages",
         "explaintext": "1", "piprop": "thumbnail", "pithumbsize": "900"}
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=15), headers=HTTP_HEADERS) as sess:
        async with sess.get(api, params=p) as r:
            d = await r.json(content_type=None)
    pages = (d.get("query") or {}).get("pages") or {}
    if not pages:
        raise ValueError("no wiki")
    pg = list(pages.values())[0]
    art = pg.get("title", s.topic)
    if not _sig_overlap(art, s.topic):
        raise ValueError("wiki irrelevant: " + art)
    ext = (pg.get("extract") or "").strip()
    thumb = (pg.get("thumbnail") or {}).get("source")
    sents = [x.strip() for x in re.split(r"(?<=[.!?])\s+", ext) if x.strip()]
    good = [x for x in sents if 25 < len(x) < 230]
    if not good:
        good = ["Сведения по запросу «" + s.topic + "»", "Практическое значение", "Ключевые аспекты"]
    slides = []
    secs = re.split(r"\n==+\s*(.+?)\s*==+\n?", ext)
    if len(secs) >= 4:
        st, sb = [], []
        for i in range(1, len(secs), 2):
            t = secs[i].strip().replace("=", "").strip()
            b = secs[i + 1] if i + 1 < len(secs) else ""
            if t and len(b) > 50:
                st.append(t); sb.append(b)
        for i in range(min(s.count, len(st), 12)):
            ss = [x.strip() for x in re.split(r"(?<=[.!?])\s+", sb[i]) if x.strip()]
            bl = [x for x in ss if 25 < len(x) < 210][:4]
            if len(bl) < 2:
                bl += [x for x in good if x not in bl][:2 - len(bl)]
            slides.append({"title": st[i][:40], "lead": bl[0][:140] if bl else st[i],
                           "img": art + " " + st[i], "bullets": bl[:4],
                           "details": bl[4:6] or bl[1:3],
                           "scheme": [b[:50] for b in bl[:4]], "fact": "",
                           "speaker_notes": "Раздел «" + st[i] + "»."})
    if len(slides) < 3:
        slides = []
        chunk = max(3, len(good) // max(s.count, 1))
        titles = ["Определение и суть", "История", "Принципы", "Применение", "Преимущества",
                  "Ограничения", "Тренды", "Примеры", "Методы", "Влияние", "Факты",
                  "Сравнение", "Экономика", "Перспективы", "Итоги"]
        for i in range(min(s.count, max(3, len(good) // chunk))):
            part = good[i * chunk:(i + 1) * chunk]
            bl = [x for x in part if 25 < len(x) < 210][:4]
            if len(bl) < 2:
                bl += [x for x in good if x not in bl][:2 - len(bl)]
            t = titles[i] if i < len(titles) else "Аспект " + str(i + 1)
            slides.append({"title": t, "lead": bl[0][:140] if bl else t, "img": art + " " + t,
                           "bullets": bl[:4], "details": bl[1:3],
                           "scheme": [b[:50] for b in bl[:4]], "fact": "",
                           "speaker_notes": "Тема «" + t + "»."})
    return {"title": s.topic, "subtitle": "По материалам открытых источников", "img": art,
            "intro": "Обзор по запросу «" + s.topic + "».", "slides": slides,
            "stats": [], "chart": None, "takeaways": [],
            "conclusion": "Мы рассмотрели основные стороны запроса «" + s.topic + "»."}, thumb


def prepare_image(raw, w=900, h=600, q=85):
    img = Image.open(io.BytesIO(raw)).convert("RGB")
    ar = w / h
    iw, ih = img.size
    if iw / ih > ar:
        nw = int(ih * ar); l = (iw - nw) // 2
        img = img.crop((l, 0, l + nw, ih))
    else:
        nh = int(iw / ar); t = (ih - nh) // 2
        img = img.crop((0, t, iw, t + nh))
    img = img.resize((w, h), Image.LANCZOS)
    o = io.BytesIO(); img.save(o, format="JPEG", quality=q)
    return o.getvalue()


def _ugly_bg(raw):
    try:
        im = Image.open(io.BytesIO(raw)).convert("RGB").resize((48, 48))
        px = list(im.getdata())
        n = len(px) or 1
        mag = sum(1 for r, g, b in px if r > 140 and b > 140 and g < 110)
        grn = sum(1 for r, g, b in px if g > 140 and r < 110 and b < 110)
        return mag / n > 0.22 or grn / n > 0.30
    except Exception:
        return False


STOP = {"the", "and", "for", "with", "from", "that", "this", "into", "over", "under",
        "image", "photo", "picture", "file", "jpg", "jpeg", "png", "svg", "view",
        "modern", "new", "old", "big", "small", "large", "type", "types", "kind", "kinds"}
BLACK = ("poster", "typography", "logo", "wordmark", "how long", "diagram", "chart", "graph",
         "plot", "schematic", "tree", "battery", "batteries", "icon", "flag", "map",
         "screenshot", "schema", "data structure", "coordinate", "axis")


def _words(t):
    return [w for w in re.findall(r"[a-zа-яё]{4,}", (t or "").lower()) if w not in STOP]


def _match(qw, tw):
    exact = sum(1 for a in qw if a in tw)
    stem = sum(1 for a in qw if any(len(a) >= 5 and len(b) >= 5 and (a.startswith(b) or b.startswith(a)) for b in tw))
    return exact, stem


def _size_ok(inf):
    w, h = inf.get("width", 0), inf.get("height", 0)
    if w < 400 or h < 300:
        return False
    rat = w / max(h, 1)
    return 0.5 <= rat <= 2.4


async def _dl(sess, url, q=85):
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
        if _ugly_bg(raw):
            return None
        return prepare_image(raw, q=q)
    except Exception:
        return None


async def src_commons(sess, qq, bonus=0):
    res = []
    qw = _words(qq)
    if not qw:
        return res
    try:
        p = {"action": "query", "format": "json", "generator": "search", "gsrnamespace": "6",
             "gsrsearch": "filetype:bitmap " + qq, "gsrlimit": "8", "prop": "imageinfo",
             "iiprop": "url|mime|size", "iiurlwidth": "900"}
        async with sess.get(COMMONS_API, params=p) as r:
            d = await r.json(content_type=None)
        for pg in ((d.get("query") or {}).get("pages") or {}).values():
            ttl = pg.get("title", "")
            if any(b in ttl.lower() for b in BLACK):
                continue
            inf = (pg.get("imageinfo") or [{}])[0]
            if inf.get("mime") not in ("image/jpeg", "image/png") or not _size_ok(inf):
                continue
            ex, st = _match(qw, _words(ttl))
            if ex >= 1 or st >= 2:
                u = inf.get("thumburl") or inf.get("url")
                if u:
                    res.append((ex * 10 + st * 5 + bonus, u))
    except Exception:
        pass
    return res


async def src_openverse(sess, qq):
    res = []
    qw = _words(qq)
    if not qw:
        return res
    try:
        async with sess.get(OPENVERSE_API, params={"q": qq, "page_size": "12"}) as r:
            if r.status == 200:
                for rx in (await r.json(content_type=None)).get("results") or []:
                    ttl = rx.get("title", "")
                    if any(b in ttl.lower() for b in BLACK):
                        continue
                    ex, st = _match(qw, _words(ttl))
                    if ex >= 1 or st >= 2:
                        u = rx.get("url") or ""
                        if u.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
                            res.append((ex * 10 + st * 5, u))
    except Exception:
        pass
    return res


async def src_flickr(sess, tags):
    res = []
    qw = _words(tags)
    if not qw:
        return res
    try:
        async with sess.get(FLICKR_FEED, params={"tags": ",".join(qw[:3]),
                                                 "format": "json", "nojsoncallback": "1"}) as r:
            if r.status == 200:
                d = await r.json(content_type=None)
                for it in d.get("items", [])[:10]:
                    ttl = it.get("title", "")
                    if any(b in ttl.lower() for b in BLACK):
                        continue
                    ex, st = _match(qw, _words(ttl))
                    if ex >= 1 or st >= 1:
                        m = (it.get("media") or {}).get("m", "")
                        if m:
                            res.append((ex * 10 + st * 5, m.replace("_m.jpg", "_b.jpg")))
    except Exception:
        pass
    return res


async def src_wiki_rest(sess, base, word):
    res = []
    if not word:
        return res
    qw = _words(word)
    try:
        u = base.replace("/w/api.php", "") + "/api/rest_v1/page/summary/" + urllib.parse.quote(word.capitalize())
        async with sess.get(u) as r:
            if r.status == 200:
                d = await r.json(content_type=None)
                th = (d.get("thumbnail") or {}).get("source")
                ex, st = _match(qw, _words(d.get("title", "")))
                if th and (ex >= 1 or st >= 1):
                    res.append((ex * 10 + st * 5 + 6, th))
    except Exception:
        pass
    return res


async def src_wiki_pi(sess, base, word):
    res = []
    if not word:
        return res
    qw = _words(word)
    try:
        p = {"action": "query", "format": "json", "generator": "search", "gsrsearch": word,
             "gsrlimit": "5", "gsrnamespace": "0", "prop": "pageimages",
             "piprop": "thumbnail", "pithumbsize": "900"}
        async with sess.get(base, params=p) as r:
            d = await r.json(content_type=None)
        for pg in ((d.get("query") or {}).get("pages") or {}).values():
            ex, st = _match(qw, _words(pg.get("title", "")))
            if ex >= 1 or st >= 1:
                u = (pg.get("thumbnail") or {}).get("source", "")
                if u:
                    res.append((ex * 10 + st * 5 + 2, u))
    except Exception:
        pass
    return res


async def fetch_slide(sess, item, topic):
    en = re.findall(r"[a-z]{3,}", str(item.get("img") or "").lower())
    ru = re.findall(r"[а-яё]{4,}", str(item.get("title") or "").lower())
    qs = []
    if en:
        qs.append(" ".join(en[:2])); qs.append(en[0])
    if ru:
        qs.append(" ".join(ru[:2])); qs.append(ru[0])
    jobs = []
    for qq in qs[:2]:
        jobs.append(src_commons(sess, qq, 3))
    if qs:
        jobs.append(src_openverse(sess, qs[0]))
    if en:
        jobs.append(src_flickr(sess, " ".join(en[:3])))
        jobs.append(src_wiki_rest(sess, EN_WIKI_API, en[0]))
        jobs.append(src_wiki_pi(sess, EN_WIKI_API, en[0]))
    if ru:
        jobs.append(src_wiki_rest(sess, WIKI_API, ru[0]))
        jobs.append(src_wiki_pi(sess, WIKI_API, ru[0]))
    if not jobs:
        return None
    outs = await asyncio.gather(*[asyncio.wait_for(j, 4) for j in jobs], return_exceptions=True)
    cands = []
    for o in outs:
        if isinstance(o, list):
            cands.extend(o)
    if not cands:
        return None
    cands.sort(key=lambda x: -x[0])
    seen = set()
    urls = []
    for sc, u in cands:
        if u not in seen:
            seen.add(u); urls.append(u)
        if len(urls) >= 3:
            break
    ims = await asyncio.gather(*[asyncio.wait_for(_dl(sess, u), 5) for u in urls], return_exceptions=True)
    for im in ims:
        if isinstance(im, bytes):
            return im
    return None


async def fetch_imgs(slides, topic, limit=10, q=85):
    out = [None] * len(slides)
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=6, connect=3), headers=HTTP_HEADERS) as sess:
        tasks = []
        idxs = []
        for i, x in enumerate(slides):
            if i >= limit:
                continue
            tasks.append(fetch_slide(sess, x, topic)); idxs.append(i)
        if not tasks:
            return out
        try:
            res = await asyncio.wait_for(asyncio.gather(*tasks, return_exceptions=True), timeout=30)
        except asyncio.TimeoutError:
            res = [None] * len(tasks)
        for i, r in zip(idxs, res):
            out[i] = r if isinstance(r, bytes) else None
    return out


async def fetch_pool(sess, content, topic, want=8):
    en = _words(str(content.get("img") or ""))
    ru = _words(topic)
    qs = []
    if en:
        qs.append(" ".join(en[:2])); qs.append(en[0])
    if ru:
        qs.append(" ".join(ru[:2])); qs.append(ru[0])
    jobs = []
    for qq in qs[:2]:
        jobs.append(src_commons(sess, qq, 0))
        jobs.append(src_openverse(sess, qq))
    if not jobs:
        return []
    outs = await asyncio.gather(*[asyncio.wait_for(j, 4) for j in jobs], return_exceptions=True)
    cands = []
    for o in outs:
        if isinstance(o, list):
            cands.extend(o)
    cands.sort(key=lambda x: -x[0])
    seen = set()
    urls = []
    for sc, u in cands:
        if u not in seen:
            seen.add(u); urls.append(u)
        if len(urls) >= want:
            break
    if not urls:
        return []
    ims = await asyncio.gather(*[asyncio.wait_for(_dl(sess, u), 5) for u in urls], return_exceptions=True)
    pool, seenb = [], set()
    for im in ims:
        if isinstance(im, bytes):
            k = im[:200]
            if k not in seenb:
                seenb.add(k); pool.append(im)
    return pool


# ==================== ГРАФИКА ====================

def set_bg(sl, c):
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = c


def mix(c1, c2, t):
    return RGBColor(int(c1[0] + (c2[0] - c1[0]) * t), int(c1[1] + (c2[1] - c1[1]) * t),
                    int(c1[2] + (c2[2] - c1[2]) * t))


def _alpha(sp, pct):
    sf = sp.fill._xPr.find(qn("a:solidFill"))
    if sf is not None:
        c = sf.find(qn("a:srgbClr"))
        if c is not None:
            c.append(c.makeelement(qn("a:alpha"), {"val": str(int(pct * 1000))}))


def deco(sl, sh, x, y, w, h, c, a=None, rot=0):
    sp = sl.shapes.add_shape(sh, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = c
    sp.line.fill.background(); sp.shadow.inherit = False
    if rot:
        sp.rotation = rot
    if a is not None:
        _alpha(sp, a)
    return sp


BG_COUNT = 35


def draw_bg(sl, pal, v):
    a, a2 = pal["accent"], pal["accent2"]
    O, R, RR = MSO_SHAPE.OVAL, MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE
    D, H, CH = MSO_SHAPE.DIAMOND, MSO_SHAPE.HEXAGON, MSO_SHAPE.CHEVRON
    RT, PA, ST, DN = MSO_SHAPE.RIGHT_TRIANGLE, MSO_SHAPE.PARALLELOGRAM, MSO_SHAPE.STAR_5_POINT, MSO_SHAPE.DONUT
    v %= BG_COUNT
    if v == 0:
        deco(sl, O, 10.6, -2.2, 5, 5, a, 28); deco(sl, O, -1.8, 4.6, 5, 5, a2, 28)
    elif v == 1:
        deco(sl, DN, 10.2, -1.6, 4.4, 4.4, a, 34); deco(sl, DN, -1.4, 4.2, 4, 4, a2, 34)
    elif v == 2:
        deco(sl, R, 9.5, -1.5, 6, 1.6, a, 28, 45); deco(sl, O, -1.2, 5.6, 3, 3, a2, 28)
    elif v == 3:
        for r in range(4):
            for c in range(6):
                deco(sl, O, 10.1 + c * 0.5, 0.35 + r * 0.5, 0.12, 0.12, a, 55)
        deco(sl, RT, -0.5, 5.9, 2.6, 2.0, a2, 28, 180)
    elif v == 4:
        deco(sl, RR, 12.5, 1.2, 0.35, 2.2, a, 45); deco(sl, RR, 12.0, 2.0, 0.35, 3.0, a2, 35)
        deco(sl, RR, 11.5, 2.8, 0.35, 2.2, a, 25); deco(sl, R, 0, 0, 0.12, 7.5, a2, 40)
    elif v == 5:
        deco(sl, RT, -0.6, -0.6, 3, 3, a, 26); deco(sl, RT, 11.0, 5.2, 3, 3, a2, 26, 180)
    elif v == 6:
        deco(sl, H, 11.3, 0.5, 1.5, 1.5, a, 40); deco(sl, H, 10.4, 1.7, 1.1, 1.1, a2, 30)
        deco(sl, H, 11.6, 2.3, 0.8, 0.8, a, 22)
    elif v == 7:
        deco(sl, RR, 0.6, 6.6, 7, 0.16, a, 35); deco(sl, RR, 1.4, 6.9, 6, 0.16, a2, 30)
        deco(sl, RR, 2.2, 7.2, 5, 0.16, a, 22); deco(sl, O, 11.4, -1.4, 3, 3, a2, 26)
    elif v == 8:
        for r in range(3):
            for c in range(5):
                x, y = 10.2 + c * 0.62, 0.4 + r * 0.62
                deco(sl, R, x, y + 0.09, 0.28, 0.10, a, 50)
                deco(sl, R, x + 0.09, y, 0.10, 0.28, a, 50)
        deco(sl, D, -0.8, 5.8, 2.4, 2.4, a2, 26)
    elif v == 9:
        deco(sl, D, 11.6, -0.9, 2.6, 2.6, a, 28); deco(sl, D, -1.0, 5.4, 2.8, 2.8, a2, 28)
        deco(sl, D, 12.3, 5.9, 1.6, 1.6, a, 22)
    elif v == 10:
        deco(sl, O, 11.0, 1.6, 4.4, 4.4, a, 24); deco(sl, O, -1.0, -1.2, 2.6, 2.6, a2, 28)
    elif v == 11:
        for (x, y, dx, dy) in ((0.35, 0.35, 1, 1), (11.6, 0.35, -1, 1), (0.35, 6.6, 1, -1), (11.6, 6.6, -1, -1)):
            deco(sl, R, x, y, 1.4, 0.14, a, 45)
            deco(sl, R, x if dx > 0 else x + 1.26, y, 0.14, 1.0, a, 45)
    elif v == 12:
        for i in range(5):
            deco(sl, R, 9.0 + i * 0.55, 5.4 + i * 0.28, 4.5, 0.14, a, 40 - i * 6, -35)
    elif v == 13:
        deco(sl, DN, 8.6, 1.2, 5.2, 5.2, a, 20)
        deco(sl, O, 13.0, 3.5, 0.5, 0.5, a2, 60); deco(sl, O, 8.4, 3.6, 0.4, 0.4, a, 60)
        deco(sl, O, 11.0, 1.0, 0.35, 0.35, a2, 50)
    elif v == 14:
        deco(sl, RR, 10.6, 5.5, 1.3, 1.3, a, 35); deco(sl, RR, 12.0, 5.9, 0.9, 0.9, a2, 45)
        deco(sl, RR, 10.9, 6.9, 0.8, 0.8, a2, 25); deco(sl, RR, 12.1, 4.9, 0.7, 0.7, a, 25)
    elif v == 15:
        deco(sl, DN, -1.6, -1.6, 4.6, 4.6, a, 28); deco(sl, DN, -0.9, -0.9, 3.2, 3.2, a2, 22)
        deco(sl, DN, -0.3, -0.3, 2.0, 2.0, a, 16)
    elif v == 16:
        pts = [(0.5, 0.5, 0.22), (2.2, 0.3, 0.16), (12.6, 0.6, 0.24), (12.9, 2.2, 0.16),
               (0.4, 3.0, 0.18), (0.7, 6.9, 0.22), (3.0, 7.1, 0.16), (6.5, 7.15, 0.2),
               (9.5, 7.0, 0.16), (12.7, 6.8, 0.24), (12.9, 4.6, 0.16), (0.4, 5.2, 0.16)]
        for i, (x, y, s) in enumerate(pts):
            deco(sl, D if i % 2 else O, x, y, s, s, a if i % 3 else a2, 50)
    elif v == 17:
        deco(sl, R, 0, 0, 13.333, 0.5, a, 20); deco(sl, R, 0, 7.0, 13.333, 0.5, a2, 20)
        deco(sl, O, 11.8, 5.9, 2.2, 2.2, a, 26)
    elif v == 18:
        deco(sl, CH, 11.9, 1.0, 1.2, 1.0, a, 40); deco(sl, CH, 11.9, 2.3, 1.2, 1.0, a2, 32)
        deco(sl, CH, 11.9, 3.6, 1.2, 1.0, a, 24)
    elif v == 19:
        for i in range(5):
            deco(sl, R, 9.4 + i * 0.8, 0.6, 0.03, 6.3, a, 16)
        for j in range(6):
            deco(sl, R, 9.4, 0.6 + j * 1.05, 3.6, 0.03, a, 16)
    elif v == 20:
        deco(sl, O, -2.2, -2.2, 4.4, 4.4, a, 24); deco(sl, O, 11.1, -2.2, 4.4, 4.4, a2, 24)
        deco(sl, O, -2.2, 5.3, 4.4, 4.4, a2, 24); deco(sl, O, 11.1, 5.3, 4.4, 4.4, a, 24)
    elif v == 21:
        for (x, y, s) in ((1.0, 0.6, 0.3), (3.2, 0.4, 0.22), (12.4, 0.8, 0.3),
                          (12.7, 3.0, 0.22), (0.5, 4.0, 0.24), (6.0, 7.0, 0.26)):
            deco(sl, ST, x, y, s, s, a, 45)
        deco(sl, DN, -1.2, 4.6, 3.6, 3.6, a2, 26)
    elif v == 22:
        deco(sl, PA, -0.6, 5.6, 3.4, 0.9, a, 30); deco(sl, PA, -0.2, 6.5, 3.4, 0.9, a2, 24)
        deco(sl, PA, 0.2, 4.7, 3.4, 0.9, a, 18)
    elif v == 23:
        for i in range(6):
            deco(sl, R, 10.8, -1.0 + i * 0.5, 5, 0.12, a, 30 - i * 4, 25)
    elif v == 24:
        for i in range(4):
            deco(sl, RR, 0.5 + i * 0.4, 6.3 + i * 0.28, 8 - i * 1.2, 0.14, a if i % 2 else a2, 30)
    elif v == 25:
        deco(sl, DN, 9.8, 2.2, 4.6, 4.6, a, 22); deco(sl, DN, 10.6, 3.0, 3.0, 3.0, a2, 26)
        deco(sl, O, 12.0, 4.4, 0.5, 0.5, a, 50)
    elif v == 26:
        for r in range(6):
            for c in range(4):
                deco(sl, O, 9.6 + c * 0.9, 0.6 + r * 1.1, 0.1, 0.1, a, 40)
    elif v == 27:
        deco(sl, RT, 10.4, 4.6, 3.4, 3.4, a, 26, 180); deco(sl, RT, 11.2, 5.4, 2.6, 2.6, a2, 30, 180)
        deco(sl, RT, 12.0, 6.2, 1.8, 1.8, a, 34, 180)
    elif v == 28:
        deco(sl, RR, 10.9, 0.7, 2.2, 1.4, a, 22, -8); deco(sl, RR, 11.4, 2.4, 1.8, 1.2, a2, 26, 6)
        deco(sl, RR, 10.6, 4.0, 2.4, 1.5, a, 18, -4)
    elif v == 29:
        deco(sl, DN, 8.9, 1.6, 5.0, 5.0, a, 18); deco(sl, O, 13.2, 3.9, 0.45, 0.45, a2, 55)
        deco(sl, O, 8.7, 3.9, 0.35, 0.35, a, 55); deco(sl, O, 11.2, 1.4, 0.3, 0.3, a2, 45)
    elif v == 30:
        for i in range(6):
            deco(sl, CH, 0.6 + i * 2.1, 6.7, 1.6, 0.5, a if i % 2 else a2, 26)
    elif v == 31:
        deco(sl, R, 12.3, 0, 1.033, 7.5, a, 14); deco(sl, R, 12.0, 0, 0.12, 7.5, a2, 30)
    elif v == 32:
        for (x, y) in ((1.0, 0.6), (3.4, 0.4), (12.3, 0.8), (12.7, 3.2), (0.5, 4.2), (2.0, 6.9), (7.0, 7.0), (12.5, 6.6)):
            deco(sl, R, x, y + 0.11, 0.34, 0.12, a, 45)
            deco(sl, R, x + 0.11, y, 0.12, 0.34, a, 45)
    elif v == 33:
        deco(sl, DN, -2.4, -2.4, 5, 5, a, 20); deco(sl, DN, 10.7, 4.9, 5, 5, a2, 20)
    else:
        deco(sl, PA, 9.6, -0.6, 4.4, 1.2, a, 26); deco(sl, PA, -0.8, 6.4, 4.4, 1.2, a2, 26)


def est_lines(t, w, sz, f=0.55):
    cpl = max(8, int(w * 72 / (sz * f)))
    return max(1, math.ceil(len(str(t)) / cpl))


def one_line_size(t, w, base, mn=18):
    return max(mn, min(base, int(w * 72 / (max(len(str(t)), 1) * 0.62))))


def fit_bullets(bl, w, zh):
    for sz in (18, 17, 16, 15, 14, 13, 12):
        tot = sum(est_lines(b, w, sz) * sz * 1.30 / 72 for b in bl)
        tot += max(0, len(bl) - 1) * 8 / 72
        if tot <= zh:
            return sz
    return 12


def add_rect(sl, x, y, w, h, c, sh=MSO_SHAPE.RECTANGLE):
    sp = sl.shapes.add_shape(sh, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = c
    sp.line.fill.background(); sp.shadow.inherit = False
    return sp


def add_rr(sl, x, y, w, h, fill, border=None, bw=Pt(1), a=None):
    sp = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.fill.solid(); sp.fill.fore_color.rgb = fill
    if border:
        sp.line.color.rgb = border; sp.line.width = bw
    else:
        sp.line.fill.background()
    sp.shadow.inherit = False
    if a is not None:
        _alpha(sp, a)
    return sp


def add_tb(sl, x, y, w, h, t, sz, c, bold=False, ital=False, al=PP_ALIGN.LEFT, font="Calibri", ls=1.15):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.text = t; p.alignment = al; p.line_spacing = ls
    r = p.runs[0] if p.runs else p.add_run()
    r.font.size = Pt(sz); r.font.bold = bold; r.font.italic = ital
    r.font.color.rgb = c; r.font.name = font
    return tb


def trunc(t, n):
    t = str(t)
    if len(t) <= n:
        return t
    cut = t[:n]
    sp = cut.rfind(" ")
    if sp > n * 0.6:
        cut = cut[:sp]
    return cut.rstrip(",.;:!?") + "..."


def fit_fs(t, w, hpt, base, mn=10):
    cpl = max(1, int(w * 72 / (base * 0.60)))
    lines = max(1, len(str(t)) // cpl + 1)
    est = lines * base * 1.3
    return base if est <= hpt else max(mn, int(base * hpt / est))


def fmt_val(v):
    return str(int(v)) if abs(v - int(v)) < 0.01 else "{:.1f}".format(v)


def clean_bullets(raw, lim=4):
    out = []
    for b in raw or []:
        t = str(b).strip().strip('"\'«»`·—– ')
        if len(t) >= 5:
            out.append(t[:250])
        if len(out) >= lim:
            break
    return out


def chart_rows(ch):
    rows = []
    for d in (ch or {}).get("data") or []:
        if not isinstance(d, dict):
            continue
        lab = str(d.get("label", "")).strip()[:40]
        try:
            v = float(d.get("value", 0))
        except (TypeError, ValueError):
            continue
        if lab and v > 0:
            rows.append((lab, v))
        if len(rows) >= 6:
            break
    return rows if len(rows) >= 2 else []


GENERIC_CHART_TITLES = ("данные", "структура", "диаграмма", "chart", "data", "structure", "график")


def chart_ok(ch):
    if not isinstance(ch, dict):
        return False
    rows = chart_rows(ch)
    if len(rows) < 2:
        return False
    title = str(ch.get("title") or "").strip().lower()
    if len(title) < 8 or title.startswith(GENERIC_CHART_TITLES):
        return False
    labs = [r[0].lower() for r in rows]
    if any(l.startswith(("data", "категор", "variant", "item")) for l in labs):
        return False
    return True


def plan_layout(content, s):
    n = max(3, s.count)
    raw = content.get("slides", []) or []
    good = [x for x in raw if x.get("title") and len(x.get("bullets") or []) >= 2]
    raw = good or raw
    stats = content.get("stats") or []
    use_chart = chart_ok(content.get("chart")) and n >= 6
    use_stats = isinstance(stats, list) and bool(stats) and n >= 8
    extras = (1 if use_chart else 0) + (1 if use_stats else 0)
    keep = max(1, n - 2 - extras)
    slides = raw[:keep]
    while len(slides) < keep and extras > 0:
        extras -= 1
        if use_stats:
            use_stats = False
        else:
            use_chart = False
        keep = max(1, n - 2 - extras)
        slides = raw[:keep]
    return slides, use_stats, use_chart, 2 + len(slides) + extras


def footer(sl, pal, num, total, ds):
    add_rect(sl, 0, 7.42, 13.333 * (num / max(total, 1)), 0.08, pal["accent"])
    add_rr(sl, 0.45, 7.02, 2.1, 0.34, pal["panel"], a=80)
    add_tb(sl, 0.55, 7.06, 1.9, 0.26, "📅 " + ds, 10, pal["muted"], font=pal["bfont"])
    add_rr(sl, 11.75, 7.02, 1.45, 0.34, pal["panel"], a=80)
    add_tb(sl, 11.8, 7.06, 1.35, 0.26, str(num) + " / " + str(total), 10, pal["muted"],
           al=PP_ALIGN.RIGHT, font=pal["bfont"])


def add_detail_card(sl, pal, x, y, w, h, item):
    add_rr(sl, x, y, w, h, pal["panel"], pal["accent"], Pt(1.5))
    add_tb(sl, x + 0.15, y + 0.12, w - 0.3, 0.3, "📌 Подробности", 13, pal["accent"], True, font=pal["bfont"])
    det = [str(d).strip() for d in (item.get("details") or []) if len(str(d).strip()) >= 8][:3]
    if not det:
        cand = [str(item.get("fact") or ""), str(item.get("lead") or "")]
        det = [c for c in cand if len(c) >= 8][:2]
    if not det:
        det = clean_bullets(item.get("bullets"), 2)
    yy = y + 0.5
    avail = h - 0.6
    per = avail / max(len(det), 1)
    for d in det:
        sz = 11.5
        maxlines = max(1, int(per * 72 / (sz * 1.25)))
        if est_lines(d, w - 0.35, sz) > maxlines:
            d = trunc(d, int((w - 0.35) * 72 / (sz * 0.55)) * maxlines)
        add_tb(sl, x + 0.15, yy, w - 0.3, per - 0.05, "• " + d, sz, pal["text"], font=pal["bfont"], ls=1.2)
        yy += per


def add_title(prs, content, pal, s, img, ds, variant, total):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(sl, pal["bg"]); draw_bg(sl, pal, variant)
    title = str(content.get("title") or s.topic)
    sub = str(content.get("subtitle") or "")
    intro = str(content.get("intro") or "")
    if img:
        ts = one_line_size(title, 6.6, 52, 24)
        add_tb(sl, 0.8, 1.15, 7.0, 2.8, title, ts, pal["text"], True, font=pal["hfont"], ls=1.1)
        add_rect(sl, 0.85, 4.05, 3.2, 0.08, pal["accent"])
        if sub:
            add_tb(sl, 0.85, 4.3, 7.0, 0.7, sub, fit_fs(sub, 7.0, 50, 21, 14), pal["muted"], font=pal["bfont"])
        if intro:
            it = trunc(intro, 190)
            ih = est_lines(it, 6.6, 16) * 16 * 1.3 / 72 + 0.2
            add_rr(sl, 0.8, 5.1, 6.9, ih, pal["panel"], a=78)
            add_tb(sl, 0.95, 5.2, 6.6, ih - 0.15, it, 16, pal["accent"], ital=True, font=pal["bfont"])
        add_rect(sl, 8.14, 0.94, 4.72, 5.32, pal["accent"])
        sl.shapes.add_picture(io.BytesIO(img), Inches(8.2), Inches(1.0), width=Inches(4.6), height=Inches(5.2))
    else:
        ts = one_line_size(title, 11.0, 54, 26)
        add_tb(sl, 0.9, 1.7, 11.5, 2.8, title, ts, pal["text"], True, al=PP_ALIGN.CENTER, font=pal["hfont"], ls=1.1)
        add_rect(sl, 5.0, 4.6, 3.3, 0.08, pal["accent"])
        if sub:
            add_tb(sl, 0.9, 4.85, 11.5, 0.8, sub, fit_fs(sub, 11.5, 50, 23, 16), pal["muted"],
                   al=PP_ALIGN.CENTER, font=pal["bfont"])
        if intro:
            it = trunc(intro, 230)
            ih = est_lines(it, 9.9, 18) * 18 * 1.3 / 72 + 0.2
            add_rr(sl, 1.5, 5.65, 10.3, ih, pal["panel"], a=78)
            add_tb(sl, 1.7, 5.75, 9.9, ih - 0.15, it, 18, pal["accent"], ital=True,
                   al=PP_ALIGN.CENTER, font=pal["bfont"])
    footer(sl, pal, 1, total, ds)


def add_content(prs, item, pal, num, total, img, ds, variant):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(sl, pal["bg"]); draw_bg(sl, pal, variant)
    title = str(item.get("title") or ("Слайд " + str(num)))
    lead = trunc(str(item.get("lead") or ""), 150)
    fact = trunc(str(item.get("fact") or ""), 150)
    bullets = clean_bullets(item.get("bullets"), 4)
    scheme = [trunc(str(x).strip(), 38) for x in (item.get("scheme") or [])
              if len(str(x).strip()) >= 5 and not str(x).strip().startswith("Шаг")][:4]
    hb = sl.shapes.add_textbox(Inches(0.5), Inches(0.22), Inches(12.5), Inches(0.9))
    htf = hb.text_frame; htf.word_wrap = True
    hp = htf.paragraphs[0]
    hs = one_line_size(title, 11.0, 34, 18)
    r1 = hp.add_run(); r1.text = "{:02d}  ".format(num - 1)
    r1.font.size = Pt(hs); r1.font.bold = True; r1.font.color.rgb = pal["accent"]; r1.font.name = pal["hfont"]
    r2 = hp.add_run(); r2.text = trunc(title, 46)
    r2.font.size = Pt(hs); r2.font.bold = True; r2.font.color.rgb = pal["text"]; r2.font.name = pal["hfont"]
    add_rect(sl, 0.55, 1.14, 2.8, 0.06, pal["accent"])
    lead_h = est_lines(lead, 12.2, 16) * 16 * 1.3 / 72 if lead else 0
    if lead:
        add_tb(sl, 0.55, 1.30, 12.2, lead_h + 0.05, lead, 16, pal["muted"], ital=True, font=pal["bfont"])
    body_y = 1.30 + lead_h + (0.14 if lead else 0.0)
    has_scheme = len(scheme) >= 2
    scheme_y = 5.9 if has_scheme else None
    fact_h = (est_lines(fact, 11.9, 13) * 13 * 1.3 / 72 + 0.18) if fact else 0
    if has_scheme:
        fact_y = (scheme_y - 0.14 - fact_h) if fact else None
        zone_end = (fact_y - 0.14) if fact else (scheme_y - 0.16)
    else:
        fact_y = 5.9 if fact else None
        zone_end = 5.74 if fact else 6.9
    zone_h = max(1.2, zone_end - body_y)
    bw = 7.9
    cap = int(bw * 72 / (12 * 0.55)) * 2
    bullets = [trunc(b, cap) for b in bullets]
    bsz = fit_bullets(bullets, bw, zone_h)
    if bullets:
        tb = sl.shapes.add_textbox(Inches(0.55), Inches(body_y), Inches(bw), Inches(zone_h))
        tf = tb.text_frame; tf.word_wrap = True
        for i, b in enumerate(bullets):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.space_after = Pt(8); p.line_spacing = 1.25
            ra = p.add_run(); ra.text = "▸ "
            ra.font.size = Pt(bsz); ra.font.bold = True; ra.font.color.rgb = pal["accent"]; ra.font.name = pal["bfont"]
            rb = p.add_run(); rb.text = b
            rb.font.size = Pt(bsz); rb.font.color.rgb = pal["text"]; rb.font.name = pal["bfont"]
    ih = min(2.9, zone_h - 0.05)
    if img:
        add_rect(sl, 8.73, body_y - 0.05, 4.1, ih + 0.1, pal["panel"])
        add_rect(sl, 8.75, body_y - 0.03, 4.06, ih + 0.06, pal["accent"])
        sl.shapes.add_picture(io.BytesIO(img), Inches(8.78), Inches(body_y), width=Inches(4.0), height=Inches(ih))
    else:
        add_detail_card(sl, pal, 8.78, body_y, 4.0, min(3.6, zone_h - 0.05), item)
    if fact and fact_y is not None:
        add_rr(sl, 0.5, fact_y, 12.3, fact_h, pal["panel"], pal["accent2"], Pt(1.2))
        add_rect(sl, 0.5, fact_y, 0.09, fact_h, pal["accent"])
        add_tb(sl, 0.75, fact_y + 0.08, 11.9, fact_h - 0.12, "💡 " + fact, 13, pal["text"], ital=True, font=pal["bfont"])
    if has_scheme:
        n = len(scheme)
        bw2, gap, aw = 2.6, 0.5, 0.35
        tw = n * bw2 + (n - 1) * (gap + aw)
        sx = (13.333 - tw) / 2
        for i, step in enumerate(scheme):
            bx = sx + i * (bw2 + gap + aw)
            box = add_rr(sl, bx, scheme_y, bw2, 1.05, pal["panel"], pal["accent"], Pt(1.5))
            btf = box.text_frame; btf.word_wrap = True; btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            btf.margin_left = Inches(0.1); btf.margin_right = Inches(0.1)
            pn = btf.paragraphs[0]; rn = pn.add_run(); rn.text = str(i + 1) + ". "
            rn.font.size = Pt(13); rn.font.bold = True; rn.font.color.rgb = pal["accent"]; rn.font.name = pal["bfont"]
            p2 = btf.add_paragraph(); rt = p2.add_run(); rt.text = step
            rt.font.size = Pt(12.5); rt.font.bold = True; rt.font.color.rgb = pal["text"]; rt.font.name = pal["bfont"]
            p2.alignment = PP_ALIGN.CENTER
            if i < n - 1:
                add_rect(sl, bx + bw2 + 0.05, scheme_y + 0.4, aw, 0.25, pal["accent"], MSO_SHAPE.RIGHT_ARROW)
    footer(sl, pal, num, total, ds)
    sl.notes_slide.notes_text_frame.text = str(item.get("speaker_notes") or title)


def add_stats(prs, stats, pal, num, total, ds, variant):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(sl, pal["bg"]); draw_bg(sl, pal, variant)
    add_tb(sl, 0.6, 0.3, 12.1, 0.8, "Ключевые цифры", 36, pal["text"], True, font=pal["hfont"])
    add_rect(sl, 0.62, 1.15, 2.4, 0.06, pal["accent"])
    add_tb(sl, 0.62, 1.28, 12.0, 0.4, "Значения с единицами измерения — как их дал автор контента",
           14, pal["muted"], ital=True, font=pal["bfont"])
    n = min(len(stats), 3)
    cw, gap = 3.6, 0.5
    sx = (13.333 - (n * cw + (n - 1) * gap)) / 2
    for i, st in enumerate(stats[:3]):
        cx, cy, ch = sx + i * (cw + gap), 1.8, 3.5
        add_rr(sl, cx, cy, cw, ch, pal["panel"], pal["accent"], Pt(2))
        add_rect(sl, cx + 0.25, cy + 0.25, 0.6, 0.07, pal["accent"])
        val = str(st.get("value", "?")) if isinstance(st, dict) else str(st)
        lab = str(st.get("label", "")) if isinstance(st, dict) else ""
        add_tb(sl, cx + 0.2, cy + 0.6, cw - 0.4, 1.5, val, fit_fs(val, 3.2, 80, 46, 24),
               pal["accent"], True, al=PP_ALIGN.CENTER, font=pal["hfont"])
        add_tb(sl, cx + 0.2, cy + 2.2, cw - 0.4, 1.0, lab, fit_fs(lab, 3.2, 60, 16, 11),
               pal["muted"], al=PP_ALIGN.CENTER, font=pal["bfont"])
    footer(sl, pal, num, total, ds)


def draw_donut(sl, cx, cy, ro, ri, rows, pal):
    total = sum(v for _, v in rows) or 1
    colors = [pal["accent"], pal["accent2"], mix(pal["accent"], pal["bg"], 0.45),
              mix(pal["accent2"], pal["bg"], 0.45), mix(pal["accent"], pal["text"], 0.3), pal["muted"]]
    a = -90.0
    gap = 2.0
    for i, (lab, v) in enumerate(rows):
        sweep = v / total * 360.0
        a0, a1 = a + gap / 2, a + sweep - gap / 2
        if a1 <= a0:
            a1 = a0 + 0.5
        steps = max(6, int((a1 - a0) / 6))
        pts = []
        for k in range(steps + 1):
            ang = math.radians(a0 + (a1 - a0) * k / steps)
            pts.append((cx + ro * math.cos(ang), cy + ro * math.sin(ang)))
        for k in range(steps, -1, -1):
            ang = math.radians(a0 + (a1 - a0) * k / steps)
            pts.append((cx + ri * math.cos(ang), cy + ri * math.sin(ang)))
        fb = sl.shapes.build_freeform(Inches(pts[0][0]), Inches(pts[0][1]), scale=1.0)
        fb.add_line_segments([(Inches(x), Inches(y)) for x, y in pts[1:]], close=True)
        sp = fb.convert_to_shape()
        sp.fill.solid(); sp.fill.fore_color.rgb = colors[i % len(colors)]
        sp.line.fill.background(); sp.shadow.inherit = False
        a += sweep
    return colors


def add_data(prs, chart, rows, pal, num, total, ds, variant):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(sl, pal["bg"]); draw_bg(sl, pal, variant)
    subject = str(prs.core_properties.subject or "")
    note = str(chart.get("chart_note") or "").strip()
    if not note:
        note = "Оценочные доли по теме «" + (subject or "презентация") + "», для наглядности."
    ctitle = trunc(str(chart.get("title") or "Данные в цифрах"), 48)
    add_tb(sl, 0.6, 0.3, 12.1, 0.8, ctitle, one_line_size(ctitle, 12.0, 36, 20),
           pal["text"], True, font=pal["hfont"])
    add_rect(sl, 0.62, 1.15, 2.4, 0.06, pal["accent"])
    add_tb(sl, 0.62, 1.30, 12.0, 0.4, trunc(note, 110), 14, pal["muted"], ital=True, font=pal["bfont"])
    tsum = sum(v for _, v in rows)
    vmax = max(v for _, v in rows)
    ll, lv = max(rows, key=lambda r: r[1])
    lp = lv / tsum * 100 if tsum else 0
    colors = draw_donut(sl, 2.7, 4.3, 2.0, 1.2, rows, pal)
    pie = str(chart.get("type", "")).lower() == "pie"
    td = "100%" if pie and 95 <= tsum <= 105 else fmt_val(tsum)
    add_tb(sl, 1.7, 3.9, 2.0, 0.8, td, fit_fs(td, 1.8, 60, 34, 20), pal["text"], True,
           al=PP_ALIGN.CENTER, font=pal["hfont"])
    add_tb(sl, 1.7, 4.6, 2.0, 0.4, "всего", 12, pal["muted"], al=PP_ALIGN.CENTER, font=pal["bfont"])
    rx, rw = 5.3, 7.4
    track = mix(pal["accent"], pal["bg"], 0.85)
    for i, (lab, val) in enumerate(rows[:6]):
        ry = 1.95 + i * 0.82
        pct = val / tsum * 100 if tsum else 0
        lead = (lab == ll and val == lv)
        add_rect(sl, rx, ry + 0.06, 0.26, 0.26, colors[i % len(colors)])
        add_tb(sl, rx + 0.4, ry, 4.4, 0.32, ("🏆 " if lead else "") + trunc(lab, 28), 15, pal["text"], True, font=pal["bfont"])
        add_tb(sl, rx + rw - 2.6, ry - 0.04, 2.6, 0.4, fmt_val(val) + " · {:.0f}%".format(pct), 17,
               pal["accent"] if lead else pal["text"], True, al=PP_ALIGN.RIGHT, font=pal["hfont"])
        by = ry + 0.38
        add_rr(sl, rx, by, rw, 0.24, track)
        fw = max(0.35, rw * (val / vmax))
        add_rr(sl, rx, by, fw, 0.24, colors[i % len(colors)])
    footer(sl, pal, num, total, ds)
    sl.notes_slide.notes_text_frame.text = "Лидер: " + ll + " ({:.0f}%). ".format(lp) + note


def add_final(prs, content, pal, num, total, ds, variant):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(sl, pal["bg"]); draw_bg(sl, pal, variant)
    concl = trunc(str(content.get("conclusion") or "Спасибо за внимание!"), 240)
    ch = est_lines(concl, 9.9, 22) * 22 * 1.3 / 72 + 0.3
    add_rr(sl, 1.5, 1.4, 10.3, ch, pal["panel"], a=80)
    add_tb(sl, 1.7, 1.55, 9.9, ch - 0.25, concl, 22, pal["text"], al=PP_ALIGN.CENTER, font=pal["bfont"], ls=1.3)
    tks = content.get("takeaways") or []
    if isinstance(tks, list) and tks:
        ty = 1.4 + ch + 0.25
        n = min(len(tks), 3)
        cw, gap = 3.9, 0.3
        sx = (13.333 - (n * cw + (n - 1) * gap)) / 2
        for i, tk in enumerate(tks[:3]):
            cx = sx + i * (cw + gap)
            add_rr(sl, cx, ty, cw, 1.0, pal["panel"], pal["accent"], Pt(1.5))
            add_tb(sl, cx + 0.15, ty + 0.15, cw - 0.3, 0.7, trunc(str(tk), 60), 13, pal["text"],
                   True, al=PP_ALIGN.CENTER, font=pal["bfont"], ls=1.15)
        hy = ty + 1.25
    else:
        hy = 1.4 + ch + 0.5
    add_tb(sl, 1.5, hy, 10.3, 1.3, "СПАСИБО ЗА ВНИМАНИЕ!", 46, pal["accent"],
           True, al=PP_ALIGN.CENTER, font=pal["hfont"])
    footer(sl, pal, num, total, ds)


def build_pptx(content, s, slide_imgs, title_img):
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    prs.core_properties.title = str(content.get("title") or s.topic)
    prs.core_properties.subject = s.topic
    prs.core_properties.author = "Presentation Bot v" + VER
    prs.core_properties.created = datetime.now()
    ds = datetime.now().strftime("%d.%m.%Y")
    key = resolve_style(s)
    pal = dict(PALETTES.get(key, PALETTES["dark"]))
    hf, bf = THEME_FONTS.get(key, ("Segoe UI", "Calibri"))
    pal["hfont"], pal["bfont"] = hf, bf
    seed = zlib.crc32(s.topic.encode("utf-8")) + s.bg_shift * 101
    slides, use_stats, use_chart, total = plan_layout(content, s)
    add_title(prs, content, pal, s, title_img, ds, pick_bg(key, seed, 0, "hero"), total)
    num = 2
    for i, item in enumerate(slides):
        img = slide_imgs[i] if i < len(slide_imgs) else None
        add_content(prs, item, pal, num, total, img, ds, pick_bg(key, seed, i + 1, "content"))
        num += 1
    if use_stats:
        add_stats(prs, content.get("stats") or [], pal, num, total, ds, pick_bg(key, seed, len(slides) + 1, "content")); num += 1
    if use_chart:
        add_data(prs, content.get("chart"), chart_rows(content.get("chart")), pal, num, total, ds, pick_bg(key, seed, len(slides) + 2, "content")); num += 1
    add_final(prs, content, pal, num, total, ds, pick_bg(key, seed, len(slides) + 3, "hero"))
    buf = io.BytesIO(); prs.save(buf)
    return buf.getvalue()


async def rebuild_and_send(update, context, s):
    if not s.last_content or s.last_imgs is None:
        await update.effective_chat.send_message("❌ Нет данных для пересборки"); return
    try:
        data = build_pptx(s.last_content, s, s.last_imgs, s.last_title_img)
        name = re.sub(r"[^\w\- ]+", "", s.topic).strip()[:40] or "presentation"
        await context.bot.send_document(chat_id=update.effective_chat.id,
                                        document=InputFile(io.BytesIO(data), filename=name + ".pptx"),
                                        caption="✅ Обновлено 👆")
    except Exception as e:
        log.exception("rebuild failed")
        await update.effective_chat.send_message("😔 Ошибка: " + str(e)[:200])


STAGES = ["🧠 GigaChat пишет текст…", "🖼 7 сервисов ищут фото параллельно…", "🎨 Подбираю обои под тему…",
          "📦 Готовлю файл…", "✅ Презентация готова!"]


async def stage(m, i):
    try:
        await m.edit_text(STAGES[min(i, len(STAGES) - 1)])
    except Exception:
        pass


def make_stub(s):
    t = trunc(s.topic, 45)
    return {"title": s.topic, "subtitle": "Обзор темы", "img": s.topic,
            "intro": "Презентация по запросу «" + t + "».",
            "slides": [
                {"title": "Что такое «" + t + "»", "lead": "Знакомство с предметом", "img": s.topic,
                 "bullets": ["Почему тема «" + t + "» заслуживает внимания",
                            "Ключевые понятия и определения темы «" + t + "»",
                            "Контекст и история появления «" + t + "»",
                            "Какие вопросы о «" + t + "» разберём дальше"],
                 "details": ["Тема «" + t + "» встречается чаще, чем кажется",
                            "Понимание «" + t + "» помогает принимать решения"],
                 "scheme": ["Определение термина", "Контекст темы", "План разбора"],
                 "fact": "", "speaker_notes": "Представьте тему «" + t + "»."},
                {"title": "Главные стороны «" + t + "»", "lead": "Основные аспекты темы", "img": s.topic + " details",
                 "bullets": ["Первый аспект темы «" + t + "» и его роль",
                            "Второй компонент «" + t + "» на практике",
                            "Третий фактор развития «" + t + "»",
                            "Как части «" + t + "» связаны между собой"],
                 "details": ["Каждая сторона «" + t + "» усиливает остальные",
                            "Вместе они дают целостную картину"],
                 "scheme": ["Анализ компонентов", "Взаимосвязи", "Системный взгляд"],
                 "fact": "", "speaker_notes": "Раскройте аспекты «" + t + "»."},
                {"title": "«" + t + "» в реальной жизни", "lead": "Применение и примеры", "img": s.topic + " application",
                 "bullets": ["Где встречается «" + t + "» каждый день",
                            "Примеры и кейсы по теме «" + t + "»",
                            "Какой эффект даёт «" + t + "»",
                            "Кому важно понимать «" + t + "»"],
                 "details": ["Примеры «" + t + "» есть в любой отрасли",
                            "Эффект заметен уже через неделю применения"],
                 "scheme": ["Теория к практике", "Примеры", "Масштабирование"],
                 "fact": "", "speaker_notes": "Приведите примеры по «" + t + "»."},
                {"title": "Выводы по «" + t + "»", "lead": "Итоги рассмотрения", "img": s.topic,
                 "bullets": ["Главная мысль о «" + t + "» в одном абзаце",
                            "Что запомнить о «" + t + "»",
                            "Куда развивается тема «" + t + "»",
                            "Как применить знания о «" + t + "»"],
                 "details": ["Знания о «" + t + "» легко применить сегодня",
                            "Дальнейшее изучение даст ещё больше пользы"],
                 "scheme": ["Обобщение", "Перспективы", "Призыв к действию"],
                 "fact": "", "speaker_notes": "Подведите итог по «" + t + "»."}],
            "stats": [], "chart": None,
            "takeaways": ["Тема «" + t + "» раскрыта по шагам", "Есть конкретные примеры", "Можно применять уже сегодня"],
            "conclusion": "Мы рассмотрели ключевые стороны запроса «" + t + "»."}


async def generate_simple_flow(update, context, s):
    cid = update.effective_chat.id
    status = update.effective_message
    s.busy = True
    t0 = time.monotonic()
    try:
        await stage(status, 0)
        src, err, wthumb = "AI", "", None
        try:
            content = await ask_ai_multi(s)
        except Exception as e:
            err = str(e)[:150]
            log.warning("AI failed: %s", e)
            try:
                content, wthumb = await wiki_fallback(s); src = "wiki"
            except Exception as we:
                log.error("wiki failed: %s", we)
                content = make_stub(s)
                src = "stub"
        slides, use_stats, use_chart, total = plan_layout(content, s)
        content["slides"] = slides
        if not use_stats:
            content["stats"] = []
        if not use_chart:
            content["chart"] = None
        s.last_content = content
        await stage(status, 1)
        async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=8, connect=3), headers=HTTP_HEADERS) as sess:
            try:
                pool = await asyncio.wait_for(fetch_pool(sess, content, s.topic, want=8), 15)
            except Exception:
                pool = []
        imgs = await fetch_imgs(slides, s.topic, limit=min(len(slides), 10), q=85)
        used = set()
        for im in imgs:
            if im:
                used.add(im[:200])
        pi = 0
        for i in range(len(imgs)):
            if not imgs[i]:
                while pi < len(pool) and pool[pi][:200] in used:
                    pi += 1
                if pi < len(pool):
                    imgs[i] = pool[pi]; used.add(pool[pi][:200]); pi += 1
        timg = wthumb
        if not timg:
            for im in pool:
                if im[:200] not in used:
                    timg = im; break
        if not timg and pool:
            timg = pool[0]
        pics = sum(1 for x in imgs if x) + (1 if timg else 0)
        ph = sum(1 for x in imgs if not x)
        s.last_imgs, s.last_title_img = imgs, timg
        await stage(status, 2)
        data = build_pptx(content, s, imgs, timg)
        mb = len(data) / 1048576
        if mb > 7:
            imgs2 = []
            for im in imgs:
                if im:
                    try:
                        imgs2.append(prepare_image(im, q=55))
                    except Exception:
                        imgs2.append(im)
                else:
                    imgs2.append(None)
            s.last_imgs = imgs2
            data = build_pptx(content, s, imgs2, timg)
            mb = len(data) / 1048576
        await stage(status, 3)
        name = re.sub(r"[^\w\- ]+", "", s.topic).strip()[:40] or "presentation"
        secs = int(time.monotonic() - t0)
        words = sum(len(str(b).split()) for x in slides for b in x.get("bullets", []))
        cap = "✅ Готово за " + str(secs) + "с!\n🎨 " + PALETTE_NAMES.get(resolve_style(s), "")
        cap += " | 🖼 " + str(pics) + " фото"
        if ph:
            cap += " | 📌 " + str(ph) + " карточек-подробностей"
        cap += " | 📝 " + str(words) + " слов\nv" + VER + " | " + str(total) + " слайдов | "
        cap += "{:.1f}".format(mb) + " MB"
        if use_chart:
            cap += " | 🍩 донат"
        if src == "AI":
            cap += "\n🤖 GigaChat: " + str(content.get("_model", ""))
        elif src == "wiki":
            cap += "\n⚠️ GigaChat недоступен (" + err + ") → Википедия"
        else:
            cap += "\n⚠️ Необычная тема → структурированный обзор"
        await context.bot.send_document(chat_id=cid, document=InputFile(io.BytesIO(data), filename=name + ".pptx"), caption=cap)
        kb, row = [], []
        for i in range(1, min(len(slides), 8) + 1):
            row.append(InlineKeyboardButton(str(i), callback_data="edit:" + str(i)))
            if len(row) == 4:
                kb.append(row); row = []
        if row:
            kb.append(row)
        kb.append([InlineKeyboardButton("🎭 Другой фон", callback_data="bg"),
                   InlineKeyboardButton("🎲 Случайная тема", callback_data="rand")])
        kb.append([InlineKeyboardButton("🔄 Перегенерировать", callback_data="regen")])
        await context.bot.send_message(cid, "✏️ Номер слайда = новый заголовок:", reply_markup=InlineKeyboardMarkup(kb))
        await stage(status, 4)
    except Exception as e:
        log.exception("generation failed")
        try:
            await status.edit_text("😔 Не получилось.\n" + (type(e).__name__ + ": " + str(e))[:300] + "\n\n/start")
        except Exception:
            pass
    finally:
        s.busy = False


async def health(_r):
    return web.Response(text="OK")


async def main():
    log.info("v%s | token:%s key:%s", VER, bool(BOT_TOKEN), bool(GIGACHAT_AUTH_KEY))
    if not BOT_TOKEN or not GIGACHAT_AUTH_KEY:
        log.error("Нужны BOT_TOKEN и GIGACHAT_AUTH_KEY"); return
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("status", cmd_status))
    app.add_handler(CommandHandler("content", cmd_content))
    app.add_handler(CommandHandler("cancel", cmd_cancel))
    app.add_handler(CallbackQueryHandler(on_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_message))
    await app.initialize(); await app.start()
    await app.updater.start_polling(drop_pending_updates=True)
    log.info("Bot started v%s", VER)
    wa = web.Application()
    wa.router.add_get("/", health); wa.router.add_get("/health", health)
    run = web.AppRunner(wa); await run.setup()
    site = web.TCPSite(run, "0.0.0.0", PORT); await site.start()
    try:
        await asyncio.Event().wait()
    finally:
        await run.cleanup(); await app.updater.stop(); await app.stop(); await app.shutdown()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        pass