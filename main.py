
# -*- coding: utf-8 -*-
"""MinePoo: Telegram presentation bot powered by GigaChat and Wikimedia Commons."""
from __future__ import annotations

import asyncio
import base64
import hashlib
import html
import io
import json
import logging
import os
import re
import ssl
import time
import uuid
import zlib
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any
from urllib.parse import quote

import aiohttp
from aiohttp import web
from PIL import Image, ImageOps, UnidentifiedImageError
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile, Update
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler, ContextTypes,
    MessageHandler, filters,
)

# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------
VERSION = "50.1"
BOT_TOKEN = (os.getenv("BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
GIGACHAT_AUTH_KEY = os.getenv("GIGACHAT_AUTH_KEY", "").strip()
GIGACHAT_SCOPE = os.getenv("GIGACHAT_SCOPE", "GIGACHAT_API_PERS").strip()
PORT = int(os.getenv("PORT", "10000"))

OAUTH_URL = "https://ngw.devices.sberbank.ru:9443/api/v2/oauth"
API_BASE = "https://gigachat.devices.sberbank.ru/api/v1"
COMMONS_API = "https://commons.wikimedia.org/w/api.php"
VERIFY_SSL = os.getenv("GIGACHAT_VERIFY_SSL", "false").lower() in {"1", "true", "yes", "on"}
SSL_CONTEXT = ssl.create_default_context()
if not VERIFY_SSL:
    # Kept for compatibility with the original bot's GigaChat connection.
    # Enable GIGACHAT_VERIFY_SSL=true when certificate verification works in Render.
    SSL_CONTEXT.check_hostname = False
    SSL_CONTEXT.verify_mode = ssl.CERT_NONE

HTTP_HEADERS = {"User-Agent": f"MinePooPresentationBot/{VERSION} (Telegram; Wikimedia Commons)"}
SLIDE_COUNTS = (3, 5, 7, 10, 12, 15)  # total slides, including cover and conclusion
MAX_SOURCE_CHARS = 10000
MAX_IMAGE_BYTES = 15 * 1024 * 1024
MAX_PPTX_MB = 19

logging.basicConfig(
    level=os.getenv("LOG_LEVEL", "INFO").upper(),
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
log = logging.getLogger("minepoo")

# -----------------------------------------------------------------------------
# Visual themes
# -----------------------------------------------------------------------------
THEMES: dict[str, dict[str, str]] = {
    "dark": {"label": "🌙 Тёмная", "bg": "151923", "panel": "222B3B", "accent": "55D6BE", "accent2": "8B7CFF", "text": "F5F7FB", "muted": "B9C2D0", "head": "Aptos Display", "body": "Aptos"},
    "light": {"label": "☀️ Светлая", "bg": "F4F6FA", "panel": "FFFFFF", "accent": "276EF1", "accent2": "16A085", "text": "172033", "muted": "596579", "head": "Aptos Display", "body": "Aptos"},
    "ocean": {"label": "🌊 Морская", "bg": "082C3A", "panel": "104355", "accent": "46D9C7", "accent2": "58A6FF", "text": "F0FCFF", "muted": "B0D2D9", "head": "Aptos Display", "body": "Aptos"},
    "sunset": {"label": "🌇 Закат", "bg": "28152D", "panel": "3B2043", "accent": "FF9671", "accent2": "FFD166", "text": "FFF6F0", "muted": "E0C6D2", "head": "Georgia", "body": "Aptos"},
    "nature": {"label": "🌿 Природа", "bg": "17271D", "panel": "263C2B", "accent": "A3D977", "accent2": "62C6A0", "text": "F4F8EF", "muted": "C2D0B9", "head": "Georgia", "body": "Aptos"},
    "royal": {"label": "👑 Royal", "bg": "1B1730", "panel": "2B2447", "accent": "EACB78", "accent2": "A68BFA", "text": "FBF7EA", "muted": "CDC5DF", "head": "Georgia", "body": "Aptos"},
    "neon": {"label": "💚 Неон", "bg": "10151A", "panel": "1B252B", "accent": "4DFFB5", "accent2": "FF5CA8", "text": "F2FFF9", "muted": "B6C9C1", "head": "Aptos Display", "body": "Aptos"},
    "paper": {"label": "📜 Бумага", "bg": "F1EBDD", "panel": "FFF9ED", "accent": "A94F2A", "accent2": "52735B", "text": "302820", "muted": "766B5E", "head": "Georgia", "body": "Aptos"},
    "mono": {"label": "⬛ Моно", "bg": "151515", "panel": "242424", "accent": "F3F3F3", "accent2": "9B9B9B", "text": "FFFFFF", "muted": "C0C0C0", "head": "Aptos Display", "body": "Aptos"},
}
THEME_WORDS = {
    "ocean": ("море", "океан", "пляж", "кораб", "sea", "ocean", "beach"),
    "nature": ("природ", "лес", "растен", "эколог", "животн", "климат", "nature", "forest"),
    "sunset": ("искусств", "музык", "кино", "театр", "дизайн", "art", "music", "cinema"),
    "royal": ("бизнес", "финанс", "банк", "инвест", "эконом", "business", "finance"),
    "neon": ("технолог", "робот", "программ", "нейросет", "компьютер", "ии", "ai", "technology"),
    "paper": ("истор", "литератур", "культур", "археолог", "history", "literature", "culture"),
}
TYPO_FIXES = {
    "презинтация": "презентация", "интелект": "интеллект",
    "искуственный": "искусственный", "завтракк": "завтрак",
    "ужинн": "ужин", "футболл": "футбол", "космас": "космос",
}


def to_rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value.lstrip("#"))


def normalize_topic(value: str) -> str:
    words = re.sub(r"\s+", " ", (value or "").strip()).split()
    return " ".join(TYPO_FIXES.get(w.lower().strip(".,!?;:"), w) for w in words)


def choose_theme(topic: str) -> str:
    low = (topic or "").lower()
    for theme, words in THEME_WORDS.items():
        if any(word in low for word in words):
            return theme
    choices = tuple(THEMES)
    return choices[zlib.crc32(low.encode("utf-8")) % len(choices)]


@dataclass
class Session:
    topic: str = ""
    source: str = ""
    count: int = 10
    lang: str = "ru"
    style: str = "auto"
    busy: bool = False
    editing_slide: int | None = None
    last_content: dict[str, Any] | None = None
    last_images: list[dict[str, Any] | None] | None = None
    last_cover: dict[str, Any] | None = None
    history: list[str] = field(default_factory=list)

    @property
    def theme(self) -> str:
        return choose_theme(self.topic) if self.style == "auto" else (self.style if self.style in THEMES else "dark")

    @property
    def theme_label(self) -> str:
        return ("🪄 Авто → " if self.style == "auto" else "") + THEMES[self.theme]["label"]


SESSIONS: dict[int, Session] = {}


def get_session(user_id: int) -> Session:
    if user_id not in SESSIONS:
        SESSIONS[user_id] = Session()
    return SESSIONS[user_id]

# -----------------------------------------------------------------------------
# Telegram interface
# -----------------------------------------------------------------------------
def settings_keyboard(s: Session) -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton(("✅ " if s.count == n else "") + str(n), callback_data=f"count:{n}") for n in SLIDE_COUNTS[:3]],
        [InlineKeyboardButton(("✅ " if s.count == n else "") + str(n), callback_data=f"count:{n}") for n in SLIDE_COUNTS[3:]],
        [InlineKeyboardButton(("✅ " if s.lang == "ru" else "") + "🇷🇺 Русский", callback_data="lang:ru"), InlineKeyboardButton(("✅ " if s.lang == "en" else "") + "🇬🇧 English", callback_data="lang:en")],
    ]
    style_rows = (("auto", "dark", "light", "ocean"), ("sunset", "nature", "royal", "neon"), ("paper", "mono"))
    names = {"auto": "🪄 Авто", **{k: v["label"] for k, v in THEMES.items()}}
    for group in style_rows:
        rows.append([InlineKeyboardButton(("✅ " if s.style == key else "") + names[key], callback_data=f"style:{key}") for key in group])
    rows.append([InlineKeyboardButton("🚀 Создать презентацию", callback_data="generate")])
    return InlineKeyboardMarkup(rows)


def settings_text(s: Session) -> str:
    note = f"\n📄 Текст-основа: {len(s.source)} символов" if s.source else ""
    return (f"📌 Тема: {s.topic}{note}\n\n🔢 Всего слайдов: {s.count} (включая титульный и финальный)\n"
            f"🎨 Оформление: {s.theme_label}\n\nВыбери настройки и нажми «Создать презентацию».")


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    s = get_session(update.effective_user.id)
    s.topic, s.source, s.editing_slide = "", "", None
    key_state = "✅ Ключ GigaChat найден." if GIGACHAT_AUTH_KEY else "⚠️ Не найден GIGACHAT_AUTH_KEY в Render → Environment."
    await update.effective_message.reply_text(
        f"Привет! Я MinePoo {VERSION} — бот для создания презентаций PowerPoint.\n\n"
        "1. Отправь тему или большой текст.\n2. Выбери число слайдов и оформление.\n3. Нажми «Создать презентацию».\n\n"
        "Содержание создаёт GigaChat, фотографии ищутся отдельно для каждого слайда в Wikimedia Commons.\n\n"
        f"{key_state}\nКоманды: /help, /status, /content, /cancel"
    )


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.effective_message.reply_text(
        "📚 Справка MinePoo\n\nОтправь тему или исходный текст, выбери настройки и нажми «Создать».\n\n"
        "/start — начать заново\n/status — проверить GigaChat\n/content — содержание последней презентации\n/cancel — отменить изменение заголовка\n\n"
        "Изображения берутся из Wikimedia Commons. Если для запроса не находится подходящая фотография, на слайде появится аккуратная заглушка."
    )


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = await update.effective_message.reply_text("🔑 Проверяю соединение с GigaChat…")
    if not GIGACHAT_AUTH_KEY:
        await message.edit_text("❌ GIGACHAT_AUTH_KEY пуст. Добавь ключ в Render → Environment.")
        return
    try:
        token = await get_gigachat_token(force=True)
        models = await get_models(token)
        text = "\n".join("• " + name for name in models[:8]) if models else "• Токен получен; список моделей не вернулся."
        await message.edit_text("✅ Токен GigaChat получен.\n\nМодели:\n" + text)
    except Exception as exc:
        log.exception("GigaChat status check failed")
        await message.edit_text("❌ GigaChat недоступен:\n" + str(exc)[:350])


async def cmd_content(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    s = get_session(update.effective_user.id)
    if not s.last_content:
        await update.effective_message.reply_text("Сначала создай презентацию.")
        return
    lines = ["📋 " + str(s.last_content.get("title", s.topic)), ""]
    for i, slide in enumerate(s.last_content.get("slides", []), 1):
        lines.append(f"{i}. {slide.get('title', 'Без заголовка')}")
        lines.extend("• " + str(b) for b in slide.get("bullets", [])[:3])
        lines.append("")
    result = "\n".join(lines)
    for start in range(0, len(result), 3900):
        await update.effective_message.reply_text(result[start:start + 3900])


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    get_session(update.effective_user.id).editing_slide = None
    await update.effective_message.reply_text("Изменение заголовка отменено.")


async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    s = get_session(update.effective_user.id)
    text = (update.effective_message.text or "").strip()
    if not text:
        return
    if s.busy:
        await update.effective_message.reply_text("⏳ Я ещё создаю предыдущую презентацию. Дождись файла и отправь новый запрос.")
        return
    if s.editing_slide is not None:
        index, s.editing_slide = s.editing_slide, None
        slides = (s.last_content or {}).get("slides", [])
        if 0 <= index < len(slides):
            slides[index]["title"] = text[:120]
            await rebuild_and_send(update.effective_chat.id, context, s, "✅ Заголовок изменён.")
        else:
            await update.effective_message.reply_text("Слайд не найден. Создай презентацию заново.")
        return

    if len(text) > 220:
        s.source = text[:MAX_SOURCE_CHARS]
        first_line = next((line.strip() for line in text.splitlines() if line.strip()), "Презентация по тексту")
        s.topic = normalize_topic(first_line[:300])
    else:
        s.source = ""
        s.topic = normalize_topic(text[:300])
    if not s.topic:
        await update.effective_message.reply_text("Напиши тему презентации.")
        return
    if s.topic not in s.history:
        s.history.append(s.topic)
    s.history = s.history[-6:]
    await update.effective_message.reply_text(settings_text(s), reply_markup=settings_keyboard(s))


async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    q = update.callback_query
    await q.answer()
    s = get_session(q.from_user.id)
    data = q.data or ""
    if data.startswith("count:"):
        try:
            value = int(data.split(":", 1)[1])
            if value in SLIDE_COUNTS:
                s.count = value
        except ValueError:
            pass
        await refresh_settings(q, s)
        return
    if data.startswith("lang:"):
        value = data.split(":", 1)[1]
        if value in ("ru", "en"):
            s.lang = value
        await refresh_settings(q, s)
        return
    if data.startswith("style:"):
        value = data.split(":", 1)[1]
        if value == "auto" or value in THEMES:
            s.style = value
        if s.last_content:
            await rebuild_and_send(q.message.chat_id, context, s, "🎨 Оформление обновлено.")
        else:
            await refresh_settings(q, s)
        return
    if data == "generate" or data == "regenerate":
        if s.busy:
            await q.message.reply_text("⏳ Презентация уже создаётся.")
            return
        if not s.topic:
            await q.message.reply_text("Сначала отправь тему.")
            return
        await generate_presentation(q.message.chat_id, context, s)
        return
    if data == "random_style":
        s.style = __import__("random").choice(list(THEMES))
        if s.last_content:
            await rebuild_and_send(q.message.chat_id, context, s, "🎨 Случайное оформление применено.")
        else:
            await refresh_settings(q, s)
        return
    if data.startswith("edit:"):
        try:
            index = int(data.split(":", 1)[1])
            if not s.last_content or not 0 <= index < len(s.last_content.get("slides", [])):
                raise ValueError
            s.editing_slide = index
            await q.message.reply_text(f"✏️ Отправь новый заголовок для слайда {index + 1} (до 120 символов), либо /cancel.")
        except ValueError:
            await q.message.reply_text("Неверный номер слайда.")


async def refresh_settings(q, s: Session) -> None:
    try:
        await q.edit_message_text(settings_text(s), reply_markup=settings_keyboard(s))
    except Exception:
        log.debug("Could not refresh settings", exc_info=True)

# -----------------------------------------------------------------------------
# GigaChat API
# -----------------------------------------------------------------------------
_TOKEN: dict[str, Any] = {"value": "", "expires": 0.0}
_MODELS: dict[str, Any] = {"value": [], "updated": 0.0}


def normalized_auth_key() -> str:
    key = GIGACHAT_AUTH_KEY.strip()
    if key.lower().startswith("basic "):
        key = key[6:].strip()
    if ":" in key:
        key = base64.b64encode(key.encode("utf-8")).decode("ascii")
    return key


async def get_gigachat_token(force: bool = False) -> str:
    now = time.time()
    if not force and _TOKEN["value"] and now < _TOKEN["expires"]:
        return str(_TOKEN["value"])
    key = normalized_auth_key()
    if not key:
        raise RuntimeError("GIGACHAT_AUTH_KEY не задан в Render → Environment")
    headers = {
        "Authorization": "Basic " + key,
        "RqUID": str(uuid.uuid4()),
        "Content-Type": "application/x-www-form-urlencoded",
        "Accept": "application/json",
    }
    timeout = aiohttp.ClientTimeout(total=25, connect=8)
    async with aiohttp.ClientSession(timeout=timeout, headers=HTTP_HEADERS) as client:
        async with client.post(OAUTH_URL, data={"scope": GIGACHAT_SCOPE}, headers=headers, ssl=SSL_CONTEXT) as response:
            body = await response.text()
            if response.status != 200:
                raise RuntimeError(f"GigaChat OAuth HTTP {response.status}: {body[:220]}")
            payload = json.loads(body)
    token = payload.get("access_token")
    if not token:
        raise RuntimeError("GigaChat OAuth не вернул access_token")
    try:
        expires = float(payload.get("expires_at", 0)) / 1000.0 - 90
    except (TypeError, ValueError):
        expires = now + 1500
    _TOKEN["value"] = token
    _TOKEN["expires"] = max(now + 60, expires if expires else now + 1500)
    return str(token)


async def get_models(token: str) -> list[str]:
    now = time.time()
    if _MODELS["value"] and now - _MODELS["updated"] < 3600:
        return list(_MODELS["value"])
    try:
        async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=18), headers=HTTP_HEADERS) as client:
            async with client.get(API_BASE + "/models", headers={"Authorization": "Bearer " + token}, ssl=SSL_CONTEXT) as response:
                if response.status != 200:
                    return []
                payload = await response.json(content_type=None)
        values = [str(item["id"]) for item in payload.get("data", []) if item.get("id") and "embed" not in str(item["id"]).lower()]
        _MODELS.update(value=values, updated=now)
        return values
    except Exception as exc:
        log.warning("GigaChat model list unavailable: %s", exc)
        return []


def ordered_models(available: list[str]) -> list[str]:
    preferred = ["GigaChat-2-Max", "GigaChat-2-Pro", "GigaChat-2", "GigaChat-Max", "GigaChat-Pro", "GigaChat-Plus", "GigaChat", "GigaChat-Lite"]
    if not available:
        return preferred
    return [name for name in preferred if name in available] + [name for name in available if name not in preferred]


async def ask_gigachat(prompt: str) -> tuple[str, str]:
    token = await get_gigachat_token()
    models = ordered_models(await get_models(token))
    messages = [
        {"role": "system", "content": "Ты профессиональный автор презентаций. Верни только валидный JSON. Не выдумывай статистику, источники, цитаты и точные даты."},
        {"role": "user", "content": prompt},
    ]
    last_error = "нет доступной модели"
    timeout = aiohttp.ClientTimeout(total=150, connect=10)
    for model in models:
        payload = {"model": model, "messages": messages, "temperature": 0.35, "max_tokens": 8192, "stream": False}
        try:
            async with aiohttp.ClientSession(timeout=timeout, headers=HTTP_HEADERS) as client:
                async with client.post(API_BASE + "/chat/completions", json=payload,
                                       headers={"Authorization": "Bearer " + token, "Content-Type": "application/json"},
                                       ssl=SSL_CONTEXT) as response:
                    body = await response.text()
                    if response.status == 401:
                        token = await get_gigachat_token(force=True)
                        last_error = f"{model}: 401, токен обновлён"
                        continue
                    if response.status != 200:
                        last_error = f"{model}: HTTP {response.status}: {body[:180]}"
                        continue
                    data = json.loads(body)
                    choices = data.get("choices") or []
                    answer = choices[0].get("message", {}).get("content", "") if choices else ""
                    if answer:
                        return str(answer), model
                    last_error = f"{model}: пустой ответ"
        except asyncio.TimeoutError:
            last_error = f"{model}: timeout"
        except Exception as exc:
            last_error = f"{model}: {str(exc)[:160]}"
            log.warning("GigaChat request failed for %s: %s", model, exc)
    raise RuntimeError("GigaChat не смог создать текст: " + last_error)


PROMPT = """Ты — профессиональный автор презентаций и редактор.
Верни только один корректный JSON-объект. Никакого Markdown до или после JSON.
ТЕМА: {topic}
ЯЗЫК: {language}
ЧИСЛО СОДЕРЖАТЕЛЬНЫХ СЛАЙДОВ: ровно {body_count}
ИСХОДНЫЙ ТЕКСТ (используй как главный источник; не противоречь ему):
{source}

Формат:
{{
 "title":"короткое название",
 "subtitle":"подзаголовок одним предложением",
 "cover_img":"2-5 ENGLISH words describing a concrete photo subject",
 "intro":"короткое вступление",
 "slides":[
  {{"title":"конкретный заголовок","lead":"главная мысль в одном предложении","img":"2-5 ENGLISH words describing a photo for THIS slide","bullets":["пункт 1","пункт 2","пункт 3","пункт 4"],"fact":"подтверждённый интересный факт или пустая строка","speaker_notes":"2-3 предложения для докладчика"}}
 ],
 "takeaways":["вывод 1","вывод 2","вывод 3"],
 "conclusion":"заключение"
}}

Правила:
1. slides должен содержать РОВНО {body_count} объектов, не добавляй титульный и заключительный слайды.
2. Весь текст, кроме img и cover_img, пиши на указанном языке.
3. Каждый слайд раскрывает отдельную часть темы, без повторов.
4. Пункты конкретные, короткие, содержательные; не пиши общие фразы.
5. Не выдумывай точные цифры, даты, исследования, цитаты или источники.
6. Если дан исходный текст, опирайся на него; не добавляй неподтверждённые сведения.
7. Для img называй фотографируемые объекты, а не абстрактные идеи.
8. Проверь корректность JSON, двойные кавычки и отсутствие trailing comma.
"""


def extract_json(text: str) -> str | None:
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.I)
    text = re.sub(r"\s*```$", "", text)
    start, end = text.find("{"), text.rfind("}")
    return text[start:end + 1] if start >= 0 and end > start else None


def clean_text(value: Any, limit: int = 500) -> str:
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        value = json.dumps(value, ensure_ascii=False)
    return re.sub(r"\s+", " ", str(value)).strip()[:limit]


def normalize_slide(raw: Any, index: int, topic: str, lang: str) -> dict[str, Any]:
    raw = raw if isinstance(raw, dict) else {}
    bullets = raw.get("bullets") if isinstance(raw.get("bullets"), list) else []
    bullets = [clean_text(value, 250) for value in bullets]
    bullets = [value for value in bullets if value][:4]
    if len(bullets) < 3:
        defaults = ([f"Определи основные понятия темы «{topic}».", "Покажи ключевые элементы и связи между ними.", "Объясни, где знания можно применить на практике."] if lang == "ru" else [f"Define the key concepts of {topic}.", "Explain the main elements and how they connect.", "Show where this knowledge can be applied."])
        bullets += defaults[:3 - len(bullets)]
    return {
        "title": clean_text(raw.get("title"), 110) or f"Раздел {index + 1}",
        "lead": clean_text(raw.get("lead"), 220),
        "img": clean_text(raw.get("img"), 120),
        "bullets": bullets,
        "fact": clean_text(raw.get("fact"), 240),
        "speaker_notes": clean_text(raw.get("speaker_notes"), 1200),
    }


def fallback_content(s: Session) -> dict[str, Any]:
    titles_ru = ["Контекст темы", "Основные элементы", "Как это работает", "Практическое применение", "Преимущества", "Ограничения", "Примеры", "Сравнение подходов", "Факторы развития", "Перспективы", "Ключевые выводы", "Что запомнить", "Итоговый взгляд"]
    titles_en = ["Topic context", "Core elements", "How it works", "Practical use", "Advantages", "Limitations", "Examples", "Comparing approaches", "Development factors", "Future outlook", "Key findings", "What to remember", "Final view"]
    titles = titles_ru if s.lang == "ru" else titles_en
    slides = []
    for i in range(s.count - 2):
        title = titles[i % len(titles)]
        if s.lang == "ru":
            bullets = [f"Определи, что означает понятие «{s.topic}» и в каком контексте оно используется.", "Выдели главные составляющие темы и объясни роль каждой.", "Покажи условия, влияющие на применение и результат.", "Отдели подтверждённые факты от предположений."]
            lead = f"Системный взгляд помогает разобраться в теме «{s.topic}»."
        else:
            bullets = [f"Define what {s.topic} means and in what context it is used.", "Identify the main components and explain their roles.", "Show the conditions that influence its application and outcomes.", "Separate confirmed facts from assumptions."]
            lead = f"A structured view helps explain {s.topic}."
        slides.append({"title": title, "lead": lead, "img": "", "bullets": bullets, "fact": "", "speaker_notes": lead})
    return {
        "title": s.topic,
        "subtitle": "Структурированный обзор ключевых аспектов" if s.lang == "ru" else "A structured overview of the key aspects",
        "cover_img": "", "intro": "Последовательный обзор выбранной темы." if s.lang == "ru" else "A step-by-step overview of the selected topic.",
        "slides": slides,
        "takeaways": (["Понимай контекст", "Проверяй факты", "Учитывай ограничения"] if s.lang == "ru" else ["Understand context", "Verify facts", "Consider limitations"]),
        "conclusion": "Для надёжных выводов сопоставляй несколько источников." if s.lang == "ru" else "Compare several sources before drawing conclusions.",
    }


async def generate_content(s: Session) -> tuple[dict[str, Any], str]:
    prompt = PROMPT.format(
        topic=s.topic,
        language="Russian" if s.lang == "ru" else "English",
        body_count=s.count - 2,
        source=s.source or "(нет отдельного исходного текста)",
    )
    last_error: Exception | None = None
    for attempt in range(2):
        try:
            attempt_prompt = prompt if attempt == 0 else prompt + f"\nПОВТОР: верни ровно {s.count - 2} содержательных слайдов и валидный JSON."
            raw, model = await ask_gigachat(attempt_prompt)
            encoded = extract_json(raw)
            if not encoded:
                raise ValueError("В ответе нет JSON")
            data = json.loads(encoded)
            raw_slides = data.get("slides") if isinstance(data, dict) else None
            if not isinstance(raw_slides, list) or len(raw_slides) < s.count - 2:
                raise ValueError("GigaChat вернул недостаточно слайдов")
            data["slides"] = [normalize_slide(raw_slides[i], i, s.topic, s.lang) for i in range(s.count - 2)]
            data["title"] = clean_text(data.get("title"), 140) or s.topic
            data["subtitle"] = clean_text(data.get("subtitle"), 220)
            data["cover_img"] = clean_text(data.get("cover_img") or data.get("img"), 120)
            data["intro"] = clean_text(data.get("intro"), 500)
            data["conclusion"] = clean_text(data.get("conclusion"), 500)
            takes = data.get("takeaways") if isinstance(data.get("takeaways"), list) else []
            takes = [clean_text(x, 130) for x in takes if clean_text(x, 130)][:3]
            defaults = ["Проверяй факты", "Учитывай контекст", "Делай обоснованные выводы"] if s.lang == "ru" else ["Verify facts", "Consider context", "Draw supported conclusions"]
            data["takeaways"] = takes + defaults[len(takes):]
            data["_model"] = model
            return data, model
        except Exception as exc:
            last_error = exc
            log.warning("GigaChat generation attempt %s failed: %s", attempt + 1, exc)
    raise RuntimeError(str(last_error or "GigaChat generation failed"))

# -----------------------------------------------------------------------------
# Wikimedia Commons image search and download
# -----------------------------------------------------------------------------
STOP_WORDS = {"the", "and", "for", "with", "from", "this", "that", "photo", "image", "picture", "background", "about", "into", "как", "для", "или", "это", "при"}


def words(text: str) -> list[str]:
    return [w for w in re.findall(r"[a-zа-яё0-9]{3,}", (text or "").lower()) if w not in STOP_WORDS][:12]


def strip_html(value: Any) -> str:
    if isinstance(value, dict):
        value = value.get("value", "")
    value = html.unescape(str(value or ""))
    return re.sub(r"\s+", " ", re.sub(r"<[^>]*>", " ", value)).strip()


async def search_commons(client: aiohttp.ClientSession, query: str) -> list[dict[str, Any]]:
    qwords = words(query)
    if not qwords:
        return []
    params = {
        "action": "query", "format": "json", "generator": "search",
        "gsrnamespace": "6", "gsrsearch": " ".join(qwords[:6]), "gsrlimit": "15",
        "prop": "imageinfo", "iiprop": "url|mime|size|extmetadata", "iiurlwidth": "1200",
    }
    try:
        async with client.get(COMMONS_API, params=params) as response:
            if response.status != 200:
                return []
            payload = await response.json(content_type=None)
    except (aiohttp.ClientError, asyncio.TimeoutError, ValueError) as exc:
        log.debug("Commons search failed: %s", exc)
        return []
    result = []
    for page in ((payload.get("query") or {}).get("pages") or {}).values():
        title = str(page.get("title", ""))
        low = title.lower()
        if any(term in low for term in ("logo", "icon", "flag", "diagram", "chart", "screenshot", "commons-logo", "symbol")):
            continue
        info = (page.get("imageinfo") or [{}])[0]
        if info.get("mime") not in {"image/jpeg", "image/png", "image/webp"}:
            continue
        width, height = int(info.get("width") or 0), int(info.get("height") or 0)
        if width < 450 or height < 300 or width * height < 180000:
            continue
        url = info.get("thumburl") or info.get("url")
        if not url or not str(url).startswith("https://"):
            continue
        title_words = words(title.replace("File:", "").replace("_", " "))
        score = sum(10 for w in qwords if w in title_words)
        score += sum(3 for w in qwords if len(w) > 5 and any(t.startswith(w) or w.startswith(t) for t in title_words))
        metadata = info.get("extmetadata") or {}
        page_url = info.get("descriptionurl") or ("https://commons.wikimedia.org/wiki/" + quote(title.replace(" ", "_")))
        result.append({
            "title": title, "url": str(url), "page_url": str(page_url),
            "credit": (strip_html(metadata.get("Artist")) or strip_html(metadata.get("Credit")) or "Автор не указан")[:150],
            "license": (strip_html(metadata.get("LicenseShortName")) or "См. страницу файла")[:80],
            "license_url": strip_html(metadata.get("LicenseUrl"))[:250],
            "score": score,
        })
    result.sort(key=lambda x: x["score"], reverse=True)
    return result


def process_image(raw: bytes) -> bytes | None:
    try:
        with Image.open(io.BytesIO(raw)) as source:
            image = ImageOps.exif_transpose(source).convert("RGB")
            image.thumbnail((1400, 1100), Image.Resampling.LANCZOS)
            output = io.BytesIO()
            image.save(output, "JPEG", quality=84, optimize=True)
            return output.getvalue()
    except (UnidentifiedImageError, OSError, ValueError):
        return None


async def download_image(client: aiohttp.ClientSession, candidate: dict[str, Any]) -> dict[str, Any] | None:
    try:
        async with client.get(candidate["url"], allow_redirects=True) as response:
            if response.status != 200:
                return None
            ctype = response.headers.get("Content-Type", "").lower()
            if "image" not in ctype and "octet-stream" not in ctype:
                return None
            raw = await response.content.read(MAX_IMAGE_BYTES + 1)
            if not raw or len(raw) > MAX_IMAGE_BYTES:
                return None
        data = process_image(raw)
        if not data:
            return None
        result = dict(candidate)
        result["data"] = data
        return result
    except (aiohttp.ClientError, asyncio.TimeoutError, ValueError):
        return None


async def find_photo(client: aiohttp.ClientSession, query: str, topic: str, used: set[str]) -> dict[str, Any] | None:
    search_queries = []
    for value in (query, f"{query} {topic}", topic):
        value = re.sub(r"\s+", " ", (value or "")).strip()
        if value and value not in search_queries:
            search_queries.append(value)
    batches = await asyncio.gather(*(search_commons(client, q) for q in search_queries), return_exceptions=True)
    candidates: list[dict[str, Any]] = []
    seen_urls: set[str] = set()
    for batch in batches:
        if isinstance(batch, list):
            for item in batch:
                if item["url"] not in seen_urls:
                    seen_urls.add(item["url"])
                    candidates.append(item)
    candidates.sort(key=lambda item: item["score"], reverse=True)
    # Download candidates in small batches. A duplicate image is not used twice
    # unless there is no other available result.
    for start in range(0, min(len(candidates), 12), 3):
        downloaded = await asyncio.gather(*(download_image(client, x) for x in candidates[start:start + 3]), return_exceptions=True)
        for item in downloaded:
            if isinstance(item, dict):
                digest = hashlib.sha1(item["data"]).hexdigest()
                if digest not in used:
                    used.add(digest)
                    return item
    return None


async def fetch_all_photos(content: dict[str, Any], s: Session) -> tuple[dict[str, Any] | None, list[dict[str, Any] | None]]:
    timeout = aiohttp.ClientTimeout(total=28, connect=8, sock_read=12)
    connector = aiohttp.TCPConnector(limit=12, ttl_dns_cache=300)
    used: set[str] = set()
    slides = content.get("slides", [])
    async with aiohttp.ClientSession(timeout=timeout, connector=connector, headers=HTTP_HEADERS) as client:
        semaphore = asyncio.Semaphore(4)
        async def one(query: str) -> dict[str, Any] | None:
            async with semaphore:
                return await find_photo(client, query, s.topic, used)
        cover_task = one(content.get("cover_img") or s.topic)
        slide_tasks = [one(slide.get("img") or slide.get("title") or s.topic) for slide in slides]
        results = await asyncio.gather(cover_task, *slide_tasks, return_exceptions=True)
    cover = results[0] if results and isinstance(results[0], dict) else None
    images = [x if isinstance(x, dict) else None for x in results[1:]]
    # If an individual slide query returns nothing, use the cover photo as a
    # last resort so the slide still has a visual instead of a broken image.
    for i, image in enumerate(images):
        if image is None and cover is not None:
            images[i] = cover
    return cover, images

# -----------------------------------------------------------------------------
# PowerPoint design helpers
# -----------------------------------------------------------------------------
SLIDE_W, SLIDE_H = 13.333, 7.5


def set_background(slide, color: RGBColor) -> None:
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def add_shape(slide, x: float, y: float, w: float, h: float, color: RGBColor, rounded: bool = False):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_text(slide, x: float, y: float, w: float, h: float, text: str, size: float,
             color: RGBColor, *, font: str = "Aptos", bold: bool = False,
             italic: bool = False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Inches(0.04)
    frame.margin_right = Inches(0.04)
    frame.margin_top = Inches(0.02)
    frame.margin_bottom = Inches(0.02)
    frame.vertical_anchor = valign
    paragraph = frame.paragraphs[0]
    paragraph.text = text or ""
    paragraph.alignment = align
    paragraph.space_after = Pt(0)
    for run in paragraph.runs:
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = color
    return box


def crop_image(data: bytes, ratio: float) -> bytes:
    try:
        with Image.open(io.BytesIO(data)) as source:
            image = ImageOps.exif_transpose(source).convert("RGB")
            w, h = image.size
            current = w / max(h, 1)
            if current > ratio:
                new_w = int(h * ratio)
                left = (w - new_w) // 2
                image = image.crop((left, 0, left + new_w, h))
            elif current < ratio:
                new_h = int(w / ratio)
                top = (h - new_h) // 2
                image = image.crop((0, top, w, top + new_h))
            out = io.BytesIO()
            image.save(out, "JPEG", quality=84, optimize=True)
            return out.getvalue()
    except Exception:
        return data


def photo_credit(photo: dict[str, Any] | None) -> str:
    if not photo:
        return "Фото не найдено"
    return f"Фото: {photo.get('credit', 'автор не указан')} · {photo.get('license', 'Commons')}"


def photo_notes(photo: dict[str, Any] | None) -> str:
    if not photo:
        return "Подходящее фото не найдено."
    return (f"Автор: {photo.get('credit', 'не указан')}\nЛицензия: {photo.get('license', 'не указана')}\n"
            f"Страница файла: {photo.get('page_url', '')}\nЛицензия URL: {photo.get('license_url', '')}")


def add_photo(slide, photo: dict[str, Any] | None, x: float, y: float, w: float, h: float,
              palette: dict[str, Any]) -> None:
    add_shape(slide, x - 0.045, y - 0.045, w + 0.09, h + 0.09, palette["accent"], True)
    if photo and photo.get("data"):
        data = crop_image(photo["data"], w / h)
        slide.shapes.add_picture(io.BytesIO(data), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
        add_shape(slide, x, y + h - 0.34, w, 0.34, palette["panel"])
        add_text(slide, x + 0.08, y + h - 0.29, w - 0.16, 0.22, photo_credit(photo)[:110], 7.2, palette["muted"], font=palette["body"])
    else:
        add_shape(slide, x, y, w, h, palette["panel"], True)
        add_text(slide, x + 0.2, y + h / 2 - 0.25, w - 0.4, 0.5, "Подходящее фото не найдено", 13, palette["muted"], font=palette["body"], align=PP_ALIGN.CENTER)


def add_footer(slide, palette: dict[str, Any], number: int, total: int) -> None:
    add_shape(slide, 0, 7.44, SLIDE_W * number / max(total, 1), 0.06, palette["accent"])
    add_text(slide, 0.58, 7.08, 3.0, 0.2, datetime.now().strftime("%d.%m.%Y"), 8.5, palette["muted"], font=palette["body"])
    add_text(slide, 11.3, 7.06, 1.4, 0.22, f"{number:02d} / {total:02d}", 8.5, palette["muted"], font=palette["body"], align=PP_ALIGN.RIGHT)


def add_cover(prs, content: dict[str, Any], s: Session, palette: dict[str, Any], photo, total: int) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, palette["bg"])
    add_shape(slide, 0.55, 0.55, 0.09, 1.0, palette["accent"], True)
    title = clean_text(content.get("title") or s.topic, 150)
    add_text(slide, 0.82, 1.0, 5.9, 2.05, title, 35 if len(title) < 45 else 28,
             palette["text"], font=palette["head"], bold=True)
    add_shape(slide, 0.85, 3.25, 1.5, 0.07, palette["accent"], True)
    subtitle = clean_text(content.get("subtitle"), 220)
    if subtitle:
        add_text(slide, 0.85, 3.58, 5.8, 0.8, subtitle, 18, palette["accent"], font=palette["body"])
    intro = clean_text(content.get("intro"), 450)
    if intro:
        add_shape(slide, 0.82, 4.8, 5.9, 1.15, palette["panel"], True)
        add_text(slide, 1.02, 4.98, 5.5, 0.78, intro, 13, palette["muted"], font=palette["body"])
    add_photo(slide, photo, 7.05, 0.82, 5.55, 5.85, palette)
    add_footer(slide, palette, 1, total)
    slide.notes_slide.notes_text_frame.text = "Титульный слайд.\n\n" + photo_notes(photo)


def add_content_slide(prs, item: dict[str, Any], photo, s: Session,
                      palette: dict[str, Any], number: int, total: int, index: int) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, palette["bg"])
    title = clean_text(item.get("title") or f"Слайд {number - 1}", 120)
    add_text(slide, 0.7, 0.42, 11.7, 0.76, title, 27 if len(title) < 45 else 23,
             palette["text"], font=palette["head"], bold=True)
    add_shape(slide, 0.74, 1.25, 1.15, 0.06, palette["accent"], True)
    lead = clean_text(item.get("lead"), 220)
    if lead:
        add_text(slide, 0.74, 1.44, 11.7, 0.52, lead, 13, palette["muted"], font=palette["body"], italic=True)
    # Alternate image placement to create visual rhythm across the deck.
    if index % 2 == 0:
        image_x, text_x = 0.78, 6.35
    else:
        image_x, text_x = 7.5, 0.78
    add_photo(slide, photo, image_x, 2.1, 5.0, 4.4, palette)
    bullets = item.get("bullets", [])[:4]
    row_h = 0.88
    for i, bullet in enumerate(bullets):
        y = 2.18 + i * row_h
        add_shape(slide, text_x, y + 0.12, 0.08, 0.32, palette["accent"], True)
        text = clean_text(bullet, 240)
        add_text(slide, text_x + 0.2, y, 5.65, 0.78, text, 15 if len(text) < 115 else 13.5,
                 palette["text"], font=palette["body"])
    fact = clean_text(item.get("fact"), 200)
    if fact:
        add_shape(slide, text_x, 5.95, 5.85, 0.55, palette["panel"], True)
        add_text(slide, text_x + 0.13, 6.05, 5.58, 0.34, "✦ " + fact, 10.5, palette["accent"], font=palette["body"])
    add_footer(slide, palette, number, total)
    notes = clean_text(item.get("speaker_notes"), 1300)
    slide.notes_slide.notes_text_frame.text = notes + "\n\n" + photo_notes(photo)


def add_ending(prs, content: dict[str, Any], s: Session, palette: dict[str, Any], photo, total: int) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide, palette["bg"])
    heading = "Главное" if s.lang == "ru" else "Key takeaways"
    add_text(slide, 0.82, 0.85, 5.9, 0.8, heading, 34, palette["text"], font=palette["head"], bold=True)
    conclusion = clean_text(content.get("conclusion"), 450)
    if conclusion:
        add_text(slide, 0.86, 1.75, 5.8, 1.1, conclusion, 15, palette["muted"], font=palette["body"])
    takeaways = content.get("takeaways", [])[:3]
    for i, point in enumerate(takeaways):
        y = 3.15 + i * 0.88
        add_shape(slide, 0.86, y, 5.8, 0.65, palette["panel"], True)
        add_text(slide, 1.06, y + 0.12, 5.4, 0.4, f"0{i + 1}  {clean_text(point, 140)}", 13, palette["text"], font=palette["body"])
    add_photo(slide, photo, 7.12, 0.9, 5.45, 5.7, palette)
    add_footer(slide, palette, total, total)
    slide.notes_slide.notes_text_frame.text = conclusion + "\n\n" + photo_notes(photo)


def build_pptx(content: dict[str, Any], s: Session,
               images: list[dict[str, Any] | None], cover_photo: dict[str, Any] | None) -> bytes:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
    prs.core_properties.title = clean_text(content.get("title") or s.topic, 240)
    prs.core_properties.subject = s.topic
    prs.core_properties.author = "MinePoo Presentation Bot"
    prs.core_properties.created = datetime.now()
    theme = THEMES[s.theme]
    palette = {k: to_rgb(theme[k]) for k in ("bg", "panel", "accent", "accent2", "text", "muted")}
    palette["head"], palette["body"] = theme["head"], theme["body"]
    slides = content.get("slides", [])
    total = len(slides) + 2
    add_cover(prs, content, s, palette, cover_photo, total)
    for i, item in enumerate(slides):
        photo = images[i] if i < len(images) else None
        add_content_slide(prs, item, photo, s, palette, i + 2, total, i)
    add_ending(prs, content, s, palette, cover_photo, total)
    output = io.BytesIO()
    prs.save(output)
    return output.getvalue()

# -----------------------------------------------------------------------------
# Generation, editing and delivery
# -----------------------------------------------------------------------------
STAGES = ["🧠 GigaChat готовит содержание…", "🖼 Ищу фотографии для слайдов…", "🎨 Собираю оформление…", "📦 Отправляю PowerPoint…"]


async def send_rebuilt(chat_id: int, context: ContextTypes.DEFAULT_TYPE, s: Session, caption: str) -> None:
    if not s.last_content or s.last_images is None:
        await context.bot.send_message(chat_id=chat_id, text="Сначала создай презентацию.")
        return
    data = build_pptx(s.last_content, s, s.last_images, s.last_cover)
    if len(data) > MAX_PPTX_MB * 1024 * 1024:
        raise RuntimeError("Файл слишком большой. Попробуй уменьшить число слайдов.")
    name = re.sub(r"[^\w -]+", "", s.topic, flags=re.UNICODE).strip().replace(" ", "_")[:45] or "presentation"
    await context.bot.send_document(chat_id=chat_id, document=InputFile(io.BytesIO(data), filename=name + ".pptx"), caption=caption[:1000])


async def rebuild_and_send(chat_id: int, context: ContextTypes.DEFAULT_TYPE, s: Session, caption: str) -> None:
    try:
        await send_rebuilt(chat_id, context, s, caption)
    except Exception as exc:
        log.exception("Could not rebuild presentation")
        await context.bot.send_message(chat_id=chat_id, text="Ошибка пересборки: " + str(exc)[:300])


async def generate_presentation(chat_id: int, context: ContextTypes.DEFAULT_TYPE, s: Session) -> None:
    s.busy = True
    started = time.monotonic()
    status = await context.bot.send_message(chat_id=chat_id, text=STAGES[0])
    ai_ok, model = True, ""
    try:
        try:
            content, model = await generate_content(s)
        except Exception as exc:
            ai_ok = False
            log.exception("GigaChat failed; creating fallback content")
            content = fallback_content(s)
            model = "резервный шаблон"
        await status.edit_text(STAGES[1])
        cover, images = await fetch_all_photos(content, s)
        s.last_content, s.last_images, s.last_cover = content, images, cover
        await status.edit_text(STAGES[2])
        data = build_pptx(content, s, images, cover)
        if len(data) > MAX_PPTX_MB * 1024 * 1024:
            # Re-encode images at lower resolution/quality, then rebuild.
            def smaller(photo):
                if not photo or not photo.get("data"):
                    return photo
                try:
                    with Image.open(io.BytesIO(photo["data"])) as im:
                        im.thumbnail((950, 750), Image.Resampling.LANCZOS)
                        buf = io.BytesIO()
                        im.convert("RGB").save(buf, "JPEG", quality=68, optimize=True)
                    copy = dict(photo)
                    copy["data"] = buf.getvalue()
                    return copy
                except Exception:
                    return photo
            images = [smaller(x) for x in images]
            cover = smaller(cover)
            s.last_images, s.last_cover = images, cover
            data = build_pptx(content, s, images, cover)
        if len(data) > MAX_PPTX_MB * 1024 * 1024:
            raise RuntimeError("PowerPoint превышает лимит 19 МБ.")
        await status.edit_text(STAGES[3])
        name = re.sub(r"[^\w -]+", "", s.topic, flags=re.UNICODE).strip().replace(" ", "_")[:45] or "presentation"
        found = sum(1 for item in images if item)
        missing = len(images) - found
        caption = (f"✅ Готово за {int(time.monotonic() - started)} сек.\n"
                   f"📑 Слайдов: {len(content.get('slides', [])) + 2}\n"
                   f"🖼 Фото на содержательных слайдах: {found}/{len(images)}\n"
                   f"🎨 Оформление: {s.theme_label}\n📦 Размер: {len(data) / 1048576:.1f} МБ")
        if missing:
            caption += f"\nℹ️ Для {missing} слайдов не удалось найти отдельное фото; проверь подключение или тему."
        caption += f"\n🤖 GigaChat: {model}" if ai_ok else "\n⚠️ GigaChat не ответил — использован резервный текст. Проверь /status."
        await context.bot.send_document(chat_id=chat_id, document=InputFile(io.BytesIO(data), filename=name + ".pptx"), caption=caption[:1000])
        rows, row = [], []
        for i, _slide in enumerate(content.get("slides", [])[:20]):
            row.append(InlineKeyboardButton(str(i + 1), callback_data=f"edit:{i}"))
            if len(row) == 5:
                rows.append(row)
                row = []
        if row:
            rows.append(row)
        rows.append([InlineKeyboardButton("🎲 Случайное оформление", callback_data="random_style"), InlineKeyboardButton("🔄 Пересоздать", callback_data="regenerate")])
        await context.bot.send_message(chat_id=chat_id, text="✏️ Нажми номер слайда, чтобы изменить его заголовок.", reply_markup=InlineKeyboardMarkup(rows))
        await status.edit_text("✅ Презентация готова!")
    except Exception as exc:
        log.exception("Presentation generation failed")
        try:
            await status.edit_text("😔 Не получилось создать презентацию.\n" + str(exc)[:400] + "\nПроверь /status и Logs в Render.")
        except Exception:
            await context.bot.send_message(chat_id=chat_id, text="Ошибка создания презентации: " + str(exc)[:400])
    finally:
        s.busy = False

# -----------------------------------------------------------------------------
# Render health endpoint and application startup
# -----------------------------------------------------------------------------
async def health(_request: web.Request) -> web.Response:
    return web.json_response({"status": "ok", "service": "MinePoo", "version": VERSION})


async def main() -> None:
    if not BOT_TOKEN:
        raise RuntimeError("Добавь BOT_TOKEN в Render → Environment")
    if not GIGACHAT_AUTH_KEY:
        raise RuntimeError("Добавь GIGACHAT_AUTH_KEY в Render → Environment")
    if not VERIFY_SSL:
        log.warning("GigaChat SSL verification is disabled. Enable GIGACHAT_VERIFY_SSL=true when possible.")

    bot = Application.builder().token(BOT_TOKEN).build()
    bot.add_handler(CommandHandler("start", cmd_start))
    bot.add_handler(CommandHandler("help", cmd_help))
    bot.add_handler(CommandHandler("status", cmd_status))
    bot.add_handler(CommandHandler("content", cmd_content))
    bot.add_handler(CommandHandler("cancel", cmd_cancel))
    bot.add_handler(CallbackQueryHandler(on_callback))
    bot.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_message))

    await bot.initialize()
    await bot.start()
    await bot.updater.start_polling(drop_pending_updates=True)

    web_app = web.Application()
    web_app.router.add_get("/", health)
    web_app.router.add_get("/health", health)
    runner = web.AppRunner(web_app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    log.info("MinePoo v%s started on port %s", VERSION, PORT)
    try:
        await asyncio.Event().wait()
    finally:
        await runner.cleanup()
        if bot.updater and bot.updater.running:
            await bot.updater.stop()
        await bot.stop()
        await bot.shutdown()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        log.info("MinePoo stopped")
