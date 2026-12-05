import asyncio
import base64
import io
import json
import logging
import os
import random
import re
import ssl
import time
import uuid
import zlib
from datetime import datetime

import aiohttp
from aiohttp import web
from PIL import Image, ImageDraw, ImageFilter, ImageOps
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile, Update
from telegram.ext import (
    Application, CallbackQueryHandler, CommandHandler, ContextTypes, MessageHandler, filters,
)

logging.basicConfig(format="%(asctime)s %(levelname)s %(name)s: %(message)s", level=logging.INFO)
logging.getLogger("httpx").setLevel(logging.WARNING)  # чтобы токен бота не попадал в логи
log = logging.getLogger("presentation-bot")

VER = "52"

BOT_TOKEN = os.getenv("BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN", "")
GIGACHAT_AUTH_KEY = os.getenv("GIGACHAT_AUTH_KEY", "")
GIGACHAT_SCOPE = os.getenv("GIGACHAT_SCOPE", "GIGACHAT_API_PERS")
GIGACHAT_MODEL = os.getenv("GIGACHAT_MODEL", "").strip()
PEXELS_API_KEY = os.getenv("PEXELS_API_KEY", "").strip()
PORT = int(os.getenv("PORT", "10000"))

GIGACHAT_OAUTH_URL = "https://ngw.devices.sberbank.ru:9443/api/v2/oauth"
GIGACHAT_API_BASE = "https://gigachat.devices.sberbank.ru/api/v1"
GIGACHAT_SSL = ssl.create_default_context()
GIGACHAT_SSL.check_hostname = False
GIGACHAT_SSL.verify_mode = ssl.CERT_NONE

PEXELS_API = "https://api.pexels.com/v1/search"
COMMONS_API = "https://commons.wikimedia.org/w/api.php"
OPENVERSE_API = "https://api.openverse.org/v1/images/"
WIKI_API = "https://{lang}.wikipedia.org/w/api.php"
CONTACT = os.getenv("CONTACT_URL") or os.getenv("RENDER_EXTERNAL_URL") or "https://github.com"
HTTP_HEADERS = {"User-Agent": "PresentationBot/%s (%s) python-aiohttp" % (VER, CONTACT)}

COUNTS = (3, 5, 7, 10, 12, 15)

# ======================= ТЕМЫ ОФОРМЛЕНИЯ =======================

TYPO_FIXES = {
    "удин": "ужин", "ужинн": "ужин", "завтракк": "завтрак", "обедд": "обед",
    "интелект": "интеллект", "искуственный": "искусственный", "искусствнный": "искусственный",
    "презинтация": "презентация", "приготвить": "приготовить",
    "расказать": "рассказать", "росказать": "рассказать",
    "касмас": "космос", "космас": "космос", "спотр": "спорт", "футболл": "футбол",
    "поликлинека": "поликлиника", "больнеца": "больница",
}

# ключ: (название, фон, панель, акцент, текст, приглушённый, шрифт заголовков)
THEMES = {
    "dark": ("🌙 Тёмная", "14161F", "222636", "4CC9F0", "F5F7FA", "B6BDCC", "Calibri"),
    "light": ("☀️ Светлая", "F7F8FA", "FFFFFF", "2563EB", "161A23", "4B5568", "Calibri"),
    "ocean": ("🌊 Морская", "062B3D", "0D3F57", "2ED3C6", "EEFAFB", "A9CFDB", "Calibri"),
    "sunset": ("🌇 Закат", "2A1233", "411E4A", "FF8A65", "FFF3EC", "DCC0D0", "Georgia"),
    "royal": ("👑 Royal", "15112B", "251E45", "E8C468", "F8F3E6", "C6BCD8", "Georgia"),
    "neon": ("💚 Неон", "0A0B12", "171A27", "39FF8E", "ECFFF4", "A3BFB1", "Calibri"),
    "paper": ("📜 Бумага", "F5EFE3", "FFFBF2", "A9461F", "2F261D", "6B5E4E", "Georgia"),
    "mono": ("⬛ Моно", "111111", "222222", "F2F2F2", "FAFAFA", "B5B5B5", "Calibri"),
    "nature": ("🌿 Природа", "F2F7EC", "FFFFFF", "4A7F28", "1F2B17", "505E44", "Georgia"),
    "med": ("💊 Медицина", "F1FAF8", "FFFFFF", "00877A", "12332E", "466059", "Calibri"),
    "food": ("🍳 Кулинария", "FFF7EE", "FFFFFF", "D35400", "3A2A20", "74604F", "Georgia"),
    "history": ("🏛 История", "2E211C", "43322A", "F2C14E", "FFF1D6", "D6C3A5", "Georgia"),
}

THEME_RULES = (
    ("med", ("медиц", "здоров", "врач", "больн", "лекар", "клиник", "пациент", "болезн", "health", "medic", "doctor")),
    ("food", ("еда", "кулинар", "рецепт", "приготов", "ужин", "обед", "завтрак", "блюд", "кофе", "cook", "food")),
    ("nature", ("природ", "эколог", "лес", "растен", "животн", "климат", "forest", "animal", "nature")),
    ("ocean", ("море", "моря", "океан", "подвод", "пляж", "путешеств", "туризм", "ocean", "travel")),
    ("history", ("истори", "древн", "войн", "импери", "средневек", "history", "empire")),
    ("royal", ("финанс", "деньг", "банк", "инвест", "эконом", "бизнес", "роскош", "finance", "business")),
    ("neon", ("игр", "кибер", "программ", "робот", "нейросет", "интеллект", "технолог", "компьютер", "game", "cyber", "tech")),
    ("sunset", ("искусств", "живопис", "театр", "кино", "музык", "мода", "art", "music", "fashion")),
    ("dark", ("космос", "планет", "вселенн", "галакт", "спорт", "авто", "space", "sport")),
)


def normalize_topic(text):
    text = re.sub(r"\s+", " ", (text or "").strip())
    return " ".join(TYPO_FIXES.get(w.lower().strip(".,!?;:"), w) for w in text.split(" "))


def auto_style(topic):
    words = re.findall(r"[a-zа-яё]+", (topic or "").lower())
    scores = {}
    for theme, keys in THEME_RULES:
        scores[theme] = sum(1 for w in words for k in keys
                            if (w == k if len(k) <= 3 else w.startswith(k)))
    best = max(scores, key=scores.get)
    if scores[best]:
        return best
    pool = ("dark", "light", "ocean", "sunset", "royal", "paper")
    return pool[zlib.crc32((topic or "").encode("utf-8")) % len(pool)]


# ======================= СЕССИИ И МЕНЮ =======================

class Session:
    def __init__(self):
        self.topic = ""
        self.source = ""
        self.count = 10
        self.lang = "ru"
        self.style = "auto"
        self.busy = False
        self.layout_shift = 0
        self.photo_round = 0
        self.content = None
        self.images = None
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
    name = THEMES[resolve_style(s)][0]
    return "🪄 Авто → " + name if s.style == "auto" else name


def settings_keyboard(s):
    def btn(selected, text, data):
        return InlineKeyboardButton(("✅ " if selected else "") + text, callback_data=data)

    rows = [[btn(s.count == n, str(n), "n:%d" % n) for n in part] for part in (COUNTS[:3], COUNTS[3:])]
    rows.append([btn(s.lang == "ru", "🇷🇺 Русский", "lang:ru"), btn(s.lang == "en", "🇬🇧 English", "lang:en")])
    rows.append([btn(s.style == "auto", "🪄 Авто", "style:auto")])
    keys = list(THEMES)
    for i in range(0, len(keys), 3):
        rows.append([btn(s.style == k, THEMES[k][0], "style:" + k) for k in keys[i:i + 3]])
    if len(s.history) > 1:
        rows.append([InlineKeyboardButton("🕘 " + h[:14], callback_data="hist:%d" % i)
                     for i, h in list(enumerate(s.history))[-3:]])
    rows.append([InlineKeyboardButton("🚀 Создать презентацию", callback_data="go")])
    return InlineKeyboardMarkup(rows)


def settings_text(s):
    extra = "\n📄 Текст-основа: %d символов" % len(s.source) if s.source else ""
    return ("📌 Тема: %s%s\n\n🔢 Слайдов: %d\n🎨 Оформление: %s\n\nНастройте и нажмите «Создать»."
            % (s.topic, extra, s.count, style_label(s)))


async def refresh(q, s):
    try:
        await q.edit_message_text(settings_text(s), reply_markup=settings_keyboard(s))
    except Exception:
        pass


# ======================= GIGACHAT =======================

_token = {"value": "", "expires": 0.0}
_models = {"list": [], "time": 0.0}
# У физлиц GigaChat работает в один поток, поэтому запросы идут по очереди
_giga_lock = asyncio.Lock()


class GigaError(RuntimeError):
    pass


def _auth_key():
    key = GIGACHAT_AUTH_KEY.strip()
    if key.lower().startswith("basic "):
        key = key[6:].strip()
    if ":" in key:
        key = base64.b64encode(key.encode()).decode()
    return key


async def get_token(force=False):
    if not force and _token["value"] and time.time() < _token["expires"]:
        return _token["value"]
    headers = {"Authorization": "Basic " + _auth_key(), "RqUID": str(uuid.uuid4()),
               "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"}
    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=25)) as sess:
        async with sess.post(GIGACHAT_OAUTH_URL, data={"scope": GIGACHAT_SCOPE},
                             headers=headers, ssl=GIGACHAT_SSL) as r:
            body = await r.text()
            if r.status != 200:
                raise GigaError("авторизация %d: %s" % (r.status, body[:150]))
    data = json.loads(body)
    if not data.get("access_token"):
        raise GigaError("в ответе нет access_token")
    _token["value"] = data["access_token"]
    exp = data.get("expires_at")
    _token["expires"] = float(exp) / 1000.0 - 60 if exp else time.time() + 1500
    return _token["value"]


async def get_models(token):
    if _models["list"] and time.time() - _models["time"] < 3600:
        return _models["list"]
    try:
        async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=15)) as sess:
            async with sess.get(GIGACHAT_API_BASE + "/models", ssl=GIGACHAT_SSL,
                                headers={"Authorization": "Bearer " + token}) as r:
                if r.status != 200:
                    return []
                data = await r.json(content_type=None)
        ids = [str(m["id"]) for m in data.get("data", []) if m.get("id") and "embed" not in str(m["id"]).lower()]
        _models["list"], _models["time"] = ids, time.time()
        return ids
    except Exception:
        return []


def model_order(available):
    """Сначала сильные модели: они пишут заметно лучше, чем базовая."""
    wanted = [GIGACHAT_MODEL, "GigaChat-2-Max", "GigaChat-2-Pro", "GigaChat-2", "GigaChat"]
    wanted = [m for m in dict.fromkeys(wanted) if m]
    if not available:
        return wanted
    return [m for m in wanted if m in available] or [m for m in available if "preview" not in m.lower()]


async def ask_gigachat(prompt, max_tokens=4000, temperature=0.5):
    async with _giga_lock:
        token = await get_token()
        last = "нет доступных моделей"
        for model in model_order(await get_models(token)):
            payload = {"model": model, "temperature": temperature, "max_tokens": max_tokens, "messages": [
                {"role": "system", "content": "Ты опытный автор презентаций. Пишешь конкретно, без воды и выдуманных "
                                              "цифр. Отвечаешь только валидным JSON."},
                {"role": "user", "content": prompt}]}
            for attempt in range(3):
                try:
                    async with aiohttp.ClientSession(timeout=aiohttp.ClientTimeout(total=150)) as sess:
                        async with sess.post(GIGACHAT_API_BASE + "/chat/completions", json=payload, ssl=GIGACHAT_SSL,
                                             headers={"Authorization": "Bearer " + token}) as r:
                            status, body = r.status, await r.text()
                    if status == 200:
                        choices = json.loads(body).get("choices") or []
                        choice = choices[0] if choices else {}
                        if choice.get("finish_reason") == "blacklist":
                            raise GigaError("GigaChat отказался отвечать на эту тему. Переформулируйте запрос.")
                        text = (choice.get("message") or {}).get("content", "")
                        if text:
                            return text, model
                        last = model + ": пустой ответ"
                    elif status == 401:
                        token = await get_token(force=True)
                        last = model + ": 401"
                    elif status == 429:
                        last = model + ": слишком много запросов"
                        await asyncio.sleep(3 * (attempt + 1))
                    else:
                        last = "%s: %d %s" % (model, status, body[:100])
                        if status < 500:
                            break  # модель недоступна на тарифе - пробуем следующую
                except GigaError:
                    raise
                except asyncio.TimeoutError:
                    last = model + ": таймаут"
                    break
                except Exception as e:
                    last = "%s: %s" % (model, str(e)[:120])
                    await asyncio.sleep(1)
        raise GigaError("GigaChat не ответил: " + last)


def parse_json(text):
    """Достаёт JSON из ответа и чинит типичные ошибки модели."""
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ValueError("в ответе нет JSON")
    raw = text[start:end + 1]
    variants = [raw, re.sub(r",\s*([}\]])", r"\1", raw)]
    variants.append(re.sub(r'([}\]"])(\s*\n\s*)([{"\[])', r"\1,\2\3", variants[-1]))
    for v in variants:
        try:
            return json.loads(v, strict=False)
        except json.JSONDecodeError:
            continue
    raise ValueError("повреждённый JSON")


async def ask_json(prompt, check, max_tokens=4000):
    error = None
    for attempt in range(3):
        text, model = await ask_gigachat(prompt, max_tokens, 0.55 - attempt * 0.2)
        try:
            data = parse_json(text)
            if check(data):
                return data, model
            error = "в ответе не хватает данных"
        except ValueError as e:
            error = str(e)
        log.warning("GigaChat, попытка %d: %s", attempt + 1, error)
    raise GigaError("GigaChat вернул неподходящий ответ (%s). Нажмите «Повторить»." % error)


PLAN_PROMPT = """Составь план презентации.
Запрос пользователя: «{topic}»
Язык всех текстов: {lang}.
{source}
Нужно РОВНО {n} содержательных слайдов с логикой: введение в тему -> главное по существу -> примеры и применение -> итог.
Заголовки не повторяются и не похожи друг на друга.

Поля "image" - запрос для поиска фотографии НА АНГЛИЙСКОМ, 1-3 слова: только то, что можно увидеть на фото
и что прямо связано с темой (для темы о бургерах: "cheeseburger", "french fries", "vegetable salad").
Запрещены абстрактные слова: health, danger, risk, impact, conclusion, success, concept.
Запрещено искать болезни, пациентов, части тела и травмы: для слайдов о вреде и здоровье называй предметы темы.
Даже для слайдов с выводами называй предмет темы.
Поле "subject" - главный видимый предмет всей темы, 1-2 слова на английском (например "hamburger").

Ответ строго в JSON:
{{"title": "название презентации до 7 слов",
"subtitle": "поясняющая фраза до 12 слов",
"image": "english photo query for the whole topic",
"subject": "main visible object",
"slides": [{{"title": "заголовок до 6 слов", "focus": "о чём этот слайд, одно предложение", "image": "english photo query", "image_alt": "another simpler english query"}}],
"takeaways": ["три главных вывода, каждый до 10 слов"],
"conclusion": "заключительная мысль, 1-2 предложения"}}"""

SLIDES_PROMPT = """Напиши тексты для слайдов презентации «{title}» (запрос: «{topic}»).
Язык: {lang}.
{source}
Все слайды презентации (чтобы не повторяться): {all_titles}

Напиши ТОЛЬКО эти слайды, по порядку:
{tasks}

Требования:
- bullets: ровно 4 пункта, каждый 8-16 слов, законченная мысль с конкретикой: факт, пример, причина или совет.
- Запрещены пустые фразы вроде «играет важную роль», «имеет большое значение», «стоит отметить».
- Не выдумывай цифры, даты и цитаты. Если не уверен в числе - пиши без него.
- lead: одно предложение до 18 слов.
- fact: один интересный проверяемый факт или практический совет до 18 слов.
- notes: 3-4 предложения, что сказать докладчику.

Ответ строго в JSON:
{{"slides": [{{"lead": "...", "bullets": ["...", "...", "...", "..."], "fact": "...", "notes": "..."}}]}}"""


def clean(value):
    text = re.sub(r"\*\*|__|`|́|̀", "", str(value or ""))
    return re.sub(r"\s+", " ", text).strip(" -•▸·—–")


def clamp(value, limit):
    """Укорачивает слишком длинный текст по границе предложения или слова."""
    text = clean(value)
    if len(text) <= limit:
        return text
    cut = text[:limit]
    dot = max(cut.rfind(". "), cut.rfind("! "), cut.rfind("? "))
    if dot > limit * 0.5:
        return cut[:dot + 1]
    return cut[:cut.rfind(" ")].rstrip(",.;:—- ") + "…"


def content_slide_count(total):
    """total = титульный + (план) + содержательные + финальный."""
    return total - 3 if total >= 7 else total - 2


async def generate_content(s, progress):
    lang = "русский" if s.lang == "ru" else "английский"
    source = ("Опирайся строго на этот материал пользователя:\n\"\"\"\n%s\n\"\"\"" % s.source) if s.source else ""
    n = content_slide_count(s.count)

    def plan_ok(d):
        sl = d.get("slides")
        return isinstance(sl, list) and len(sl) >= n and all(isinstance(x, dict) and x.get("title") for x in sl[:n])

    plan, model = await ask_json(PLAN_PROMPT.format(topic=s.topic, lang=lang, source=source, n=n), plan_ok)
    outline = plan["slides"][:n]
    titles = "; ".join(clean(x["title"]) for x in outline)
    slides = []
    # Пишем по 3 слайда за запрос: ответ не обрезается и тексты получаются подробнее
    for start in range(0, n, 3):
        part = outline[start:start + 3]
        await progress("✍️ GigaChat пишет слайды %d–%d из %d…" % (start + 1, start + len(part), n))
        tasks = "\n".join("%d. %s - %s" % (i + 1, clean(x["title"]), clean(x.get("focus"))) for i, x in enumerate(part))

        def part_ok(d, size=len(part)):
            sl = d.get("slides")
            return (isinstance(sl, list) and len(sl) >= size and
                    all(isinstance(x, dict) and isinstance(x.get("bullets"), list)
                        and sum(1 for b in x["bullets"] if clean(b)) >= 2 for x in sl[:size]))

        data, model = await ask_json(SLIDES_PROMPT.format(
            title=clean(plan.get("title")) or s.topic, topic=s.topic, lang=lang, source=source,
            all_titles=titles, tasks=tasks), part_ok)
        for meta, body in zip(part, data["slides"]):
            slides.append({
                "title": clamp(meta["title"], 60),
                "lead": clamp(body.get("lead"), 140),
                "bullets": [clamp(b, 135) for b in body["bullets"] if clean(b)][:4],
                "fact": clamp(body.get("fact"), 140),
                "notes": clean(body.get("notes")),
                "image": clean(meta.get("image")),
                "image_alt": clean(meta.get("image_alt")),
            })
    takeaways = plan.get("takeaways") if isinstance(plan.get("takeaways"), list) else []
    return {
        "title": clamp(plan.get("title") or s.topic, 70),
        "subtitle": clamp(plan.get("subtitle"), 110),
        "image": clean(plan.get("image")),
        "subject": clean(plan.get("subject")),
        "slides": slides,
        "takeaways": [clamp(t, 90) for t in takeaways if clean(t)][:3],
        "conclusion": clamp(plan.get("conclusion"), 220),
        "lang": s.lang,
        "topic": s.topic,
        "agenda": s.count >= 7,
        "model": model,
    }


# ======================= ПОИСК ФОТО =======================

BAD_WORDS = re.compile(r"\b(logo|icon|map|diagram|chart|graph|flag|coat of arms|poster|screenshot|scheme|"
                       r"schema|stamp|certificate|document|page|nude|naked)\b", re.I)


# слова, по которым нельзя судить о содержимом фото
VAGUE = set("""the and for with from into photo image picture health healthy unhealthy danger dangerous risk
effect effects impact influence negative positive conclusion summary concept idea benefit benefits harm
problem high low modern new old good bad control quality choice option options alternative alternatives
increase reduce disease sign warning main person people human body life day""".split())
# такие снимки берём, только если их прямо просили
UNWANTED = ("portrait", "painting", "drawing", "illustration", "engraving", "premiere", "construction")


def keywords(query):
    return [w for w in re.findall(r"[a-zа-яё]{3,}", query.lower()) if w not in VAGUE]


def has_word(word, text):
    if len(word) > 3 and word.endswith("s"):
        word = word[:-1]
    if len(word) >= 5:
        return word in text  # "burger" найдётся и в "hamburgers"
    return re.search(r"\b%s(s|es)?\b" % re.escape(word), text) is not None


def relevance(query, about):
    """Сколько слов запроса есть в названии, тегах или категориях фото. 0 = не по теме."""
    words, query, about = keywords(query), query.lower(), about.lower().replace("_", " ")
    if not words or any(u in about and u not in query for u in UNWANTED):
        return 0
    hits = sum(1 for w in words if has_word(w, about))
    return hits if hits >= (2 if len(words) >= 3 else 1) else 0


# недопустимое содержимое: проверяются запрос, название, категории, теги и описание фото
BLOCKED = re.compile(
    r"nude|nudity|naked|topless|genital|penis|breast|erotic|porn|sexual|patholog|disease|disorder|syndrome|"
    r"patient|symptom|lesion|tumou?r|cancer|wound|injur|surgery|autopsy|corpse|cadaver|dead bod|death|"
    r"deformi|edema|oedema|beri.?beri|leprosy|smallpox|rash|ulcer|obes|overweight|anatom|medical photograph|"
    r"war crime|holocaust|execution|massacre|victim", re.I)


def is_colour(img):
    """False для чёрно-белых снимков и сканов старых книг."""
    s = img.convert("RGB").resize((64, 64)).convert("HSV").getchannel("S").tobytes()
    return sum(1 for v in s if v > 40) / len(s) > 0.08


async def get_json(sess, url, params, headers=None):
    for attempt in range(2):
        try:
            async with sess.get(url, params=params, headers=headers) as r:
                if r.status == 200:
                    return await r.json(content_type=None)
                log.info("поиск фото: %s ответил %d", url.split("/")[2], r.status)
                if r.status != 429 or attempt:
                    return {}
            await asyncio.sleep(2)
        except Exception as e:
            log.info("поиск фото: %s: %s", url.split("/")[2], type(e).__name__)
            return {}
    return {}


def candidate(url, title, credit, width=0, height=0, about=None):
    text = ("%s %s" % (title, about or "")).replace("_", " ")
    if not url or BAD_WORDS.search(title.replace("_", " ")) or BLOCKED.search(text):
        return None
    if width and height and (width < 700 or height < 450 or not 0.65 <= width / height <= 2.6):
        return None
    return {"url": url, "credit": credit, "about": about}


def only_relevant(query, found):
    """Отсеивает лишнее, лучшие совпадения ставит первыми. Pexels (about=None) ищет точно сам."""
    scored = [(1 if c["about"] is None else relevance(query, c["about"]), c) for c in found if c]
    return [c for score, c in sorted(scored, key=lambda x: -x[0]) if score]


async def search_pexels(sess, query):
    if not PEXELS_API_KEY:
        return []
    data = await get_json(sess, PEXELS_API, {"query": query, "per_page": "15", "orientation": "landscape"},
                          {"Authorization": PEXELS_API_KEY})
    out = []
    for p in data.get("photos") or []:
        src = p.get("src") or {}
        out.append(candidate(src.get("large2x") or src.get("large"), str(p.get("alt") or ""),
                             "%s / Pexels, %s" % (p.get("photographer", ""), p.get("url", ""))))
    return only_relevant(query, out)


async def search_commons(sess, query):
    data = await get_json(sess, COMMONS_API, {
        "action": "query", "format": "json", "generator": "search", "gsrnamespace": "6",
        "gsrsearch": "filetype:bitmap " + query, "gsrlimit": "50",
        "prop": "imageinfo", "iiprop": "url|mime|size|extmetadata", "iiurlwidth": "1280"})
    pages = ((data.get("query") or {}).get("pages") or {}).values()
    out = []
    for page in sorted(pages, key=lambda p: p.get("index", 99)):
        info = (page.get("imageinfo") or [{}])[0]
        if info.get("mime") != "image/jpeg":
            continue
        meta = info.get("extmetadata") or {}
        author = re.sub(r"<[^>]+>", "", str((meta.get("Artist") or {}).get("value", ""))).strip()[:80]
        lic = (meta.get("LicenseShortName") or {}).get("value", "")
        description = str((meta.get("ImageDescription") or {}).get("value", ""))
        if BLOCKED.search(description):
            continue
        out.append(candidate(info.get("thumburl") or info.get("url"), page.get("title", ""),
                             "%s, %s, %s" % (author or "Wikimedia Commons", lic, info.get("descriptionurl", "")),
                             info.get("width", 0), info.get("height", 0),
                             about="%s | %s" % (page.get("title", ""), (meta.get("Categories") or {}).get("value", ""))))
    return only_relevant(query, out)


async def search_openverse(sess, query):
    data = await get_json(sess, OPENVERSE_API, {"q": query, "page_size": "20", "mature": "false"})
    out = []
    for x in data.get("results") or []:
        credit = "%s, CC %s, %s" % (x.get("creator") or "Openverse", str(x.get("license", "")).upper(),
                                    x.get("foreign_landing_url", ""))
        tags = " | ".join(str(tag.get("name", "")) for tag in x.get("tags") or [])
        out.append(candidate(x.get("url"), str(x.get("title", "")), credit,
                             x.get("width") or 0, x.get("height") or 0,
                             about="%s | %s" % (x.get("title", ""), tags)))
    return only_relevant(query, out)


async def search_wikipedia(sess, query):
    """Главные картинки статей - последний запасной источник."""
    lang = "ru" if re.search(r"[а-яё]", query, re.I) else "en"
    data = await get_json(sess, WIKI_API.format(lang=lang), {
        "action": "query", "format": "json", "generator": "search", "gsrsearch": query, "gsrlimit": "6",
        "prop": "pageimages", "piprop": "thumbnail|name", "pithumbsize": "1280"})
    pages = ((data.get("query") or {}).get("pages") or {}).values()
    out = []
    for page in sorted(pages, key=lambda p: p.get("index", 99)):
        url = (page.get("thumbnail") or {}).get("source", "")
        if ".svg" in url.lower():
            continue
        out.append(candidate(url, page.get("pageimage", ""), "Wikipedia: " + page.get("title", ""),
                             about="%s | %s" % (page.get("title", ""), page.get("pageimage", ""))))
    return only_relevant(query, out)


def normalize_photo(raw):
    img = Image.open(io.BytesIO(raw))
    if img.width * img.height > 30_000_000:
        return None
    img = ImageOps.exif_transpose(img).convert("RGB")
    if img.width < 500 or img.height < 320:
        return None
    if not is_colour(img):
        return None
    img.thumbnail((1600, 1600), Image.LANCZOS)
    out = io.BytesIO()
    img.save(out, "JPEG", quality=86)
    return out.getvalue()


def fingerprint(data):
    small = Image.open(io.BytesIO(data)).convert("L").resize((8, 8))
    pixels = small.tobytes()
    mean = sum(pixels) / 64
    return "".join("1" if p > mean else "0" for p in pixels)


async def download(sess, url):
    try:
        async with sess.get(url) as r:
            if r.status != 200 or int(r.headers.get("content-length") or 0) > 15_000_000:
                return None
            raw = await r.read()
        return await asyncio.to_thread(normalize_photo, raw)
    except Exception as e:
        log.info("фото не скачалось: %s", type(e).__name__)
        return None


class PhotoFinder:
    """Подбирает разные фото: сначала по теме слайда, затем всё более общими запросами."""

    def __init__(self, sess, skip=0):
        self.sess = sess
        self.skip = skip  # для кнопки «Другие фото»
        self.cache = {}
        self.used_urls = set()
        self.used_prints = set()
        self.limit = asyncio.Semaphore(3)

    async def search(self, source, query):
        key = (source.__name__, query.lower())
        if key not in self.cache:
            async with self.limit:
                self.cache[key] = await source(self.sess, query)
        return self.cache[key]

    async def find(self, queries, deadline):
        queries = [q for q in dict.fromkeys(clean(q) for q in queries) if q and not BLOCKED.search(q)]
        for query in queries:
            for source in (search_pexels, search_commons, search_openverse, search_wikipedia):
                if time.monotonic() > deadline:
                    return None
                found = await self.search(source, query)
                if self.skip and found:
                    shift = self.skip * 3 % len(found)
                    found = found[shift:] + found[:shift]
                tries = 0
                for c in found:
                    if c["url"] in self.used_urls:
                        continue
                    self.used_urls.add(c["url"])
                    async with self.limit:
                        data = await download(self.sess, c["url"])
                    tries += 1
                    if data:
                        mark = fingerprint(data)
                        if mark not in self.used_prints:
                            self.used_prints.add(mark)
                            return {"data": data, "credit": c["credit"]}
                    if tries >= 4 or time.monotonic() > deadline:
                        break
        return None


async def collect_images(content, topic, skip=0):
    """Порядок: обложка, затем по одному фото на каждый содержательный слайд, план и финал."""
    # если по запросу слайда ничего подходящего нет, берём другое фото главного предмета темы
    general = [content.get("image") or topic, content.get("subject") or topic]
    jobs = [general]
    jobs += [[sl["image"], sl["image_alt"]] + general[::-1] for sl in content["slides"]]
    jobs += [general, general]  # план и финальный слайд
    deadline = time.monotonic() + 100
    timeout = aiohttp.ClientTimeout(total=15, connect=6)
    async with aiohttp.ClientSession(timeout=timeout, headers=HTTP_HEADERS) as sess:
        finder = PhotoFinder(sess, skip)
        results = await asyncio.gather(*[finder.find(q, deadline) for q in jobs], return_exceptions=True)
    return [r if isinstance(r, dict) else None for r in results]


# ======================= КАРТИНКИ ДЛЯ СЛАЙДОВ =======================

def rgb(hex_color):
    return tuple(int(hex_color[i:i + 2], 16) for i in (0, 2, 4))


def placeholder(theme, seed):
    """Запасной фон, если интернет-поиск не дал ничего: слайд всё равно не будет пустым."""
    _, bg, panel, accent = THEMES[theme][:4]
    rnd = random.Random(seed)
    img = Image.new("RGB", (800, 600), rgb(panel))
    draw = ImageDraw.Draw(img)
    for _ in range(7):
        x, y, r = rnd.randint(0, 800), rnd.randint(0, 600), rnd.randint(90, 260)
        t = rnd.uniform(0.25, 0.75)
        color = tuple(int(a * t + b * (1 - t)) for a, b in zip(rgb(accent), rgb(bg)))
        draw.ellipse((x - r, y - r, x + r, y + r), fill=color)
    img = img.filter(ImageFilter.GaussianBlur(45))
    out = io.BytesIO()
    img.save(out, "JPEG", quality=85)
    return out.getvalue()


def alpha_ramp(points, length):
    """Градиент прозрачности по точкам [(позиция 0..1, непрозрачность 0..1), ...]."""
    values = []
    for i in range(length):
        t = i / max(length - 1, 1)
        for (p0, a0), (p1, a1) in zip(points, points[1:]):
            if p0 <= t <= p1:
                values.append(int(255 * (a0 + (a1 - a0) * (t - p0) / max(p1 - p0, 1e-6))))
                break
        else:
            values.append(int(255 * points[-1][1]))
    return bytes(values)


def crop_photo(data, width_in, height_in, shade=None, color=None, vertical=False):
    """Обрезает фото точно под рамку и при необходимости накладывает затемнение цветом фона."""
    px = min(1600, int(width_in * 130))
    size = (px, max(1, int(px * height_in / width_in)))
    img = ImageOps.fit(Image.open(io.BytesIO(data)).convert("RGB"), size, Image.LANCZOS, centering=(0.5, 0.4))
    if shade:
        length = size[1] if vertical else size[0]
        ramp = Image.frombytes("L", (1, length) if vertical else (length, 1), alpha_ramp(shade, length))
        img.paste(Image.new("RGB", size, rgb(color)), (0, 0), ramp.resize(size))
    out = io.BytesIO()
    img.save(out, "JPEG", quality=82, optimize=True)
    out.seek(0)
    return out


# ======================= ВЁРСТКА PPTX =======================

def line_count(text, width_in, size, bold=False):
    per_line = max(4, int(width_in * 72 / (size * (0.62 if bold else 0.58))))
    lines, used = 1, 0
    for word in str(text).split():
        need = len(word) + (1 if used else 0)
        if used + need <= per_line:
            used += need
        else:
            lines += 1 + (len(word) - 1) // per_line
            used = len(word) % per_line or per_line
    return lines


def fit_size(texts, width, height, biggest, smallest, bold=False, gap=0.0, spacing=1.2):
    """Самый крупный кегль, при котором весь текст помещается в рамку."""
    longest = max((len(w) for t in texts for w in str(t).split()), default=1)
    for size in range(biggest, smallest - 1, -1):
        total = sum(line_count(t, width, size, bold) * size * spacing / 72 for t in texts)
        total += gap * max(len(texts) - 1, 0)
        if total <= height and longest * size * 0.6 / 72 <= width:
            return size
    return smallest


class Deck:
    def __init__(self, theme):
        _, self.bg, self.panel, self.accent, self.text, self.muted, self.head = THEMES[theme]
        self.theme = theme
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(13.333), Inches(7.5)

    def color(self, value):
        return RGBColor.from_string(value)

    def new_slide(self):
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = self.color(self.bg)
        return slide

    def box(self, slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE):
        sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            sp.adjustments[0] = min(0.5, 0.12 / min(w, h))
        sp.fill.solid()
        sp.fill.fore_color.rgb = self.color(fill)
        sp.line.fill.background()
        sp.shadow.inherit = False
        return sp

    def write(self, slide, x, y, w, h, items, size, color=None, bold=False, font="Calibri",
              align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, bullet=None, gap=0, spacing=1.0):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.auto_size = None
        tf.vertical_anchor = anchor
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment, p.line_spacing, p.space_after = align, spacing, Pt(gap)
            runs = ([(bullet, self.accent, True)] if bullet else []) + [(item, color or self.text, bold)]
            for text, col, b in runs:
                run = p.add_run()
                run.text = text
                f = run.font
                f.size, f.bold, f.name, f.color.rgb = Pt(size), b, font, self.color(col)
        return tb

    def heading(self, slide, x, y, w, h, text, biggest=38, smallest=22, color=None,
                align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.BOTTOM):
        size = fit_size([text], w, h, biggest, smallest, bold=True, spacing=1.15)
        self.write(slide, x, y, w, h, [text], size, color, True, self.head, align, anchor)

    def photo(self, slide, image, x, y, w, h, **shade):
        slide.shapes.add_picture(crop_photo(image["data"], w, h, **shade),
                                 Inches(x), Inches(y), Inches(w), Inches(h))

    def paragraph(self, slide, x, y, w, h, text, biggest, smallest, **kw):
        if text:
            size = fit_size([text], w, h, biggest, smallest, kw.get("bold", False))
            self.write(slide, x, y, w, h, [text], size, **kw)

    def bullets(self, slide, x, y, w, h, items, biggest=20, smallest=13):
        size = fit_size(["▪  " + t for t in items], w, h, biggest, smallest, gap=0.14)
        self.write(slide, x, y, w, h, items, size, bullet="▪  ", gap=10)

    def fact(self, slide, x, y, w, h, text):
        if not text:
            return
        self.box(slide, x, y, w, h, self.panel, MSO_SHAPE.ROUNDED_RECTANGLE)
        self.box(slide, x, y + 0.12, 0.07, h - 0.24, self.accent)
        self.paragraph(slide, x + 0.3, y + 0.07, w - 0.45, h - 0.14, text, 15, 11, anchor=MSO_ANCHOR.MIDDLE)

    def number(self, slide, n, x=12.35):
        self.write(slide, x, 7.19, 0.6, 0.22, [str(n)], 11, self.muted, align=PP_ALIGN.RIGHT)

    def notes(self, slide, text, image):
        parts = [text] if text else []
        if image.get("credit"):
            parts.append("Фото: " + image["credit"])
        slide.notes_slide.notes_text_frame.text = "\n\n".join(parts)

    # ---- макеты ----
    def cover(self, content, image):
        s = self.new_slide()
        self.photo(s, image, 0, 0, 13.333, 7.5, color=self.bg,
                   shade=[(0, 0.93), (0.48, 0.91), (0.66, 0.72), (1, 0.12)])
        self.heading(s, 0.85, 1.0, 7.3, 3.1, content["title"], 54, 30)
        self.box(s, 0.85, 4.35, 1.6, 0.09, self.accent)
        self.paragraph(s, 0.85, 4.7, 7.0, 1.3, content["subtitle"], 23, 15, color=self.muted)
        self.write(s, 0.85, 6.75, 4, 0.3, [datetime.now().strftime("%d.%m.%Y")], 12, self.muted)
        self.notes(s, "", image)

    def agenda(self, content, image, num):
        s = self.new_slide()
        self.photo(s, image, 0, 0, 4.6, 7.5)
        title = "План" if content["lang"] == "ru" else "Agenda"
        self.heading(s, 5.3, 0.35, 7.3, 0.85, title, 38)
        self.box(s, 5.3, 1.36, 1.2, 0.08, self.accent)
        titles = [sl["title"] for sl in content["slides"]]
        step = min(0.8, 5.4 / len(titles))
        size = min(fit_size([t], 6.5, step - 0.04, 20, 11) for t in titles)
        for i, t in enumerate(titles):
            y = 1.7 + i * step
            self.write(s, 5.3, y, 0.65, step - 0.04, ["%02d" % (i + 1)], size, self.accent, True,
                       anchor=MSO_ANCHOR.MIDDLE)
            self.write(s, 6.1, y, 6.5, step - 0.04, [t], size, anchor=MSO_ANCHOR.MIDDLE)
        self.number(s, num)
        self.notes(s, "", image)

    def side(self, item, image, num, left):
        s = self.new_slide()
        img_x, x = (0, 6.35) if left else (7.65, 0.65)
        self.photo(s, image, img_x, 0, 5.683, 7.5)
        w = 6.35
        self.heading(s, x, 0.35, w, 1.35, item["title"], 36)
        self.box(s, x, 1.87, 1.2, 0.08, self.accent)
        self.paragraph(s, x, 2.15, w, 0.75, item["lead"], 18, 13, color=self.muted)
        bottom = 5.95 if item["fact"] else 6.95
        self.bullets(s, x, 3.05, w, bottom - 3.2, item["bullets"])
        self.fact(s, x, 6.1, w, 0.9, item["fact"])
        self.number(s, num, x + w - 0.6)
        self.notes(s, item["notes"], image)

    def grid(self, item, image, num):
        s = self.new_slide()
        self.heading(s, 0.65, 0.3, 7.2, 1.3, item["title"], 36)
        self.box(s, 0.65, 1.76, 1.2, 0.08, self.accent)
        self.paragraph(s, 0.65, 2.02, 7.2, 0.8, item["lead"], 18, 13, color=self.muted)
        self.photo(s, image, 8.25, 0.35, 4.43, 2.55)
        bullets = item["bullets"]
        w, h = 5.915, 1.5
        size = min(fit_size([b], w - 1.15, h - 0.24, 18, 12) for b in bullets)
        for i, b in enumerate(bullets):
            x, y = 0.65 + (i % 2) * (w + 0.2), 3.15 + (i // 2) * (h + 0.18)
            width = 12.03 if i == len(bullets) - 1 and i % 2 == 0 else w
            self.box(s, x, y, width, h, self.panel, MSO_SHAPE.ROUNDED_RECTANGLE)
            self.write(s, x + 0.22, y, 0.6, h, ["%02d" % (i + 1)], 20, self.accent, True, anchor=MSO_ANCHOR.MIDDLE)
            self.write(s, x + 0.95, y + 0.1, width - 1.15, h - 0.2, [b], size, anchor=MSO_ANCHOR.MIDDLE)
        self.fact(s, 0.65, 6.5, 12.03, 0.62, item["fact"])
        self.number(s, num)
        self.notes(s, item["notes"], image)

    def band(self, item, image, num):
        s = self.new_slide()
        self.photo(s, image, 0, 0, 13.333, 3.15, color=self.bg, vertical=True,
                   shade=[(0, 0.05), (0.35, 0.25), (0.68, 0.88), (1, 1.0)])
        self.heading(s, 0.65, 2.05, 12.0, 0.95, item["title"], 38)
        self.paragraph(s, 0.65, 3.15, 12.0, 0.62, item["lead"], 18, 13, color=self.muted)
        bullets = item["bullets"]
        w = (12.03 - 0.2 * (len(bullets) - 1)) / len(bullets)
        size = min(fit_size([b], w - 0.36, 1.65, 18, 11) for b in bullets)
        for i, b in enumerate(bullets):
            x = 0.65 + i * (w + 0.2)
            self.box(s, x, 3.95, w, 2.35, self.panel, MSO_SHAPE.ROUNDED_RECTANGLE)
            self.box(s, x + 0.18, 4.14, 0.5, 0.07, self.accent)
            self.write(s, x + 0.18, 4.45, w - 0.36, 1.7, [b], size)
        self.fact(s, 0.65, 6.48, 12.03, 0.64, item["fact"])
        self.number(s, num)
        self.notes(s, item["notes"], image)

    def final(self, content, image, num):
        s = self.new_slide()
        self.photo(s, image, 0, 0, 13.333, 7.5, color=self.bg, shade=[(0, 0.86), (1, 0.86)])
        thanks = "Спасибо за внимание!" if content["lang"] == "ru" else "Thank you!"
        self.heading(s, 0.9, 0.45, 11.5, 1.1, thanks, 46, align=PP_ALIGN.CENTER)
        self.box(s, 5.9, 1.75, 1.53, 0.09, self.accent)
        self.paragraph(s, 1.4, 2.1, 10.5, 1.45, content["conclusion"], 22, 15,
                       align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        items = content["takeaways"]
        if items:
            w = 3.8
            start = (13.333 - len(items) * w - (len(items) - 1) * 0.25) / 2
            size = min(fit_size([t], w - 0.4, 1.35, 18, 12) for t in items)
            for i, t in enumerate(items):
                x = start + i * (w + 0.25)
                self.box(s, x, 4.0, w, 2.25, self.panel, MSO_SHAPE.ROUNDED_RECTANGLE)
                self.write(s, x, 4.18, w, 0.4, ["%02d" % (i + 1)], 20, self.accent, True, align=PP_ALIGN.CENTER)
                self.write(s, x + 0.2, 4.7, w - 0.4, 1.4, [t], size, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        self.number(s, num)
        self.notes(s, "", image)


def build_pptx(content, s):
    theme = resolve_style(s)
    deck = Deck(theme)
    seed = zlib.crc32(s.topic.encode("utf-8"))
    images = [img or {"data": placeholder(theme, seed + i), "credit": ""} for i, img in enumerate(s.images)]
    count = len(content["slides"])
    with_agenda = content["agenda"]
    deck.cover(content, images[0])
    num = 2
    if with_agenda:
        deck.agenda(content, images[count + 1], num)
        num += 1
    order = ("right", "grid", "left", "band")
    for i, item in enumerate(content["slides"]):
        kind = order[(i + s.layout_shift) % len(order)]
        image = images[i + 1]
        if kind == "grid":
            deck.grid(item, image, num)
        elif kind == "band":
            deck.band(item, image, num)
        else:
            deck.side(item, image, num, left=(kind == "left"))
        num += 1
    deck.final(content, images[count + 2], num)
    deck.prs.core_properties.title = content["title"]
    deck.prs.core_properties.author = "Presentation Bot v" + VER
    out = io.BytesIO()
    deck.prs.save(out)
    return out.getvalue()


# ======================= ГЕНЕРАЦИЯ И ОТПРАВКА =======================

def result_keyboard(s):
    rows, row = [], []
    for i in range(len(s.content["slides"])):
        row.append(InlineKeyboardButton("✏️ %d" % (i + 1), callback_data="edit:%d" % i))
        if len(row) == 4:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    rows.append([InlineKeyboardButton("🖼 Другие фото", callback_data="photos"),
                 InlineKeyboardButton("🎭 Другие макеты", callback_data="layout")])
    rows.append([InlineKeyboardButton("🎲 Другая тема", callback_data="rand"),
                 InlineKeyboardButton("🔄 Заново", callback_data="go")])
    return InlineKeyboardMarkup(rows)


def used_images(s):
    """Фото, которые реально попадут в файл (без плана, если слайдов мало)."""
    n = len(s.content["slides"])
    keep = [s.images[0]] + s.images[1:n + 1] + [s.images[n + 2]]
    if s.content["agenda"]:
        keep.append(s.images[n + 1])
    return keep


async def send_deck(context, chat_id, s, caption):
    data = await asyncio.to_thread(build_pptx, s.content, s)
    name = re.sub(r"[^\w\- ]+", "", s.content["topic"]).strip()[:40] or "presentation"
    await context.bot.send_document(
        chat_id=chat_id, document=InputFile(io.BytesIO(data), filename=name + ".pptx"),
        caption=caption[:1000], reply_markup=result_keyboard(s),
        read_timeout=120, write_timeout=120)


async def run_job(update, context, s, job):
    """job: new - всё заново, photos - новые фото, rebuild - только пересборка."""
    chat_id = update.effective_chat.id
    s.busy = True
    status = None
    started = time.monotonic()
    try:
        status = await context.bot.send_message(chat_id, "⏳ Начинаю…")

        async def progress(text):
            try:
                await status.edit_text(text)
            except Exception:
                pass

        if job == "new":
            await progress("🧠 GigaChat составляет план…")
            content = await generate_content(s, progress)
        else:
            content = s.content
        if job in ("new", "photos"):
            await progress("🖼 Ищу фото для каждого слайда…")
            s.photo_round = 0 if job == "new" else s.photo_round + 1
            images = await collect_images(content, s.topic, s.photo_round)
            s.content, s.images = content, images
        total = len(content["slides"]) + (3 if content["agenda"] else 2)
        await progress("📦 Собираю файл…")
        photos = used_images(s)
        found = sum(1 for x in photos if x)
        caption = "✅ Готово за %d с\n📄 Слайдов: %d\n🎨 %s\n🖼 Фото из интернета: %d из %d" % (
            time.monotonic() - started, total, THEMES[resolve_style(s)][0], found, len(photos))
        if found < len(photos):
            caption += " (на остальных абстрактный фон, попробуйте «Другие фото»)"
        caption += "\n🤖 %s\nАвторы фото указаны в заметках к слайдам." % content.get("model", "GigaChat")
        await send_deck(context, chat_id, s, caption)
        try:
            await status.delete()
        except Exception:
            pass
    except Exception as e:
        log.exception("ошибка генерации")
        message = "😔 Не получилось: " + (str(e) or type(e).__name__)[:300]
        keyboard = InlineKeyboardMarkup([[InlineKeyboardButton("🔄 Повторить", callback_data="go")]])
        try:
            if status:
                await status.edit_text(message, reply_markup=keyboard)
            else:
                await context.bot.send_message(chat_id, message, reply_markup=keyboard)
        except Exception:
            log.exception("не удалось сообщить об ошибке")
    finally:
        s.busy = False


# ======================= КОМАНДЫ =======================

async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    sessions.pop(update.effective_user.id, None)
    await update.message.reply_text(
        "Привет! Пришлите тему или длинный текст, и я сделаю презентацию .pptx с фото на каждом слайде.\n\n"
        "/help /status /content /cancel\n(версия %s)" % VER)


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📚 1. Напишите тему (или вставьте текст)\n2. Выберите число слайдов и оформление\n3. Нажмите «Создать»\n\n"
        "После файла можно менять заголовки, фото, макеты и тему.\n/status — проверить GigaChat\n"
        "/content — текст последней презентации")


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    m = await update.message.reply_text("🔑 Проверяю GigaChat…")
    try:
        models = model_order(await get_models(await get_token(force=True)))
        pexels = "подключён" if PEXELS_API_KEY else "не подключён (необязательно)"
        await m.edit_text("✅ GigaChat работает\n🤖 Порядок моделей: %s\n🖼 Pexels: %s" % (", ".join(models[:5]), pexels))
    except Exception as e:
        await m.edit_text("❌ GigaChat недоступен: " + str(e)[:300])


async def cmd_content(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    if not s.content:
        await update.message.reply_text("❌ Сначала создайте презентацию")
        return
    text = "📋 %s\n\n" % s.content["title"]
    for i, sl in enumerate(s.content["slides"], 1):
        text += "%d. %s\n%s\n\n" % (i, sl["title"], "\n".join("• " + b for b in sl["bullets"]))
    for i in range(0, len(text), 4000):
        await update.message.reply_text(text[i:i + 4000])


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    get_session(update.effective_user.id).editing_slide = None
    await update.message.reply_text("❌ Отменено")


async def on_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    s = get_session(update.effective_user.id)
    text = (update.message.text or "").strip()
    if not text:
        return
    if s.busy:
        await update.message.reply_text("⏳ Подождите, я ещё делаю предыдущую.")
        return
    if s.editing_slide is not None:
        index, s.editing_slide = s.editing_slide, None
        if s.content and index < len(s.content["slides"]):
            s.content["slides"][index]["title"] = clamp(text, 60)
            await run_job(update, context, s, "rebuild")
        return
    if len(text) > 220:
        s.source = text[:8000]
        s.topic = normalize_topic(text.split("\n")[0][:80]) or "Презентация по тексту"
    else:
        s.source, s.topic = "", normalize_topic(text)
    if s.topic in s.history:
        s.history.remove(s.topic)
    s.history = (s.history + [s.topic])[-5:]
    await update.message.reply_text(settings_text(s), reply_markup=settings_keyboard(s))


async def on_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    s = get_session(q.from_user.id)
    action, _, value = (q.data or "").partition(":")
    if s.busy:
        await q.answer("Уже работаю, подождите 🙂")
        return
    if action == "n" and value.isdigit() and int(value) in COUNTS:
        s.count = int(value)
    elif action == "lang" and value in ("ru", "en"):
        s.lang = value
    elif action == "style" and (value == "auto" or value in THEMES):
        s.style = value
    elif action == "hist" and value.isdigit() and int(value) < len(s.history):
        s.topic, s.source = s.history[int(value)], ""
    elif action == "go":
        if not s.topic:
            await q.answer("Сначала напишите тему")
            return
        s.busy = True  # сразу, чтобы двойное нажатие не запустило две генерации
        await q.answer()
        await run_job(update, context, s, "new")
        return
    elif action in ("photos", "layout", "rand", "edit"):
        if not s.content:
            await q.answer("Бот перезапускался — создайте презентацию заново", show_alert=True)
            return
        if action == "edit":
            await q.answer()
            if value.isdigit() and int(value) < len(s.content["slides"]):
                s.editing_slide = int(value)
                await q.message.reply_text("✏️ Пришлите новый заголовок слайда %d (или /cancel)" % (int(value) + 1))
            return
        if action == "layout":
            s.layout_shift += 1
        elif action == "rand":
            s.style = random.choice([k for k in THEMES if k != resolve_style(s)])
        s.busy = True
        await q.answer()
        await run_job(update, context, s, "photos" if action == "photos" else "rebuild")
        return
    await q.answer()
    await refresh(q, s)


# ======================= ЗАПУСК =======================

async def health(_request):
    return web.Response(text="OK")


async def main():
    log.info("v%s | token:%s key:%s pexels:%s", VER, bool(BOT_TOKEN), bool(GIGACHAT_AUTH_KEY), bool(PEXELS_API_KEY))
    if not BOT_TOKEN or not GIGACHAT_AUTH_KEY:
        log.error("Нужны BOT_TOKEN и GIGACHAT_AUTH_KEY")
        return
    # веб-сервер поднимаем первым: Render ждёт открытый порт
    site_app = web.Application()
    site_app.router.add_get("/", health)
    site_app.router.add_get("/health", health)
    runner = web.AppRunner(site_app)
    await runner.setup()
    await web.TCPSite(runner, "0.0.0.0", PORT).start()

    app = Application.builder().token(BOT_TOKEN).concurrent_updates(True).build()
    for name, handler in (("start", cmd_start), ("help", cmd_help), ("status", cmd_status),
                          ("content", cmd_content), ("cancel", cmd_cancel)):
        app.add_handler(CommandHandler(name, handler))
    app.add_handler(CallbackQueryHandler(on_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_message))
    await app.initialize()
    await app.start()
    await app.updater.start_polling(drop_pending_updates=True)
    log.info("Бот запущен, версия %s", VER)
    try:
        await asyncio.Event().wait()
    finally:
        await app.updater.stop()
        await app.stop()
        await app.shutdown()
        await runner.cleanup()


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        pass
