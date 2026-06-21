#!/usr/bin/env python3
"""
PrezBot — AI yordamida prezentatsiya yaratuvchi Telegram bot
Kerakli kutubxonalar:
  pip install "python-telegram-bot[all]" anthropic python-pptx pillow requests
"""

import os, json, re, io, logging, asyncio, textwrap
from pathlib import Path
from datetime import datetime

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ConversationHandler, filters, ContextTypes
)
import anthropic
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.dml import MSO_THEME_COLOR
import requests
from PIL import Image

# ── Sozlamalar ───────────────────────────────────────────────────────────────
BOT_TOKEN       = os.environ.get("BOT_TOKEN", "YOUR_BOT_TOKEN")
ANTHROPIC_KEY   = os.environ.get("ANTHROPIC_API_KEY", "YOUR_ANTHROPIC_KEY")
UNSPLASH_KEY    = os.environ.get("UNSPLASH_KEY", "")   # ixtiyoriy, bepul rasmlar uchun
OUTPUT_DIR      = Path("outputs")
OUTPUT_DIR.mkdir(exist_ok=True)

logging.basicConfig(level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger(__name__)

ai = anthropic.Anthropic(api_key=ANTHROPIC_KEY)

# ── Conversation holatlari ───────────────────────────────────────────────────
(ASK_LANG, ASK_NAME, ASK_TOPIC, ASK_SLIDES,
 ASK_THEME, ASK_FORMAT, GENERATING) = range(7)

# ── 20+ Tema ─────────────────────────────────────────────────────────────────
THEMES = {
    "1":  {"name": "🌙 Midnight Executive", "bg": "1E2761", "title": "CADCFC", "text": "FFFFFF", "accent": "F0C040", "dark": True},
    "2":  {"name": "🌿 Forest & Moss",      "bg": "2C5F2D", "title": "F5F5F5", "text": "E8F5E9", "accent": "97BC62", "dark": True},
    "3":  {"name": "🪸 Coral Energy",        "bg": "F96167", "title": "2F3C7E", "text": "2F3C7E", "accent": "F9E795", "dark": False},
    "4":  {"name": "🏺 Warm Terracotta",     "bg": "FFF8F0", "title": "B85042", "text": "4A3728", "accent": "A7BEAE", "dark": False},
    "5":  {"name": "🌊 Ocean Deep",          "bg": "021B2C", "title": "00B4D8", "text": "CAF0F8", "accent": "48CAE4", "dark": True},
    "6":  {"name": "⬛ Charcoal Minimal",    "bg": "36454F", "title": "F2F2F2", "text": "DDDDDD", "accent": "FF6B6B", "dark": True},
    "7":  {"name": "🩵 Teal Trust",          "bg": "FFFFFF", "title": "028090", "text": "1A1A2E", "accent": "02C39A", "dark": False},
    "8":  {"name": "🍇 Berry & Cream",       "bg": "ECE2D0", "title": "6D2E46", "text": "3D1A24", "accent": "A26769", "dark": False},
    "9":  {"name": "🌱 Sage Calm",           "bg": "F0F7F4", "title": "50808E", "text": "2D4A3E", "accent": "84B59F", "dark": False},
    "10": {"name": "🍒 Cherry Bold",         "bg": "990011", "title": "FCF6F5", "text": "FCF6F5", "accent": "FFD700", "dark": True},
    "11": {"name": "🌸 Sakura Pink",         "bg": "FFF0F5", "title": "C2185B", "text": "4A0028", "accent": "F48FB1", "dark": False},
    "12": {"name": "🌑 Pure Dark",           "bg": "0D0D0D", "title": "FFFFFF", "text": "CCCCCC", "accent": "6C63FF", "dark": True},
    "13": {"name": "☀️ Golden Hour",         "bg": "FFF9E6", "title": "E65100", "text": "3E2723", "accent": "FFB300", "dark": False},
    "14": {"name": "🫐 Blueberry Fresh",     "bg": "EEF2FF", "title": "3730A3", "text": "1E1B4B", "accent": "818CF8", "dark": False},
    "15": {"name": "🔴 Bold Red Modern",     "bg": "FAFAFA", "title": "B91C1C", "text": "1C1917", "accent": "EF4444", "dark": False},
    "16": {"name": "🟤 Coffee & Cream",      "bg": "FDF6EC", "title": "6B3A1F", "text": "3B1F0A", "accent": "C8956C", "dark": False},
    "17": {"name": "🌌 Galaxy Purple",       "bg": "0F0C29", "title": "C084FC", "text": "E9D5FF", "accent": "A855F7", "dark": True},
    "18": {"name": "🟢 Matrix Green",        "bg": "001100", "title": "00FF41", "text": "00CC33", "accent": "39FF14", "dark": True},
    "19": {"name": "🏔️ Arctic White",        "bg": "F8FBFF", "title": "1E3A5F", "text": "2C3E50", "accent": "3498DB", "dark": False},
    "20": {"name": "🔥 Lava Orange",         "bg": "1A0500", "title": "FF6B2B", "text": "FFD5B8", "accent": "FF4500", "dark": True},
    "21": {"name": "💎 Diamond Luxe",        "bg": "0A0A0A", "title": "D4AF37", "text": "F5F5F0", "accent": "C9A84C", "dark": True},
    "22": {"name": "🌈 Pastel Dream",        "bg": "FFF0FF", "title": "7C3AED", "text": "4C1D95", "accent": "EC4899", "dark": False},
}

LANGS = {"uz": "🇺🇿 O'zbekcha", "ru": "🇷🇺 Русский", "en": "🏴󠁧󠁢󠁥󠁮󠁧󠁿 English"}

TEXTS = {
    "uz": {
        "welcome": "👋 Salom! Men *PrezBot* — AI yordamida professional prezentatsiya yarataman.\n\n📌 Til tanlang:",
        "ask_name": "👤 O'qituvchi/muallif ismingizni kiriting:\n_(Masalan: Abdullayev Jasur)_",
        "ask_topic": "📝 Prezentatsiya mavzusini kiriting:\n_(Masalan: Sun'iy intellekt va kelajak)_",
        "ask_slides": "📊 Nechta slayd bo'lsin? *(5 dan 30 gacha)*\n_(Masalan: 12)_",
        "ask_theme": "🎨 Tema tanlang:",
        "ask_format": "📁 Format tanlang:",
        "generating": "⏳ AI prezentatsiya tayyorlamoqda...\n\n🔄 Slaydlar yaratilmoqda, iltimos kuting (1-3 daqiqa)...",
        "done_pptx": "✅ *Prezentatsiya tayyor!*\n\n📌 Mavzu: {topic}\n👤 Muallif: {author}\n🎨 Tema: {theme}\n📊 Slaydlar: {slides} ta",
        "done_pdf": "✅ *PDF tayyor!*\n\n📌 Mavzu: {topic}\n👤 Muallif: {author}",
        "invalid_slides": "❌ Iltimos 5 dan 30 gacha son kiriting!",
        "error": "❌ Xatolik yuz berdi: {err}\n\nQayta urinib ko'ring /start",
        "cancel": "❌ Bekor qilindi. Qayta boshlash: /start",
        "format_pptx": "📊 PowerPoint (.pptx)",
        "format_pdf": "📄 PDF",
        "format_both": "📦 Ikkalasi ham",
        "theme_page": "Sahifa {cur}/{total}",
        "next": "Keyingisi ➡️",
        "prev": "⬅️ Oldingi",
    },
    "ru": {
        "welcome": "👋 Привет! Я *PrezBot* — создаю профессиональные презентации с помощью ИИ.\n\n📌 Выберите язык:",
        "ask_name": "👤 Введите имя преподавателя/автора:\n_(Например: Иванов Алексей)_",
        "ask_topic": "📝 Введите тему презентации:\n_(Например: Искусственный интеллект и будущее)_",
        "ask_slides": "📊 Сколько слайдов? *(от 5 до 30)*\n_(Например: 12)_",
        "ask_theme": "🎨 Выберите тему оформления:",
        "ask_format": "📁 Выберите формат:",
        "generating": "⏳ ИИ готовит презентацию...\n\n🔄 Создаются слайды, пожалуйста подождите (1-3 мин)...",
        "done_pptx": "✅ *Презентация готова!*\n\n📌 Тема: {topic}\n👤 Автор: {author}\n🎨 Тема: {theme}\n📊 Слайдов: {slides}",
        "done_pdf": "✅ *PDF готов!*\n\n📌 Тема: {topic}\n👤 Автор: {author}",
        "invalid_slides": "❌ Введите число от 5 до 30!",
        "error": "❌ Произошла ошибка: {err}\n\nПопробуйте снова /start",
        "cancel": "❌ Отменено. Начать заново: /start",
        "format_pptx": "📊 PowerPoint (.pptx)",
        "format_pdf": "📄 PDF",
        "format_both": "📦 Оба формата",
        "theme_page": "Страница {cur}/{total}",
        "next": "Следующая ➡️",
        "prev": "⬅️ Предыдущая",
    },
    "en": {
        "welcome": "👋 Hello! I'm *PrezBot* — I create professional presentations using AI.\n\n📌 Choose language:",
        "ask_name": "👤 Enter teacher/author name:\n_(Example: John Smith)_",
        "ask_topic": "📝 Enter presentation topic:\n_(Example: Artificial Intelligence and the Future)_",
        "ask_slides": "📊 How many slides? *(5 to 30)*\n_(Example: 12)_",
        "ask_theme": "🎨 Choose a theme:",
        "ask_format": "📁 Choose format:",
        "generating": "⏳ AI is preparing your presentation...\n\n🔄 Creating slides, please wait (1-3 min)...",
        "done_pptx": "✅ *Presentation ready!*\n\n📌 Topic: {topic}\n👤 Author: {author}\n🎨 Theme: {theme}\n📊 Slides: {slides}",
        "done_pdf": "✅ *PDF ready!*\n\n📌 Topic: {topic}\n👤 Author: {author}",
        "invalid_slides": "❌ Please enter a number from 5 to 30!",
        "error": "❌ Error occurred: {err}\n\nTry again /start",
        "cancel": "❌ Cancelled. Restart: /start",
        "format_pptx": "📊 PowerPoint (.pptx)",
        "format_pdf": "📄 PDF",
        "format_both": "📦 Both formats",
        "theme_page": "Page {cur}/{total}",
        "next": "Next ➡️",
        "prev": "⬅️ Previous",
    }
}

def t(ctx, key, **kw):
    lang = ctx.user_data.get("lang", "uz")
    s = TEXTS[lang].get(key, key)
    return s.format(**kw) if kw else s

# ── AI: Slayd tarkibini yaratish ─────────────────────────────────────────────
def generate_slide_content(topic: str, n_slides: int, author: str, lang: str) -> list[dict]:
    lang_map = {"uz": "O'zbek", "ru": "Russian", "en": "English"}
    lang_name = lang_map.get(lang, "O'zbek")

    prompt = f"""You are an expert presentation creator. Create content for a {n_slides}-slide presentation.

Topic: "{topic}"
Author: {author}
Language: {lang_name}

IMPORTANT: Respond ONLY with valid JSON. No markdown, no explanation.

Return a JSON array with exactly {n_slides} objects. Each object:
{{
  "slide_num": 1,
  "type": "title|content|section|stats|quote|conclusion",
  "title": "Slide title (short, max 8 words)",
  "subtitle": "For title slides only",
  "points": ["Point 1", "Point 2", "Point 3"],
  "image_keyword": "single english keyword for image search (e.g. technology, nature, business)",
  "speaker_notes": "Brief speaker notes",
  "stat_number": "Optional: big number like 85% or $2.4B",
  "stat_label": "Optional: label for the stat",
  "quote": "Optional: inspirational quote"
}}

Rules:
- Slide 1 must be type "title" with subtitle
- Last slide must be type "conclusion"  
- Mix types: use content, section, stats, quote
- Points: 3-5 items max, each under 12 words
- Make content educational and professional
- All text in {lang_name} language
- image_keyword always in English"""

    resp = ai.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4000,
        messages=[{"role": "user", "content": prompt}]
    )
    raw = resp.content[0].text.strip()
    # JSON ni tozalash
    raw = re.sub(r'^```json\s*', '', raw)
    raw = re.sub(r'```$', '', raw)
    return json.loads(raw)

# ── Rasm olish (Unsplash yoki placeholder) ───────────────────────────────────
def fetch_image(keyword: str, width=800, height=450) -> bytes | None:
    if UNSPLASH_KEY:
        try:
            url = f"https://api.unsplash.com/photos/random?query={keyword}&w={width}&h={height}&fit=crop"
            r = requests.get(url, headers={"Authorization": f"Client-ID {UNSPLASH_KEY}"}, timeout=8)
            if r.ok:
                img_url = r.json()["urls"]["regular"]
                img_r = requests.get(img_url, timeout=10)
                if img_r.ok:
                    return img_r.content
        except Exception as e:
            log.warning(f"Unsplash error: {e}")

    # Gradient placeholder rasm yaratish
    try:
        img = Image.new("RGB", (width, height), color=(30, 39, 97))
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        return buf.getvalue()
    except Exception:
        return None

# ── PPTX yaratish ────────────────────────────────────────────────────────────
def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

def add_background(slide, prs, color_hex: str):
    from pptx.util import Inches
    bg = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(0), Inches(0),
        prs.slide_width, prs.slide_height
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = hex_to_rgb(color_hex)
    bg.line.fill.background()
    # Orqaga o'tkazish
    sp_tree = slide.shapes._spTree
    sp_tree.remove(bg._element)
    sp_tree.insert(2, bg._element)

def add_text_box(slide, text, x, y, w, h, size, bold, color_hex, align=PP_ALIGN.LEFT, italic=False):
    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = hex_to_rgb(color_hex)
    run.font.name = "Calibri"
    return txBox

def add_accent_rect(slide, x, y, w, h, color_hex):
    shape = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = hex_to_rgb(color_hex)
    shape.line.fill.background()

def build_pptx(slides_data: list[dict], theme_key: str, author: str, topic: str) -> bytes:
    th = THEMES[theme_key]
    prs = Presentation()
    prs.slide_width  = Inches(13.33)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for i, sd in enumerate(slides_data):
        slide = prs.slides.add_slide(blank_layout)
        stype = sd.get("type", "content")

        # Fon
        add_background(slide, prs, th["bg"])

        W, H = 13.33, 7.5

        # ── Title slayd ──────────────────────────────────────────────────────
        if stype == "title":
            # Katta rangli panel pastda
            add_accent_rect(slide, 0, H*0.65, W, H*0.35, th["accent"])

            # Sarlavha
            add_text_box(slide, sd.get("title",""), 0.8, 1.2, W-1.6, 2.5,
                         52, True, th["title"], PP_ALIGN.LEFT)
            # Subtitle
            sub = sd.get("subtitle", f"Muallif: {author}")
            add_text_box(slide, sub, 0.8, H*0.66+0.15, W-1.6, 1.0,
                         20, False, th["bg"], PP_ALIGN.LEFT)
            # Muallif
            add_text_box(slide, f"📌 {author}", 0.8, H*0.66+1.1, W//2, 0.5,
                         14, False, th["bg"], PP_ALIGN.LEFT)
            # Sana
            add_text_box(slide, datetime.now().strftime("%Y"), W-2, H*0.66+1.1, 1.5, 0.5,
                         14, False, th["bg"], PP_ALIGN.RIGHT)

        # ── Stats slayd ──────────────────────────────────────────────────────
        elif stype == "stats":
            add_accent_rect(slide, 0, 0, 0.4, H, th["accent"])
            add_text_box(slide, sd.get("title",""), 0.7, 0.4, W-1.2, 1.0,
                         32, True, th["title"], PP_ALIGN.LEFT)

            stat_num = sd.get("stat_number", "")
            stat_lbl = sd.get("stat_label", "")
            if stat_num:
                add_text_box(slide, stat_num, 0.7, 1.6, 5, 2.5,
                             80, True, th["accent"], PP_ALIGN.LEFT)
                add_text_box(slide, stat_lbl, 0.7, 4.0, 5, 0.8,
                             20, False, th["text"], PP_ALIGN.LEFT)

            points = sd.get("points", [])
            for j, pt in enumerate(points[:4]):
                add_text_box(slide, f"▸  {pt}", 7.0, 1.6 + j*1.2, 5.8, 1.0,
                             16, False, th["text"], PP_ALIGN.LEFT)

        # ── Quote slayd ──────────────────────────────────────────────────────
        elif stype == "quote":
            add_accent_rect(slide, 0, 0, W, H*0.08, th["accent"])
            add_text_box(slide, sd.get("title",""), 0.8, 0.7, W-1.6, 0.8,
                         20, True, th["title"], PP_ALIGN.CENTER)
            quote = sd.get("quote", sd.get("points",[""])[0])
            add_text_box(slide, f'❝  {quote}  ❞',
                         1.2, 1.8, W-2.4, 3.5,
                         28, False, th["title"], PP_ALIGN.CENTER, italic=True)

        # ── Section slayd ────────────────────────────────────────────────────
        elif stype == "section":
            add_accent_rect(slide, 0, 0, W, H, th["accent"])
            add_text_box(slide, sd.get("title",""), 1.5, 2.5, W-3, 2.0,
                         44, True, th["bg"], PP_ALIGN.CENTER)
            num_txt = f"{i+1:02d} / {len(slides_data):02d}"
            add_text_box(slide, num_txt, W-2.5, H-0.8, 2, 0.5,
                         14, False, th["bg"], PP_ALIGN.RIGHT)

        # ── Conclusion ───────────────────────────────────────────────────────
        elif stype == "conclusion":
            add_accent_rect(slide, 0, 0, W, H*0.12, th["accent"])
            add_text_box(slide, sd.get("title",""), 0.8, 0.9, W-1.6, 1.0,
                         36, True, th["title"], PP_ALIGN.LEFT)
            points = sd.get("points", [])
            for j, pt in enumerate(points[:5]):
                add_text_box(slide, f"✓  {pt}", 1.0, 2.1 + j*0.9, W-2, 0.8,
                             18, False, th["text"], PP_ALIGN.LEFT)
            add_text_box(slide, f"© {author} · {datetime.now().year}",
                         0.5, H-0.7, W-1, 0.5,
                         12, False, th["accent"], PP_ALIGN.RIGHT)

        # ── Oddiy content ────────────────────────────────────────────────────
        else:
            # Sarlavha paneli
            add_accent_rect(slide, 0, 0, W, 1.4, th["accent"])
            add_text_box(slide, sd.get("title",""), 0.6, 0.25, W-4, 0.9,
                         28, True, th["bg"], PP_ALIGN.LEFT)

            # Slayd raqami
            add_text_box(slide, f"{i+1}/{len(slides_data)}", W-2, 0.35, 1.8, 0.6,
                         14, False, th["bg"], PP_ALIGN.RIGHT)

            # Rasm (o'ng taraf)
            img_data = fetch_image(sd.get("image_keyword","education"), 480, 380)
            if img_data:
                try:
                    buf = io.BytesIO(img_data)
                    slide.shapes.add_picture(buf, Inches(8.5), Inches(1.5), Inches(4.3), Inches(4.5))
                except Exception as e:
                    log.warning(f"Image error: {e}")

            # Punktlar
            points = sd.get("points", [])
            for j, pt in enumerate(points[:5]):
                # Rang doira
                add_accent_rect(slide, 0.5, 1.7 + j*0.95, 0.12, 0.45, th["accent"])
                add_text_box(slide, pt, 0.85, 1.65 + j*0.95, 7.4, 0.85,
                             16, False, th["text"], PP_ALIGN.LEFT)

            # Speaker notes
            notes = sd.get("speaker_notes","")
            if notes:
                slide.notes_slide.notes_text_frame.text = notes

        # Pastki chiziq — barcha slayda
        add_accent_rect(slide, 0, H-0.06, W, 0.06, th["accent"])

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()

# ── Tema sahifalash yordamchisi ───────────────────────────────────────────────
THEMES_PER_PAGE = 6

def theme_keyboard(page=0):
    keys = list(THEMES.keys())
    start = page * THEMES_PER_PAGE
    chunk = keys[start:start + THEMES_PER_PAGE]
    rows = []
    for i in range(0, len(chunk), 2):
        row = []
        for k in chunk[i:i+2]:
            row.append(InlineKeyboardButton(
                THEMES[k]["name"], callback_data=f"theme:{k}"))
        rows.append(row)
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("⬅️", callback_data=f"tpage:{page-1}"))
    total_pages = (len(keys) - 1) // THEMES_PER_PAGE + 1
    nav.append(InlineKeyboardButton(f"{page+1}/{total_pages}", callback_data="noop"))
    if start + THEMES_PER_PAGE < len(keys):
        nav.append(InlineKeyboardButton("➡️", callback_data=f"tpage:{page+1}"))
    if nav:
        rows.append(nav)
    return InlineKeyboardMarkup(rows)

# ── Handlers ──────────────────────────────────────────────────────────────────
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data.clear()
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton(v, callback_data=f"lang:{k}")
        for k, v in LANGS.items()
    ]])
    await update.message.reply_text(
        TEXTS["uz"]["welcome"], reply_markup=kb, parse_mode="Markdown")
    return ASK_LANG

async def cb_lang(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    lang = q.data.split(":")[1]
    ctx.user_data["lang"] = lang
    await q.edit_message_text(t(ctx, "ask_name"), parse_mode="Markdown")
    return ASK_NAME

async def msg_name(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["author"] = update.message.text.strip()
    await update.message.reply_text(t(ctx, "ask_topic"), parse_mode="Markdown")
    return ASK_TOPIC

async def msg_topic(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    ctx.user_data["topic"] = update.message.text.strip()
    await update.message.reply_text(t(ctx, "ask_slides"), parse_mode="Markdown")
    return ASK_SLIDES

async def msg_slides(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    try:
        n = int(update.message.text.strip())
        if not 5 <= n <= 30:
            raise ValueError
    except ValueError:
        await update.message.reply_text(t(ctx, "invalid_slides"))
        return ASK_SLIDES
    ctx.user_data["n_slides"] = n
    await update.message.reply_text(
        t(ctx, "ask_theme"), reply_markup=theme_keyboard(0), parse_mode="Markdown")
    return ASK_THEME

async def cb_tpage(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    page = int(q.data.split(":")[1])
    await q.edit_message_reply_markup(reply_markup=theme_keyboard(page))
    return ASK_THEME

async def cb_theme(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    theme_key = q.data.split(":")[1]
    ctx.user_data["theme"] = theme_key
    lang = ctx.user_data.get("lang", "uz")
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton(t(ctx, "format_pptx"), callback_data="fmt:pptx"),
        InlineKeyboardButton(t(ctx, "format_pdf"),  callback_data="fmt:pdf"),
    ],[
        InlineKeyboardButton(t(ctx, "format_both"), callback_data="fmt:both"),
    ]])
    await q.edit_message_text(t(ctx, "ask_format"), reply_markup=kb, parse_mode="Markdown")
    return ASK_FORMAT

async def cb_format(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    fmt = q.data.split(":")[1]
    ctx.user_data["fmt"] = fmt

    msg = await q.edit_message_text(t(ctx, "generating"), parse_mode="Markdown")

    topic    = ctx.user_data["topic"]
    author   = ctx.user_data["author"]
    n_slides = ctx.user_data["n_slides"]
    theme_k  = ctx.user_data["theme"]
    lang     = ctx.user_data.get("lang","uz")

    try:
        # AI slayd tarkibi
        slides_data = generate_slide_content(topic, n_slides, author, lang)

        # PPTX yaratish
        pptx_bytes = build_pptx(slides_data, theme_k, author, topic)

        fname = re.sub(r'[^\w]', '_', topic)[:30]

        if fmt in ("pptx", "both"):
            pptx_buf = io.BytesIO(pptx_bytes)
            pptx_buf.name = f"{fname}.pptx"
            await q.message.reply_document(
                document=pptx_buf,
                filename=f"{fname}.pptx",
                caption=t(ctx, "done_pptx",
                    topic=topic, author=author,
                    theme=THEMES[theme_k]["name"],
                    slides=len(slides_data)),
                parse_mode="Markdown"
            )

        if fmt in ("pdf", "both"):
            # PPTX ni PDF ga aylantirish
            try:
                import subprocess, tempfile, shutil
                with tempfile.TemporaryDirectory() as td:
                    pptx_path = Path(td) / f"{fname}.pptx"
                    pptx_path.write_bytes(pptx_bytes)
                    result = subprocess.run(
                        ["libreoffice", "--headless", "--convert-to", "pdf",
                         "--outdir", td, str(pptx_path)],
                        capture_output=True, timeout=60
                    )
                    pdf_path = Path(td) / f"{fname}.pdf"
                    if pdf_path.exists():
                        pdf_buf = io.BytesIO(pdf_path.read_bytes())
                        pdf_buf.name = f"{fname}.pdf"
                        await q.message.reply_document(
                            document=pdf_buf,
                            filename=f"{fname}.pdf",
                            caption=t(ctx, "done_pdf", topic=topic, author=author),
                            parse_mode="Markdown"
                        )
                    else:
                        await q.message.reply_text("⚠️ PDF yaratish uchun LibreOffice kerak.\nPowerPoint fayli yuborildi.")
            except Exception as pe:
                log.error(f"PDF error: {pe}")
                await q.message.reply_text("⚠️ PDF yaratilmadi, ammo PPTX yuborildi.")

        await msg.delete()

    except Exception as e:
        log.error(f"Generation error: {e}", exc_info=True)
        await q.message.reply_text(t(ctx, "error", err=str(e)[:100]))

    return ConversationHandler.END

async def cmd_cancel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    lang = ctx.user_data.get("lang","uz")
    await update.message.reply_text(TEXTS[lang]["cancel"])
    ctx.user_data.clear()
    return ConversationHandler.END

async def cb_noop(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.callback_query.answer()

# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    if BOT_TOKEN == "YOUR_BOT_TOKEN":
        print("❌ BOT_TOKEN o'rnatilmagan!\nexport BOT_TOKEN='...'")
        return
    if ANTHROPIC_KEY == "YOUR_ANTHROPIC_KEY":
        print("❌ ANTHROPIC_API_KEY o'rnatilmagan!\nexport ANTHROPIC_API_KEY='...'")
        return

    app = Application.builder().token(BOT_TOKEN).build()

    conv = ConversationHandler(
        entry_points=[CommandHandler("start", cmd_start)],
        states={
            ASK_LANG:   [CallbackQueryHandler(cb_lang, pattern="^lang:")],
            ASK_NAME:   [MessageHandler(filters.TEXT & ~filters.COMMAND, msg_name)],
            ASK_TOPIC:  [MessageHandler(filters.TEXT & ~filters.COMMAND, msg_topic)],
            ASK_SLIDES: [MessageHandler(filters.TEXT & ~filters.COMMAND, msg_slides)],
            ASK_THEME:  [
                CallbackQueryHandler(cb_theme,  pattern="^theme:"),
                CallbackQueryHandler(cb_tpage,  pattern="^tpage:"),
                CallbackQueryHandler(cb_noop,   pattern="^noop$"),
            ],
            ASK_FORMAT: [CallbackQueryHandler(cb_format, pattern="^fmt:")],
        },
        fallbacks=[CommandHandler("cancel", cmd_cancel)],
        allow_reentry=True,
    )

    app.add_handler(conv)

    print("╔══════════════════════════════════════╗")
    print("║         PrezBot ishga tushdi! 🎯      ║")
    print("╠══════════════════════════════════════╣")
    print("║  Botda /start buyrug'ini bering       ║")
    print("║  To'xtatish: Ctrl+C                  ║")
    print("╚══════════════════════════════════════╝")
    app.run_polling(drop_pending_updates=True)

if __name__ == "__main__":
    main()
