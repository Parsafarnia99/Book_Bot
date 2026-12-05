import json
import os
import re
import socket
import subprocess
import io
import openpyxl
import time
from datetime import datetime
import requests
from google import genai
from google.genai import types
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    filters,
    ContextTypes,
)

# ================= CONFIGURATION =================
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "YOUR_TELEGRAM_BOT_TOKEN")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "YOUR_GEMINI_API_KEY")
GEMINI_MODELS = [
    os.environ.get("GEMINI_MODEL", "gemini-3.8-flash"),
]
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR", BASE_DIR)
DB_FILE = os.path.join(DATA_DIR, "books_library.json")
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
COVERS_DIR = os.path.join(DATA_DIR, "covers")

ROOM_PORT = 8000
ROOM_URL = f"http://localhost:{ROOM_PORT}/room.html"
ITEMS_PER_PAGE = 20
MAX_BACKUPS = 15
HTTP_HEADERS = {"User-Agent": "PersonalBookBot/1.0 (local-library-tracker)"}
# =================================================

os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(COVERS_DIR, exist_ok=True)

ai_client = genai.Client(api_key=GEMINI_API_KEY)


# ---------------- ROOM SERVER HELPER ----------------
def is_port_open(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.5)
        return sock.connect_ex((host, port)) == 0


def ensure_room_server_running() -> tuple[bool, str]:
    """Starts `python -m http.server` on ROOM_PORT when running locally."""
    if os.environ.get("RAILWAY_ENVIRONMENT"):
        return False, "running in cloud worker mode (use local PC for 3D room)"

    if is_port_open("127.0.0.1", ROOM_PORT):
        return True, "already running"

    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.Popen(
            ["python", "-m", "http.server", str(ROOM_PORT)],
            cwd=BASE_DIR,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            creationflags=creation_flags,
        )
    except Exception as e:
        return False, str(e)

    for _ in range(15):
        if is_port_open("127.0.0.1", ROOM_PORT):
            return True, "started automatically"
        time.sleep(0.2)

    return False, "server did not respond in time"


# ---------------- DATA & BACKUP MANAGEMENT ----------------
def load_db():
    if not os.path.exists(DB_FILE):
        return {"books": []}
    with open(DB_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_db(data):
    with open(DB_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    backup_path = os.path.join(BACKUP_DIR, f"books_library_{stamp}.json")
    with open(backup_path, "w", encoding="utf-8") as bf:
        json.dump(data, bf, indent=4, ensure_ascii=False)

    backups = sorted(
        [f for f in os.listdir(BACKUP_DIR) if f.endswith(".json")],
        reverse=True,
    )
    for old_file in backups[MAX_BACKUPS:]:
        try:
            os.remove(os.path.join(BACKUP_DIR, old_file))
        except OSError:
            pass


def get_book_by_id(book_id):
    db = load_db()
    for b in db["books"]:
        if b["id"] == book_id:
            return b
    return None


def detect_language(text: str) -> str:
    """Returns 'fa' if Persian/Arabic script is prominent, else 'en'."""
    persian_chars = len(re.findall(r"[\u0600-\u06FF]", text or ""))
    return "fa" if persian_chars >= 2 else "en"


def deduplicate_authors(authors_list: list[str]) -> str:
    seen = []
    for a in authors_list:
        clean = (a or "").strip()
        if clean and clean not in seen:
            seen.append(clean)
    return ", ".join(seen) if seen else "Unknown Author"


# ---------------- METADATA & COVER CANDIDATES ----------------
def search_book_candidates(query: str, max_results: int = 5) -> list[dict]:
    """Returns up to `max_results` candidate books from Google Books + Open Library."""
    detected_lang = detect_language(query)
    candidates = []
    seen_keys = set()

    url = f"https://www.googleapis.com/books/v1/volumes?q={requests.utils.quote(query)}&maxResults={max_results}"
    try:
        res = requests.get(url, headers=HTTP_HEADERS, timeout=10).json()
        for item in res.get("items", []):
            info = item.get("volumeInfo", {})
            title = (info.get("title") or "").strip()
            authors = deduplicate_authors(info.get("authors", []))
            if not title:
                continue
            key = (title.lower(), authors.lower())
            if key in seen_keys:
                continue
            seen_keys.add(key)

            image_links = info.get("imageLinks", {})
            cover_url = (
                image_links.get("thumbnail")
                or image_links.get("smallThumbnail")
                or ""
            ).replace("http://", "https://")

            candidates.append({
                "title": title,
                "authors": authors,
                "page_count": info.get("pageCount", 0) or 0,
                "description": info.get("description", ""),
                "cover_url": cover_url,
                "language": detected_lang,
            })
    except Exception as e:
        print(f"Google Books search error: {e}")

    try:
        r = requests.get(
            "https://openlibrary.org/search.json",
            params={"q": query, "limit": max_results},
            headers=HTTP_HEADERS,
            timeout=10,
        ).json()
        for doc in r.get("docs", []):
            title = (doc.get("title") or "").strip()
            authors = deduplicate_authors(doc.get("author_name", []))
            if not title:
                continue
            key = (title.lower(), authors.lower())
            if key in seen_keys:
                continue
            seen_keys.add(key)

            cover_url = ""
            if doc.get("cover_i"):
                cover_url = f"https://covers.openlibrary.org/b/id/{doc['cover_i']}-L.jpg"
            elif doc.get("isbn"):
                cover_url = f"https://covers.openlibrary.org/b/isbn/{doc['isbn'][0]}-L.jpg"

            candidates.append({
                "title": title,
                "authors": authors,
                "page_count": doc.get("number_of_pages_median", 0) or 0,
                "description": "",
                "cover_url": cover_url,
                "language": detected_lang,
            })
    except Exception as e:
        print(f"Open Library search error: {e}")

    return candidates[:max_results]


def fetch_open_library_description(title: str, author: str = "") -> str:
    """Fetches a synopsis from Open Library Works API as a fallback."""
    try:
        params = {"title": title, "limit": 1}
        if author and author != "Unknown Author":
            params["author"] = author
        r = requests.get(
            "https://openlibrary.org/search.json",
            params=params,
            headers=HTTP_HEADERS,
            timeout=10,
        ).json()
        docs = r.get("docs", [])
        if docs and docs[0].get("key"):
            work_key = docs[0]["key"]
            work = requests.get(
                f"https://openlibrary.org{work_key}.json",
                headers=HTTP_HEADERS,
                timeout=10,
            ).json()
            desc = work.get("description")
            if isinstance(desc, dict):
                return (desc.get("value") or "").strip()
            if isinstance(desc, str):
                return desc.strip()
    except Exception as e:
        print(f"Open Library description error: {e}")
    return ""


# ---------------- GEMINI AI HELPERS ----------------
def call_gemini_with_fallback(contents) -> str:
    """Retries on temporary 503/429 spikes across configured Gemini models."""
    last_err = None
    attempts = []
    for m in GEMINI_MODELS:
        attempts.extend([m, m])

    for idx, model_name in enumerate(attempts):
        try:
            resp = ai_client.models.generate_content(model=model_name, contents=contents)
            if resp and resp.text:
                return resp.text.strip()
        except Exception as e:
            last_err = e
            err_str = str(e)
            if any(code in err_str for code in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED")):
                time.sleep(min(4.0, 1.0 * (idx + 1)))
                continue
            raise
    raise last_err


def generate_finished_summary(title, author, raw_desc, lang="en"):
    if not raw_desc:
        raw_desc = fetch_open_library_description(title, author)

    lang_instruction = (
        "Write the entire response in natural, fluent Persian (فارسی)."
        if lang == "fa"
        else "Write the response in clear, engaging English."
    )
    prompt = (
        f"{lang_instruction}\n"
        f"Write a 2-to-3 paragraph refresher summary of the book '{title}' by {author}. "
        f"Cover the core premise, main themes, and key ideas/ending so someone returning months later "
        f"immediately remembers what it was about.\n"
        f"Context: {raw_desc[:800]}"
    )
    try:
        return call_gemini_with_fallback(prompt)
    except Exception:
        if raw_desc:
            return raw_desc[:1200]
        return "Summary temporarily unavailable (Gemini servers busy). Tap 🔄 Refresh Summary in a moment."


def generate_progress_recap(title, author, current_page, total_pages, lang="en", checkpoint_label=""):
    lang_instruction = (
        "Write the entire response in natural, fluent Persian (فارسی)."
        if lang == "fa"
        else "Write the response in clear English."
    )
    page_str = f"page {current_page} of {total_pages}" if total_pages else f"page {current_page}"
    cp_note = f" The reader noted this checkpoint when stopping: '{checkpoint_label}'." if checkpoint_label else ""
    prompt = (
        f"{lang_instruction}\n"
        f"I am reading '{title}' by {author} and stopped at {page_str}.{cp_note}\n"
        f"Give a recap of plot points, key concepts, and characters STRICTLY UP TO {page_str}. "
        f"CRITICAL: Include ZERO spoilers or events past page {current_page}."
    )
    try:
        return call_gemini_with_fallback(prompt)
    except Exception as e:
        return f"Could not generate recap right now ({e})."


def extract_bilingual_text_from_image(image_bytes: bytes, mime_type: str = "image/jpeg") -> str:
    """Extracts verbatim English and/or Persian text from an image without translating."""
    prompt = (
        "You are a precise bilingual OCR engine for English and Persian (Farsi). "
        "Transcribe ALL visible text in the image accurately and verbatim in its original language "
        "(English, Persian, or mixed English and Persian). "
        "Do NOT translate Persian to English or English to Persian. "
        "Do NOT paraphrase, summarize, or fix wording—preserve spelling, line breaks, and punctuation "
        "as closely as possible. If text is partially illegible, mark unclear words with [?]. "
        "Output ONLY the transcribed text."
    )
    image_part = types.Part.from_bytes(data=image_bytes, mime_type=mime_type)

    last_error = None
    for model_name in GEMINI_MODELS:
        try:
            response = ai_client.models.generate_content(
                model=model_name,
                contents=[image_part, prompt],
                config=types.GenerateContentConfig(
                    temperature=0.1,
                ),
            )
            if response and response.text:
                return response.text.strip()
        except Exception as e:
            last_error = e
            continue

    raise RuntimeError(f"OCR failed across configured models: {last_error}")


def ocr_book_photo(img_bytes: bytes) -> dict:
    """Extracts quote/passage text and optional page number from a photo (English or Persian)."""
    prompt = (
        "Examine this photo of a book page or passage (which may be in English or Persian/فارسی). "
        "Return ONLY valid JSON with keys: "
        '"text" (exact transcribed passage or quote, preserving original language/script), '
        '"page" (integer page number if clearly visible on the page, otherwise null).'
    )
    try:
        raw = call_gemini_with_fallback([
            types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"),
            prompt,
        ])
        raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.MULTILINE).strip()
        data = json.loads(raw)
        return {
            "text": (data.get("text") or "").strip(),
            "page": data.get("page") if isinstance(data.get("page"), int) else None,
        }
    except Exception as e:
        return {"text": f"[OCR error: {e}]", "page": None}


def extract_books_from_shelf_photo(img_bytes: bytes) -> list[dict]:
    """Reads all visible book spines/covers in a bookshelf or book-stack photo."""
    prompt = (
        "Examine this photo of a bookshelf or stack of books (titles may be in English or Persian/فارسی). "
        "Identify every readable book spine or cover. "
        "Return ONLY a valid JSON array of objects, each with keys: "
        '"title" (string), "author" (string, or "" if not visible on spine), '
        '"language" ("fa" if Persian script, else "en"). '
        "Skip unreadable spines rather than guessing randomly."
    )
    raw = call_gemini_with_fallback([
        types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"),
        prompt,
    ])
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.MULTILINE).strip()
    items = json.loads(raw)
    cleaned = []
    for it in items if isinstance(items, list) else []:
        t = (it.get("title") or "").strip()
        if t:
            cleaned.append({
                "title": t,
                "author": (it.get("author") or "").strip(),
                "language": it.get("language") if it.get("language") in ("en", "fa") else detect_language(t),
            })
    return cleaned


def cross_book_theme_search(books: list, theme_query: str) -> str:
    compact_library = []
    for b in books:
        notes_preview = [n.get("text", "")[:140] for n in b.get("notes", [])[-5:]]
        compact_library.append({
            "title": b["title"],
            "author": b["authors"],
            "status": b["status"],
            "lang": b.get("language", "en"),
            "rating": b.get("rating"),
            "summary": (b.get("summary") or "")[:350],
            "notes": notes_preview,
        })

    prompt = (
        f"User question across their personal book library: {theme_query}\n\n"
        f"Library data (JSON):\n{json.dumps(compact_library, ensure_ascii=False)}\n\n"
        f"Answer in the same language as the user's question (English or Persian). "
        f"Cite specific book titles from the library, explain how each connects to the theme/idea, "
        f"and highlight relevant saved notes or ratings if helpful."
    )
    return call_gemini_with_fallback(prompt)


def smart_next_book_pick(to_read_books: list, read_books: list, criteria: str) -> str:
    prompt = (
        f"Help the user choose what to read next.\n"
        f"Selected criteria/mood: {criteria}\n\n"
        f"To Read candidates:\n{json.dumps(to_read_books, ensure_ascii=False)}\n\n"
        f"Past Read books & ratings (for taste calibration):\n{json.dumps(read_books[:20], ensure_ascii=False)}\n\n"
        f"Pick the top 2-3 books from To Read that best fit the criteria and user's taste. "
        f"Explain why each fits (length, language, themes, alignment with past favorites) clearly and concisely."
    )
    return call_gemini_with_fallback(prompt)


# ---------------- KEYBOARDS & CARDS ----------------
def main_menu_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("📖 Currently Reading", callback_data="shelf:reading:0")],
        [
            InlineKeyboardButton("✅ Read", callback_data="shelf:read:0"),
            InlineKeyboardButton("🛒 To Read", callback_data="shelf:toread:0"),
        ],
        [
            InlineKeyboardButton("📊 Stats & Wrapped", callback_data="stats_menu"),
            InlineKeyboardButton("🗑 Clear Shelves", callback_data="clear_all_confirm"),
        ],
        [InlineKeyboardButton("🏛 3D Book Room", callback_data="open_room")],
        [
            InlineKeyboardButton("🔎 Theme Search", callback_data="theme_search_prompt"),
            InlineKeyboardButton("🎯 Pick Next Book", callback_data="pick_next_menu"),
        ],
        [
            InlineKeyboardButton("➕ Add Book", callback_data="add_book_prompt"),
            InlineKeyboardButton("📥 Bulk Import", callback_data="bulk_import_menu"),
        ],
        [InlineKeyboardButton("📷 Photo → Text (EN/FA)", callback_data="scan_photo_mode")],
    ])


def book_detail_keyboard(book):
    bid = book["id"]
    status = book["status"]
    rows = []

    if status == "reading":
        rows.append([
            InlineKeyboardButton("🔖 Update Page", callback_data=f"upd_page:{bid}"),
            InlineKeyboardButton("🧠 Recap Up To Page", callback_data=f"recap:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📍 Checkpoint", callback_data=f"checkpoint:{bid}"),
            InlineKeyboardButton("📷 Photo OCR", callback_data=f"ocr_photo:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("✅ Finish Book", callback_data=f"move:{bid}:read"),
        ])
    elif status == "read":
        rows.append([
            InlineKeyboardButton("🔄 Refresh Summary", callback_data=f"refresh_sum:{bid}"),
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
            InlineKeyboardButton("📷 Photo OCR", callback_data=f"ocr_photo:{bid}"),
        ])
    else:  # toread
        rows.append([
            InlineKeyboardButton("📖 Start Reading", callback_data=f"move:{bid}:reading"),
            InlineKeyboardButton("✅ Mark Read", callback_data=f"move:{bid}:read"),
        ])
        rows.append([
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
        ])

    rows.append([
        InlineKeyboardButton("🖼 Set Cover Photo", callback_data=f"set_cover:{bid}"),
        InlineKeyboardButton("🌐 Auto-Fetch Cover", callback_data=f"fetch_cover:{bid}"),
    ])
    rows.append([
        InlineKeyboardButton("🌐 Lang EN/FA", callback_data=f"toggle_lang:{bid}"),
        InlineKeyboardButton("🗑 Delete", callback_data=f"delete:{bid}"),
    ])
    rows.append([
        InlineKeyboardButton("🔙 Shelf", callback_data=f"shelf:{status}:0"),
    ])
    return InlineKeyboardMarkup(rows)


async def send_book_card(message_target, book: dict):
    bid = book["id"]
    stars = "⭐" * book["rating"] if book.get("rating") else "Unrated"
    lang_badge = "🇮🇷 FA" if book.get("language") == "fa" else "🇬🇧 EN"
    notes_count = len(book.get("notes", []))

    header = (
        f"📘 **{book['title']}**\n"
        f"👤 *{book['authors']}* | {lang_badge} | {stars}\n"
    )
    if book["status"] == "reading":
        tot = f" / {book['page_count']}" if book.get("page_count") else ""
        header += f"🔖 **Page:** {book.get('current_page', 0)}{tot} | 📝 **Notes:** {notes_count}\n"
        if book.get("last_checkpoint"):
            header += f"📍 **Checkpoint:** {book['last_checkpoint']}\n"
        if book.get("last_recap"):
            header += f"\n🧠 **Recap (up to p. {book.get('current_page', 0)}):**\n{book['last_recap']}\n"
    elif book["status"] == "read":
        header += f"📝 **Notes/Quotes:** {notes_count}\n\n"
        header += f"📖 **Summary:**\n{book.get('summary', 'No summary yet.')}\n"
    else:
        if book.get("page_count"):
            header += f"📄 **Pages:** {book['page_count']}\n"
        if book.get("summary"):
            header += f"\nℹ️ {book['summary'][:450]}\n"

    if book.get("notes"):
        recent = book["notes"][-3:]
        notes_lines = []
        for n in recent:
            p_tag = f" (p.{n['page']})" if n.get("page") else ""
            kind = "💬" if n.get("type") == "quote" else "🗒"
            notes_lines.append(f"{kind}{p_tag}: {n['text'][:120]}")
        header += "\n**Recent Notes & Quotes:**\n" + "\n".join(notes_lines)

    kb = book_detail_keyboard(book)
    local_cover = os.path.join(COVERS_DIR, f"{bid}.jpg")

    if len(header) <= 1000:
        if os.path.exists(local_cover):
            try:
                with open(local_cover, "rb") as img_f:
                    await message_target.reply_photo(
                        photo=img_f, caption=header, reply_markup=kb, parse_mode="Markdown"
                    )
                return
            except Exception:
                pass
        if book.get("cover_url"):
            try:
                await message_target.reply_photo(
                    photo=book["cover_url"], caption=header, reply_markup=kb, parse_mode="Markdown"
                )
                return
            except Exception:
                pass

    await message_target.reply_text(header[:4000], reply_markup=kb, parse_mode="Markdown")


async def finalize_and_save_book(message_target, context: ContextTypes.DEFAULT_TYPE, meta: dict, status: str):
    """Saves the book immediately without waiting on external cover downloads or Gemini summaries."""
    db = load_db()
    new_id = max([b["id"] for b in db["books"]], default=0) + 1
    new_book = {
        "id": new_id,
        "title": meta["title"],
        "authors": meta.get("authors") or "Unknown Author",
        "status": status,
        "language": meta.get("language", "en"),
        "page_count": meta.get("page_count", 0),
        "current_page": 0,
        "rating": None,
        "cover_url": meta.get("cover_url", ""),
        "summary": meta.get("description", ""),
        "last_recap": "",
        "last_checkpoint": "",
        "checkpoints": [],
        "notes": [],
    }
    db["books"].append(new_book)
    save_db(db)

    if status == "reading":
        context.user_data["awaiting"] = "update_page"
        context.user_data["target_book_id"] = new_id
        await message_target.reply_text(
            f"✅ Added **{new_book['title']}** by *{new_book['authors']}*! Which **page number** are you on? (Send `0` if starting now)",
            parse_mode="Markdown",
        )
    else:
        await send_book_card(message_target, new_book)


# ---------------- HANDLERS ----------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    db = load_db()
    books = db["books"]
    text = (
        f"📚 **Personal Book Tracker & Memory Agent**\n\n"
        f"• **Reading:** {sum(1 for b in books if b['status'] == 'reading')}\n"
        f"• **Read:** {sum(1 for b in books if b['status'] == 'read')}\n"
        f"• **To Read:** {sum(1 for b in books if b['status'] == 'toread')}\n"
        f"• **Total:** {len(books)}"
    )
    target = update.message or update.callback_query.message
    await target.reply_text(text, reply_markup=main_menu_keyboard(), parse_mode="Markdown")


async def room_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target = update.message or update.callback_query.message
    ok, status_msg = ensure_room_server_running()

    if ok:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("🏠 Main Menu", callback_data="main_menu")],
        ])
        await target.reply_text(
            f"🏛 **3D Reading Room** ({status_msg})\n"
            f"Open in your browser: {ROOM_URL}\n\n"
            f"• **Shelves:** Finished books (`Read`)\n"
            f"• **Desk:** Unfinished books (`Reading`) with current page & recap\n"
            f"• **Walk Mode:** Click **Enter Walk Mode**, move with **WASD**, press **ESC** to click books",
            reply_markup=kb,
            parse_mode="Markdown",
        )
    else:
        await target.reply_text(
            f"⚠️ Could not start the local server on port `{ROOM_PORT}`: `{status_msg}`.\n"
            f"Run manually in your folder: `python -m http.server {ROOM_PORT}`",
            reply_markup=main_menu_keyboard(),
            parse_mode="Markdown",
        )


def _normalize_status(val: str, fallback: str) -> str:
    s = (val or "").strip().lower()
    if s in ("read", "finished", "done", "خوانده شده", "خوانده"):
        return "read"
    if s in ("reading", "current", "currently reading", "در حال خواندن"):
        return "reading"
    if s in ("toread", "to read", "want to read", "wishlist", "برای خواندن"):
        return "toread"
    return fallback


def _normalize_language(val: str, title: str) -> str:
    s = (val or "").strip().lower()
    if s in ("fa", "persian", "farsi", "فارسی"):
        return "fa"
    if s in ("en", "english", "انگلیسی"):
        return "en"
    return detect_language(title)


def parse_excel_books(file_bytes: bytes, default_status: str = "read") -> list[dict]:
    """Reads rows from an .xlsx workbook into normalized book entries."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    raw_headers = [str(h or "").strip().lower() for h in rows[0]]
    col_map = {}

    title_aliases = {"title", "book", "book title", "name", "عنوان", "نام کتاب"}
    author_aliases = {"author", "authors", "writer", "نویسنده", "نویسندگان"}
    status_aliases = {"status", "shelf", "state", "وضعیت"}
    rating_aliases = {"rating", "stars", "score", "امتیاز"}
    pages_aliases = {"pages", "page_count", "page count", "length", "تعداد صفحات", "صفحات"}
    lang_aliases = {"language", "lang", "زبان"}
    notes_aliases = {"notes", "note", "quote", "quotes", "یادداشت"}

    for idx, h in enumerate(raw_headers):
        if h in title_aliases:
            col_map["title"] = idx
        elif h in author_aliases:
            col_map["author"] = idx
        elif h in status_aliases:
            col_map["status"] = idx
        elif h in rating_aliases:
            col_map["rating"] = idx
        elif h in pages_aliases:
            col_map["pages"] = idx
        elif h in lang_aliases:
            col_map["lang"] = idx
        elif h in notes_aliases:
            col_map["notes"] = idx

    # Fallback if there is no header row and column A has titles
    if "title" not in col_map:
        col_map["title"] = 0
        start_row = 0
    else:
        start_row = 1

    parsed = []
    for row in rows[start_row:]:
        if not row or col_map["title"] >= len(row):
            continue
        title = str(row[col_map["title"]] or "").strip()
        if not title:
            continue

        author = str(row[col_map["author"]] or "").strip() if "author" in col_map and col_map["author"] < len(row) else ""
        row_status = str(row[col_map["status"]] or "").strip() if "status" in col_map and col_map["status"] < len(row) else ""
        status = _normalize_status(row_status, default_status)

        rating_val = None
        if "rating" in col_map and col_map["rating"] < len(row) and row[col_map["rating"]] is not None:
            try:
                r_num = int(float(str(row[col_map["rating"]]).strip()))
                if 1 <= r_num <= 5:
                    rating_val = r_num
            except ValueError:
                pass

        pages_val = 0
        if "pages" in col_map and col_map["pages"] < len(row) and row[col_map["pages"]] is not None:
            try:
                pages_val = max(0, int(float(str(row[col_map["pages"]]).strip())))
            except ValueError:
                pass

        raw_lang = str(row[col_map["lang"]] or "").strip() if "lang" in col_map and col_map["lang"] < len(row) else ""
        lang = _normalize_language(raw_lang, title)

        raw_note = str(row[col_map["notes"]] or "").strip() if "notes" in col_map and col_map["notes"] < len(row) else ""
        notes = [{"page": None, "type": "note", "text": raw_note}] if raw_note else []

        parsed.append({
            "title": title,
            "author": author,
            "status": status,
            "rating": rating_val,
            "page_count": pages_val,
            "language": lang,
            "notes": notes,
        })

    return parsed


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data

    if data == "main_menu":
        await start(update, context)

    elif data == "open_room":
        await room_command(update, context)

    elif data.startswith("bulk_excel:"):
        status = data.split(":")[1]
        context.user_data["awaiting"] = "bulk_excel_file"
        context.user_data["target_status"] = status
        await query.message.reply_text(
            f"📊 Send your **`.xlsx` Excel file** to import into **{status.upper()}**.\n"
            "Use a `Title` column (plus optional `Author`, `Status`, `Rating`, `Pages`, `Language`, `Notes`).",
            parse_mode="Markdown",
        )

    elif data.startswith("shelf:"):
        _, status, page_str = data.split(":")
        page = int(page_str)
        db = load_db()
        filtered = [b for b in db["books"] if b["status"] == status]
        titles = {"reading": "📖 Currently Reading", "read": "✅ Read", "toread": "🛒 To Read"}

        if not filtered:
            kb = InlineKeyboardMarkup([
                [InlineKeyboardButton("➕ Add Book Here", callback_data=f"add_to:{status}")],
                [InlineKeyboardButton("🏠 Main Menu", callback_data="main_menu")],
            ])
            await query.message.reply_text(f"**{titles[status]}**\n\nEmpty shelf.", reply_markup=kb, parse_mode="Markdown")
            return

        start_i = page * ITEMS_PER_PAGE
        end_i = start_i + ITEMS_PER_PAGE
        chunk = filtered[start_i:end_i]

        kb_rows = []
        for b in chunk:
            lbl = b["title"][:45]
            if status == "reading" and b.get("current_page"):
                lbl += f" (p.{b['current_page']})"
            elif status == "read" and b.get("rating"):
                lbl += f" ({b['rating']}★)"
            kb_rows.append([InlineKeyboardButton(lbl, callback_data=f"view:{b['id']}")])

        nav = []
        if page > 0:
            nav.append(InlineKeyboardButton("⬅️ Prev", callback_data=f"shelf:{status}:{page-1}"))
        if end_i < len(filtered):
            nav.append(InlineKeyboardButton("Next ➡️", callback_data=f"shelf:{status}:{page+1}"))
        if nav:
            kb_rows.append(nav)

        kb_rows.append([
            InlineKeyboardButton("➕ Add", callback_data=f"add_to:{status}"),
            InlineKeyboardButton("🏠 Menu", callback_data="main_menu"),
        ])
        await query.message.reply_text(
            f"**{titles[status]}** ({len(filtered)} books — Page {page+1})",
            reply_markup=InlineKeyboardMarkup(kb_rows),
            parse_mode="Markdown",
        )

    elif data == "scan_photo_mode":
        context.user_data.clear()
        context.user_data["awaiting"] = "ocr_photo_to_text"
        await query.message.reply_text(
            "📷 **Photo to Text (English & Persian)**\n"
            "Send a photo of a book page, quote, or note—I will extract the text in its original language.",
            parse_mode="Markdown",
        )
