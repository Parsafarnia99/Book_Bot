import asyncio
import base64
import io
import json
import logging
import os
import re
import shutil
import socket
import subprocess
import threading
import time
import zipfile
from datetime import datetime

import openpyxl
import requests
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Font, PatternFill
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

logging.basicConfig(
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# ================= CONFIGURATION =================
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_BOT_TOKEN", "YOUR_TELEGRAM_BOT_TOKEN")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "YOUR_GEMINI_API_KEY")
GEMINI_MODELS = [
    os.environ.get("GEMINI_MODEL", "gemini-3.8-flash"),
]
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("DATA_DIR", BASE_DIR)
DB_FILE = os.path.join(DATA_DIR, "books_library.json")
GROWTH_JSON_FILE = os.environ.get(
    "GROWTH_JSON_FILE", os.path.join(DATA_DIR, "personal_growth_books.json")
)
BACKUP_DIR = os.path.join(DATA_DIR, "backups")
COVERS_DIR = os.path.join(DATA_DIR, "covers")
QUOTE_PHOTOS_DIR = os.path.join(DATA_DIR, "quote_photos")

GITHUB_SYNC_BRANCH_DEFAULT = os.environ.get("GITHUB_SYNC_BRANCH", "main").strip() or "main"
GITHUB_BOOKS_SYNC_PATH_DEFAULT = (
    os.environ.get("GITHUB_BOOKS_SYNC_PATH", "personal_growth_books.json").strip().lstrip("/")
    or "personal_growth_books.json"
)

ROOM_PORT = 8000
ROOM_URL = f"http://localhost:{ROOM_PORT}/room.html"
ITEMS_PER_PAGE = 20
MAX_BACKUPS = 15
HTTP_HEADERS = {"User-Agent": "PersonalBookBot/1.0 (local-library-tracker)"}

STATUS_TO_GROWTH = {
    "read": "Finished",
    "reading": "Reading",
    "toread": "Want To Read",
}
# =================================================

os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(COVERS_DIR, exist_ok=True)
os.makedirs(QUOTE_PHOTOS_DIR, exist_ok=True)

ai_client = genai.Client(api_key=GEMINI_API_KEY)
_GITHUB_PUSH_LOCK = threading.Lock()


# ---------------- GITHUB SYNC HELPER ----------------
def get_github_books_sync_config() -> tuple[str, str, str, str]:
    """Resolves GitHub sync config dynamically (supports dedicated books env vars)."""
    token = (
        os.environ.get("GITHUB_BOOKS_SYNC_TOKEN")
        or os.environ.get("GITHUB_SYNC_TOKEN")
        or os.environ.get("GITHUB_TOKEN")
        or ""
    ).strip()
    repo = (
        os.environ.get("GITHUB_BOOKS_SYNC_REPO")
        or os.environ.get("GITHUB_SYNC_REPO")
        or os.environ.get("GITHUB_REPO")
        or ""
    ).strip()
    branch = (
        os.environ.get("GITHUB_BOOKS_SYNC_BRANCH")
        or os.environ.get("GITHUB_SYNC_BRANCH")
        or GITHUB_SYNC_BRANCH_DEFAULT
    ).strip() or "main"
    path = (
        os.environ.get("GITHUB_BOOKS_SYNC_PATH") or GITHUB_BOOKS_SYNC_PATH_DEFAULT
    ).strip().lstrip("/") or "personal_growth_books.json"
    return token, repo, branch, path


def push_json_to_github(
    payload: dict,
    file_path: str | None = None,
    commit_msg: str = "sync: update personal_growth_books.json",
    token: str | None = None,
    repo: str | None = None,
    branch: str | None = None,
) -> tuple[bool, str]:
    """Publishes a JSON payload to GitHub via Contents API with 409 SHA retry."""
    env_token, env_repo, env_branch, env_path = get_github_books_sync_config()
    tok = (token if token is not None else env_token).strip()
    rep = (repo if repo is not None else env_repo).strip()
    br = (branch if branch is not None else env_branch).strip() or "main"
    clean_path = ((file_path if file_path is not None else env_path) or "").strip().lstrip("/")

    if not tok:
        return False, "Missing GITHUB_BOOKS_SYNC_TOKEN / GITHUB_SYNC_TOKEN"
    if not rep:
        return False, "Missing GITHUB_BOOKS_SYNC_REPO / GITHUB_SYNC_REPO"
    if not clean_path:
        return False, "Missing target file path"

    url = f"https://api.github.com/repos/{rep}/contents/{clean_path}"
    headers = {
        "Authorization": f"Bearer {tok}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "PersonalGrowthBotSync/1.1",
    }

    content_str = json.dumps(payload, indent=2, ensure_ascii=False)
    b64_content = base64.b64encode(content_str.encode("utf-8")).decode("ascii")

    with _GITHUB_PUSH_LOCK:
        try:
            for attempt in range(2):
                sha = None
                get_resp = requests.get(url, headers=headers, params={"ref": br}, timeout=12)
                if get_resp.status_code == 200:
                    existing = get_resp.json()
                    sha = existing.get("sha")
                    existing_b64 = (existing.get("content") or "").replace("\n", "")
                    if existing_b64 == b64_content:
                        logger.info("[GitHub Sync Unchanged] %s:%s/%s", rep, br, clean_path)
                        return True, f"Already up to date on {rep}@{br}:{clean_path}"
                elif get_resp.status_code != 404:
                    msg = f"GET failed ({get_resp.status_code}): {get_resp.text[:200]}"
                    logger.warning("[GitHub Sync] %s %s", clean_path, msg)
                    return False, msg

                body = {
                    "message": commit_msg,
                    "content": b64_content,
                    "branch": br,
                }
                if sha:
                    body["sha"] = sha

                put_resp = requests.put(url, headers=headers, json=body, timeout=15)
                if put_resp.status_code in (200, 201):
                    logger.info("[GitHub Sync OK] %s:%s/%s", rep, br, clean_path)
                    return True, f"Pushed to {rep}@{br}:{clean_path}"

                if put_resp.status_code == 409 and attempt == 0:
                    logger.warning("[GitHub Sync 409 Conflict] Retrying %s", clean_path)
                    continue

                msg = f"PUT failed ({put_resp.status_code}): {put_resp.text[:200]}"
                logger.error("[GitHub Sync Error] %s %s", clean_path, msg)
                return False, msg

            return False, "Exhausted retries after 409 conflict"
        except Exception as e:
            logger.error("[GitHub Sync Exception] %s: %s", clean_path, e)
            return False, str(e)


def _schedule_github_push(payload: dict, commit_msg: str) -> None:
    """Schedule a non-blocking GitHub push if an asyncio loop is running."""
    _, _, _, path = get_github_books_sync_config()

    def _worker() -> None:
        push_json_to_github(payload=payload, file_path=path, commit_msg=commit_msg)

    try:
        loop = asyncio.get_running_loop()
        loop.create_task(asyncio.to_thread(_worker))
    except RuntimeError:
        _worker()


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


# ---------------- COVER & BACKUP MANAGEMENT ----------------
def get_cover_path(book_id: int) -> str:
    return os.path.join(COVERS_DIR, f"{book_id}.jpg")


def download_and_save_cover(book_id: int, cover_url: str, overwrite: bool = False) -> str:
    """Downloads a cover image to COVERS_DIR/<book_id>.jpg and returns its path or ''."""
    url = (cover_url or "").strip()
    if not book_id or not url:
        return ""
    os.makedirs(COVERS_DIR, exist_ok=True)
    out_path = get_cover_path(book_id)
    if os.path.exists(out_path) and os.path.getsize(out_path) >= 500 and not overwrite:
        return out_path

    try:
        resp = requests.get(url, headers=HTTP_HEADERS, timeout=15)
        resp.raise_for_status()
        if len(resp.content) < 500:
            return ""
        with open(out_path, "wb") as f:
            f.write(resp.content)
        return out_path
    except Exception as e:
        logger.warning("Cover download error for book %s: %s", book_id, e)
        return ""


def sync_all_book_covers(books: list[dict]) -> int:
    """Ensures covers are saved in order by book ID for all books with a cover_url."""
    saved_count = 0
    for b in sorted(books, key=lambda x: x.get("id", 0)):
        bid = b.get("id")
        c_url = (b.get("cover_url") or "").strip()
        if bid and c_url:
            path = download_and_save_cover(bid, c_url, overwrite=False)
            if path:
                saved_count += 1
    return saved_count


def build_personal_growth_payload(data: dict) -> dict:
    """Builds the simplified JSON payload for the Personal Growth website."""
    growth_books = []
    for b in data.get("books", []):
        title = (b.get("title") or "").strip()
        if not title:
            continue
        raw_status = (b.get("status") or "").strip().lower()
        growth_books.append({
            "title": title,
            "author": (b.get("authors") or "Unknown Author").strip(),
            "status": STATUS_TO_GROWTH.get(raw_status, "Want To Read"),
        })
    return {"books": growth_books}


def sync_personal_growth_json(
    data: dict,
    push_remote: bool = True,
    commit_msg: str = "sync: update personal_growth_books.json",
    blocking: bool = False,
) -> tuple[dict, tuple[bool, str] | None]:
    """Writes personal_growth_books.json and optionally pushes to GitHub."""
    payload = build_personal_growth_payload(data)
    os.makedirs(os.path.dirname(GROWTH_JSON_FILE), exist_ok=True)
    with open(GROWTH_JSON_FILE, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)

    base_growth = os.path.join(BASE_DIR, "personal_growth_books.json")
    if os.path.abspath(GROWTH_JSON_FILE) != os.path.abspath(base_growth):
        try:
            with open(base_growth, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=2, ensure_ascii=False)
        except OSError as e:
            logger.warning("Growth JSON mirror warning: %s", e)

    sync_result: tuple[bool, str] | None = None
    if push_remote:
        if blocking:
            _, _, _, path = get_github_books_sync_config()
            sync_result = push_json_to_github(
                payload=payload,
                file_path=path,
                commit_msg=commit_msg,
            )
        else:
            _schedule_github_push(payload=payload, commit_msg=commit_msg)
    return payload, sync_result


def build_growth_json_bytes(data: dict) -> io.BytesIO:
    """Returns personal_growth_books.json as an in-memory file for Telegram download."""
    payload = build_personal_growth_payload(data)
    buf = io.BytesIO(json.dumps(payload, indent=2, ensure_ascii=False).encode("utf-8"))
    buf.seek(0)
    buf.name = "personal_growth_books.json"
    return buf


def mirror_to_base_dir_if_needed(data: dict):
    """Keeps BASE_DIR/books_library.json and BASE_DIR/covers synced when DATA_DIR differs."""
    if os.path.abspath(DATA_DIR) == os.path.abspath(BASE_DIR):
        return
    try:
        local_db = os.path.join(BASE_DIR, "books_library.json")
        with open(local_db, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=4, ensure_ascii=False)

        local_covers = os.path.join(BASE_DIR, "covers")
        os.makedirs(local_covers, exist_ok=True)
        for b in data.get("books", []):
            bid = b.get("id")
            src_cov = get_cover_path(bid)
            if bid and os.path.exists(src_cov):
                shutil.copy2(src_cov, os.path.join(local_covers, f"{bid}.jpg"))
    except Exception as e:
        logger.warning("Mirror sync warning: %s", e)


def create_zip_backup_bytes(data: dict) -> io.BytesIO:
    """Builds a ZIP containing books_library.json, personal_growth_books.json, covers/, and quote_photos/."""
    buf = io.BytesIO()
    growth_payload = build_personal_growth_payload(data)
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "books_library.json",
            json.dumps(data, indent=4, ensure_ascii=False).encode("utf-8"),
        )
        zf.writestr(
            "personal_growth_books.json",
            json.dumps(growth_payload, indent=2, ensure_ascii=False).encode("utf-8"),
        )
        for b in sorted(data.get("books", []), key=lambda x: x.get("id", 0)):
            bid = b.get("id")
            cov_path = get_cover_path(bid)
            if bid and os.path.exists(cov_path):
                zf.write(cov_path, arcname=f"covers/{bid}.jpg")

        if os.path.isdir(QUOTE_PHOTOS_DIR):
            for fname in sorted(os.listdir(QUOTE_PHOTOS_DIR)):
                fpath = os.path.join(QUOTE_PHOTOS_DIR, fname)
                if os.path.isfile(fpath):
                    zf.write(fpath, arcname=f"quote_photos/{fname}")

    buf.seek(0)
    buf.name = f"books_backup_{datetime.now().strftime('%Y-%m-%d_%H-%M-%S')}.zip"
    return buf


def load_db():
    if not os.path.exists(DB_FILE):
        return {"books": []}
    with open(DB_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def save_db(
    data,
    create_backup: bool = True,
    push_remote: bool = True,
    commit_msg: str = "sync: update personal_growth_books.json",
):
    os.makedirs(os.path.dirname(DB_FILE), exist_ok=True)
    with open(DB_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=4, ensure_ascii=False)

    mirror_to_base_dir_if_needed(data)
    sync_personal_growth_json(data, push_remote=push_remote, commit_msg=commit_msg, blocking=False)

    if create_backup:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        zip_path = os.path.join(BACKUP_DIR, f"books_backup_{stamp}.zip")
        zip_bytes = create_zip_backup_bytes(data)
        with open(zip_path, "wb") as zf_out:
            zf_out.write(zip_bytes.getvalue())

        backups = sorted(
            [f for f in os.listdir(BACKUP_DIR) if f.endswith(".zip") or f.endswith(".json")],
            reverse=True,
        )
        for old_file in backups[MAX_BACKUPS:]:
            try:
                os.remove(os.path.join(BACKUP_DIR, old_file))
            except OSError:
                pass


def get_book_by_id(book_id):
    if book_id is None:
        return None
    db = load_db()
    for b in db["books"]:
        if b["id"] == book_id:
            return b
    return None


def set_selected_book(context: ContextTypes.DEFAULT_TYPE, bid: int | None):
    if bid is not None:
        context.user_data["active_book_id"] = bid
        context.user_data["target_book_id"] = bid


def get_selected_book_id(context: ContextTypes.DEFAULT_TYPE) -> int | None:
    raw = (
        context.user_data.get("target_book_id")
        or context.user_data.get("active_book_id")
        or context.user_data.get("quote_book_id")
        or context.user_data.get("selected_book_id")
    )
    try:
        return int(raw) if raw is not None else None
    except (ValueError, TypeError):
        return None


def remove_quote_photo_file(note: dict):
    photo_path = (note or {}).get("photo_path") or ""
    if photo_path and os.path.exists(photo_path):
        try:
            os.remove(photo_path)
        except OSError:
            pass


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
        logger.warning("Google Books search error: %s", e)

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
        logger.warning("Open Library search error: %s", e)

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
        logger.warning("Open Library description error: %s", e)
    return ""


# ---------------- GEMINI AI HELPERS ----------------
def call_gemini_with_fallback(contents, config=None) -> str:
    """Retries on temporary 503/429 spikes across configured Gemini models."""
    last_err = None
    attempts = []
    for m in GEMINI_MODELS:
        attempts.extend([m, m])

    for idx, model_name in enumerate(attempts):
        try:
            if config is not None:
                resp = ai_client.models.generate_content(
                    model=model_name, contents=contents, config=config
                )
            else:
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
    cfg = types.GenerateContentConfig(temperature=0.1)
    return call_gemini_with_fallback([image_part, prompt], config=cfg)


def ocr_book_photo(img_bytes: bytes) -> dict:
    """Extracts quote/passage text and optional page number from a photo (English or Persian)."""
    prompt = (
        "Examine this photo of a book page or passage (which may be in English or Persian/فارسی). "
        "Return ONLY valid JSON with keys: "
        '"text" (exact transcribed passage or quote, preserving original language/script), '
        '"page" (integer page number if clearly visible on the page, otherwise null).'
    )
    try:
        raw = call_gemini_with_fallback(
            [types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"), prompt],
            config=types.GenerateContentConfig(temperature=0.1),
        )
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
    raw = call_gemini_with_fallback(
        [types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg"), prompt],
        config=types.GenerateContentConfig(temperature=0.1),
    )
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


# ---------------- EXCEL EXPORT BUILDER ----------------
def build_library_excel_bytes() -> io.BytesIO:
    """Exports Read, Reading, To Read, All Books, and Full Quotes/Notes to an .xlsx workbook."""
    db = load_db()
    books = db.get("books", [])

    wb = openpyxl.Workbook()
    default_ws = wb.active

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    status_display = {"read": "Read", "reading": "Reading", "toread": "To Read"}

    def write_books_sheet(sheet_title: str, subset: list[dict]):
        ws = wb.create_sheet(title=sheet_title)
        headers = ["ID", "Title", "Author", "Status", "Rating", "Pages", "Current Page", "Language", "Quotes Count"]
        ws.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font

        for b in subset:
            ws.append([
                b.get("id"),
                b.get("title", ""),
                b.get("authors", ""),
                status_display.get(b.get("status", ""), b.get("status", "")),
                b.get("rating") if b.get("rating") is not None else "",
                b.get("page_count") or "",
                b.get("current_page") or 0,
                "Persian" if b.get("language") == "fa" else "English",
                len(b.get("notes", [])),
            ])

        ws.column_dimensions["A"].width = 8
        ws.column_dimensions["B"].width = 36
        ws.column_dimensions["C"].width = 24
        ws.column_dimensions["D"].width = 14
        ws.column_dimensions["E"].width = 10
        ws.column_dimensions["F"].width = 10
        ws.column_dimensions["G"].width = 14
        ws.column_dimensions["H"].width = 12
        ws.column_dimensions["I"].width = 14

    write_books_sheet("Read", [b for b in books if b.get("status") == "read"])
    write_books_sheet("Reading", [b for b in books if b.get("status") == "reading"])
    write_books_sheet("To Read", [b for b in books if b.get("status") == "toread"])
    write_books_sheet("All Books", books)

    q_ws = wb.create_sheet(title="Quotes & Notes")
    q_headers = ["Book ID", "Book Title", "Author", "Shelf", "Type", "Page", "Full Quote / Note"]
    q_ws.append(q_headers)
    for col_idx in range(1, len(q_headers) + 1):
        cell = q_ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    row_cursor = 2
    for b in books:
        for n in b.get("notes", []):
            q_ws.append([
                b.get("id"),
                b.get("title", ""),
                b.get("authors", ""),
                status_display.get(b.get("status", ""), b.get("status", "")),
                (n.get("type") or "note").capitalize(),
                n.get("page") if n.get("page") is not None else "",
                n.get("text", ""),
            ])
            text_cell = q_ws.cell(row=row_cursor, column=7)
            text_cell.alignment = Alignment(wrap_text=True, vertical="top")
            row_cursor += 1

    q_ws.column_dimensions["A"].width = 10
    q_ws.column_dimensions["B"].width = 30
    q_ws.column_dimensions["C"].width = 22
    q_ws.column_dimensions["D"].width = 12
    q_ws.column_dimensions["E"].width = 12
    q_ws.column_dimensions["F"].width = 10
    q_ws.column_dimensions["G"].width = 75

    wb.remove(default_ws)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    output.name = f"books_and_quotes_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    return output


def import_zip_backup_bytes(zip_bytes: bytes, default_status: str = "read") -> dict:
    """Imports books and matching cover/quote files from a ZIP backup."""
    db = load_db()
    existing_titles = {b["title"].strip().lower(): b for b in db["books"]}
    next_id = max([b.get("id", 0) for b in db["books"]], default=0) + 1

    imported_books = 0
    matched_covers = 0
    skipped_duplicates = 0

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        names = zf.namelist()
        json_member = next((n for n in names if n.endswith("books_library.json")), None)
        if not json_member:
            raise ValueError("ZIP file does not contain books_library.json")

        payload = json.loads(zf.read(json_member).decode("utf-8"))
        incoming_books = payload.get("books", []) if isinstance(payload, dict) else []

        cover_entries = {}
        for n in names:
            norm = n.replace("\\", "/")
            m = re.search(r"(?:^|/)covers/(\d+)\.(?:jpg|jpeg|png|webp)$", norm, flags=re.IGNORECASE)
            if m:
                cover_entries[int(m.group(1))] = n

        quote_entries = {}
        for n in names:
            norm = n.replace("\\", "/")
            m = re.search(r"(?:^|/)quote_photos/([^/]+)$", norm)
            if m:
                quote_entries[m.group(1)] = n

        for b in sorted(incoming_books, key=lambda x: x.get("id", 0)):
            title = (b.get("title") or "").strip()
            if not title:
                continue
            key = title.lower()
            if key in existing_titles:
                skipped_duplicates += 1
                continue

            old_id = b.get("id")
            new_id = next_id
            next_id += 1

            restored_notes = []
            for idx, n in enumerate(b.get("notes", [])):
                note_copy = dict(n)
                old_photo = note_copy.get("photo_path") or ""
                base_photo_name = os.path.basename(old_photo)
                if base_photo_name and base_photo_name in quote_entries:
                    new_q_name = f"{new_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{idx + 1}_{base_photo_name}"
                    new_q_path = os.path.join(QUOTE_PHOTOS_DIR, new_q_name)
                    with open(new_q_path, "wb") as qf:
                        qf.write(zf.read(quote_entries[base_photo_name]))
                    note_copy["photo_path"] = new_q_path
                else:
                    note_copy.pop("photo_path", None)
                restored_notes.append(note_copy)

            new_book = {
                "id": new_id,
                "title": title,
                "authors": b.get("authors") or "Unknown Author",
                "status": b.get("status") if b.get("status") in ("read", "reading", "toread") else default_status,
                "language": b.get("language") if b.get("language") in ("en", "fa") else detect_language(title),
                "page_count": b.get("page_count", 0) or 0,
                "current_page": b.get("current_page", 0) or 0,
                "rating": b.get("rating"),
                "cover_url": b.get("cover_url", ""),
                "summary": b.get("summary", ""),
                "last_recap": b.get("last_recap", ""),
                "last_checkpoint": b.get("last_checkpoint", ""),
                "checkpoints": list(b.get("checkpoints", [])),
                "notes": restored_notes,
            }

            cover_saved = False
            if old_id is not None and int(old_id) in cover_entries:
                cov_bytes = zf.read(cover_entries[int(old_id)])
                if len(cov_bytes) >= 500:
                    with open(get_cover_path(new_id), "wb") as cf:
                        cf.write(cov_bytes)
                    cover_saved = True
                    matched_covers += 1

            if not cover_saved and new_book["cover_url"]:
                if download_and_save_cover(new_id, new_book["cover_url"], overwrite=True):
                    matched_covers += 1

            db["books"].append(new_book)
            existing_titles[key] = new_book
            imported_books += 1

    save_db(db, commit_msg="sync: import ZIP backup")
    return {
        "imported_books": imported_books,
        "matched_covers": matched_covers,
        "skipped_duplicates": skipped_duplicates,
    }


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
            InlineKeyboardButton("📤 Export Excel", callback_data="export_excel"),
        ],
        [
            InlineKeyboardButton("📦 Export Zip", callback_data="export_zip"),
            InlineKeyboardButton("🌱 Growth JSON", callback_data="export_growth"),
        ],
        [
            InlineKeyboardButton("🏛 3D Book Room", callback_data="open_room"),
            InlineKeyboardButton("🔎 Theme Search", callback_data="theme_search_prompt"),
        ],
        [
            InlineKeyboardButton("🎯 Pick Next Book", callback_data="pick_next_menu"),
            InlineKeyboardButton("➕ Add Book", callback_data="add_book_prompt"),
        ],
        [
            InlineKeyboardButton("📥 Bulk Import", callback_data="bulk_import_menu"),
            InlineKeyboardButton("📷 Photo → Text (EN/FA)", callback_data="scan_photo_mode"),
        ],
        [
            InlineKeyboardButton("🗑 Clear Shelves", callback_data="clear_all_confirm"),
        ],
    ])


def book_detail_keyboard(book):
    bid = book["id"]
    status = book["status"]
    notes_count = len(book.get("notes", []))
    rows = []

    if status == "reading":
        rows.append([
            InlineKeyboardButton("🔖 Update Page", callback_data=f"upd_page:{bid}"),
            InlineKeyboardButton("🧠 Recap Up To Page", callback_data=f"recap:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📍 Checkpoint", callback_data=f"checkpoint:{bid}"),
            InlineKeyboardButton("✍️ Add Summary", callback_data=f"add_summary:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
            InlineKeyboardButton(f"💬 Quotes ({notes_count})", callback_data=f"book_quotes:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📷 Quote OCR", callback_data=f"ocr_photo:{bid}"),
            InlineKeyboardButton("📸 Quote Photo", callback_data=f"quote_photo:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
            InlineKeyboardButton("✅ Finish Book", callback_data=f"move:{bid}:read"),
        ])
    elif status == "read":
        rows.append([
            InlineKeyboardButton("🔄 Refresh Summary", callback_data=f"refresh_sum:{bid}"),
            InlineKeyboardButton("✍️ Add Summary", callback_data=f"add_summary:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
            InlineKeyboardButton(f"💬 Quotes ({notes_count})", callback_data=f"book_quotes:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📷 Quote OCR", callback_data=f"ocr_photo:{bid}"),
            InlineKeyboardButton("📸 Quote Photo", callback_data=f"quote_photo:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
        ])
    else:
        rows.append([
            InlineKeyboardButton("📖 Start Reading", callback_data=f"move:{bid}:reading"),
            InlineKeyboardButton("✅ Mark Read", callback_data=f"move:{bid}:read"),
        ])
        rows.append([
            InlineKeyboardButton("✍️ Add Summary", callback_data=f"add_summary:{bid}"),
            InlineKeyboardButton("⭐ Rate", callback_data=f"rate_menu:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
            InlineKeyboardButton(f"💬 Quotes ({notes_count})", callback_data=f"book_quotes:{bid}"),
        ])
        rows.append([
            InlineKeyboardButton("📷 Quote OCR", callback_data=f"ocr_photo:{bid}"),
            InlineKeyboardButton("📸 Quote Photo", callback_data=f"quote_photo:{bid}"),
        ])

    rows.append([
        InlineKeyboardButton("🖼 Set Cover Photo", callback_data=f"set_cover:{bid}"),
        InlineKeyboardButton("🌐 Auto-Fetch Cover", callback_data=f"fetch_cover:{bid}"),
    ])
    rows.append([
        InlineKeyboardButton("🌐 Lang EN/FA", callback_data=f"toggle_lang:{bid}"),
        InlineKeyboardButton("🗑 Delete Book", callback_data=f"delete:{bid}"),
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
        header += f"🔖 **Page:** {book.get('current_page', 0)}{tot} | 💬 **Quotes/Notes:** {notes_count}\n"
        if book.get("last_checkpoint"):
            header += f"📍 **Checkpoint:** {book['last_checkpoint']}\n"
        if book.get("summary"):
            header += f"\n📖 **Summary:**\n{book['summary'][:500]}\n"
        if book.get("last_recap"):
            header += f"\n🧠 **Recap (up to p. {book.get('current_page', 0)}):**\n{book['last_recap']}\n"
    elif book["status"] == "read":
        header += f"💬 **Quotes/Notes:** {notes_count}\n\n"
        header += f"📖 **Summary:**\n{book.get('summary', 'No summary yet.')}\n"
    else:
        if book.get("page_count"):
            header += f"📄 **Pages:** {book['page_count']}\n"
        if book.get("summary"):
            header += f"\nℹ️ {book['summary'][:450]}\n"

    if book.get("notes"):
        recent = book["notes"][-2:]
        notes_lines = []
        for n in recent:
            p_tag = f" (p.{n['page']})" if n.get("page") else ""
            if n.get("type") == "quote_photo":
                kind = "📸"
            elif n.get("type") == "quote":
                kind = "💬"
            else:
                kind = "🗒"
            snippet = " ".join((n.get("text") or "").splitlines())[:80]
            notes_lines.append(f"{kind}{p_tag}: {snippet}…")
        header += "\n**Latest Quotes/Notes** *(tap 💬 Quotes below to read full text)*:\n" + "\n".join(notes_lines)

    kb = book_detail_keyboard(book)
    local_cover = get_cover_path(bid)

    if len(header) <= 1000:
        if os.path.exists(local_cover) and os.path.getsize(local_cover) >= 500:
            try:
                with open(local_cover, "rb") as img_f:
                    await message_target.reply_photo(
                        photo=img_f, caption=header, reply_markup=kb, parse_mode="Markdown"
                    )
                return
            except Exception:
                pass
        if book.get("cover_url"):
            downloaded = download_and_save_cover(bid, book["cover_url"])
            if downloaded and os.path.exists(downloaded):
                try:
                    with open(downloaded, "rb") as img_f:
                        await message_target.reply_photo(
                            photo=img_f, caption=header, reply_markup=kb, parse_mode="Markdown"
                        )
                    return
                except Exception:
                    pass
            try:
                await message_target.reply_photo(
                    photo=book["cover_url"], caption=header, reply_markup=kb, parse_mode="Markdown"
                )
                return
            except Exception:
                pass

    await message_target.reply_text(header[:4000], reply_markup=kb, parse_mode="Markdown")


async def send_book_quotes_list(message_target, book: dict):
    bid = book["id"]
    notes = book.get("notes", [])
    if not notes:
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}")],
            [InlineKeyboardButton("📸 Add Quote Photo", callback_data=f"quote_photo:{bid}")],
            [InlineKeyboardButton("🔙 Back to Book", callback_data=f"view:{bid}")],
        ])
        await message_target.reply_text(
            f"No quotes or notes saved yet for **{book['title']}**.",
            reply_markup=kb,
            parse_mode="Markdown",
        )
        return

    lines = [f"💬 **Quotes & Notes — {book['title']}** ({len(notes)} total)\nTap a button below to open:\n"]
    kb_rows = []
    for idx, n in enumerate(notes):
        p_tag = f" (p.{n['page']})" if n.get("page") else ""
        if n.get("type") == "quote_photo":
            kind = "📸"
        elif n.get("type") == "quote":
            kind = "💬"
        else:
            kind = "🗒"
        preview = " ".join((n.get("text") or "").splitlines())[:65]
        lines.append(f"**{idx + 1}.** {kind}{p_tag}: {preview}")
        btn_label = f"{kind} #{idx + 1}{p_tag}: {preview[:25]}"
        kb_rows.append([InlineKeyboardButton(btn_label, callback_data=f"read_quote:{bid}:{idx}")])

    kb_rows.append([
        InlineKeyboardButton("📝 Add Note/Quote", callback_data=f"add_note:{bid}"),
        InlineKeyboardButton("📸 Quote Photo", callback_data=f"quote_photo:{bid}"),
    ])
    kb_rows.append([
        InlineKeyboardButton("🔙 Back to Book", callback_data=f"view:{bid}"),
    ])

    await message_target.reply_text(
        "\n".join(lines)[:4000],
        reply_markup=InlineKeyboardMarkup(kb_rows),
        parse_mode="Markdown",
    )


async def send_full_quote_detail(message_target, book: dict, idx: int):
    bid = book["id"]
    notes = book.get("notes", [])
    if idx < 0 or idx >= len(notes):
        await message_target.reply_text("⚠️ Quote not found.")
        return

    n = notes[idx]
    p_tag = f" • Page {n['page']}" if n.get("page") else ""
    if n.get("type") == "quote_photo":
        kind_label = "Quote Photo"
    elif n.get("type") == "quote":
        kind_label = "Quote"
    else:
        kind_label = "Note"
    full_text = n.get("text", "")

    header = f"📖 {book['title']} — {kind_label} #{idx + 1}{p_tag}"
    kb = InlineKeyboardMarkup([
        [
            InlineKeyboardButton("📚 All Book Quotes", callback_data=f"book_quotes:{bid}"),
            InlineKeyboardButton("🗑 Delete This Quote", callback_data=f"del_quote:{bid}:{idx}"),
        ],
        [InlineKeyboardButton("🔙 Back to Book", callback_data=f"view:{bid}")],
    ])

    photo_path = n.get("photo_path") or ""
    if photo_path and os.path.exists(photo_path):
        caption = f"{header}\n{full_text}" if full_text else header
        try:
            with open(photo_path, "rb") as img_f:
                await message_target.reply_photo(
                    photo=img_f,
                    caption=caption[:1000],
                    reply_markup=kb,
                )
            return
        except Exception:
            pass

    combined = f"{header}\n\n{full_text}" if full_text else header
    if len(combined) <= 4000:
        await message_target.reply_text(combined, reply_markup=kb)
    else:
        for start_i in range(0, len(combined), 3900):
            chunk = combined[start_i:start_i + 3900]
            is_last = (start_i + 3900) >= len(combined)
            await message_target.reply_text(chunk, reply_markup=kb if is_last else None)


async def finalize_and_save_book(message_target, context: ContextTypes.DEFAULT_TYPE, meta: dict, status: str):
    """Saves the book to books_library.json and syncs personal_growth_books.json."""
    db = load_db()
    new_id = max([b.get("id", 0) for b in db["books"]], default=0) + 1
    cover_url = (meta.get("cover_url") or "").strip()
    new_book = {
        "id": new_id,
        "title": meta["title"],
        "authors": meta.get("authors") or "Unknown Author",
        "status": status,
        "language": meta.get("language", "en"),
        "page_count": meta.get("page_count", 0),
        "current_page": 0,
        "rating": None,
        "cover_url": cover_url,
        "summary": meta.get("description", ""),
        "last_recap": "",
        "last_checkpoint": "",
        "checkpoints": [],
        "notes": [],
    }
    db["books"].append(new_book)
    if cover_url:
        download_and_save_cover(new_id, cover_url)
    save_db(db, commit_msg=f"books: add #{new_id} ({status})")
    set_selected_book(context, new_id)

    if status == "reading":
        context.user_data["awaiting"] = "update_page"
        await message_target.reply_text(
            f"✅ Added **{new_book['title']}** by *{new_book['authors']}*! Which **page number** are you on? (Send `0` if starting now)",
            parse_mode="Markdown",
        )
    else:
        await send_book_card(message_target, new_book)


# ---------------- EXCEL IMPORT HELPERS ----------------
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
    """Reads book sheets and optional 'Quotes & Notes' sheet from an .xlsx workbook."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    raw_headers = [str(h or "").strip().lower() for h in rows[0]]
    col_map = {}

    id_aliases = {"id", "book id", "شناسه"}
    title_aliases = {"title", "book", "book title", "name", "عنوان", "نام کتاب"}
    author_aliases = {"author", "authors", "writer", "نویسنده", "نویسندگان"}
    status_aliases = {"status", "shelf", "state", "وضعیت"}
    rating_aliases = {"rating", "stars", "score", "امتیاز"}
    pages_aliases = {"pages", "page_count", "page count", "length", "تعداد صفحات", "صفحات"}
    lang_aliases = {"language", "lang", "زبان"}
    notes_aliases = {"notes", "note", "quote", "quotes", "full quote / note", "یادداشت"}
    summary_aliases = {"summary", "synopsis", "description", "خلاصه"}

    for idx, h in enumerate(raw_headers):
        if h in id_aliases and "id" not in col_map:
            col_map["id"] = idx
        elif h in title_aliases:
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
        elif h in summary_aliases:
            col_map["summary"] = idx

    if "title" not in col_map:
        col_map["title"] = 0
        start_row = 0
    else:
        start_row = 1

    parsed = []
    by_title = {}
    by_id = {}

    for row in rows[start_row:]:
        if not row or col_map["title"] >= len(row):
            continue
        title = str(row[col_map["title"]] or "").strip()
        if not title:
            continue

        exp_id = None
        if "id" in col_map and col_map["id"] < len(row) and row[col_map["id"]] is not None:
            try:
                exp_id = int(float(str(row[col_map["id"]]).strip()))
            except ValueError:
                exp_id = None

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
        notes = [{"page": None, "type": "quote", "text": raw_note}] if raw_note else []

        raw_summary = str(row[col_map["summary"]] or "").strip() if "summary" in col_map and col_map["summary"] < len(row) else ""

        entry = {
            "exported_id": exp_id,
            "title": title,
            "author": author,
            "status": status,
            "rating": rating_val,
            "page_count": pages_val,
            "language": lang,
            "notes": notes,
            "summary": raw_summary,
        }
        parsed.append(entry)
        by_title[title.lower()] = entry
        if exp_id is not None:
            by_id[exp_id] = entry

    for sheet_name in wb.sheetnames:
        if sheet_name.strip().lower() == "quotes & notes":
            q_ws = wb[sheet_name]
            q_rows = list(q_ws.iter_rows(values_only=True))
            if len(q_rows) > 1:
                q_headers = [str(h or "").strip().lower() for h in q_rows[0]]
                q_map = {h: i for i, h in enumerate(q_headers) if h}
                id_i = q_map.get("book id", q_map.get("id"))
                title_i = q_map.get("book title", q_map.get("title"))
                type_i = q_map.get("type")
                page_i = q_map.get("page")
                text_i = q_map.get("full quote / note", q_map.get("quote", q_map.get("notes", q_map.get("note"))))

                for r in q_rows[1:]:
                    if not r or text_i is None or text_i >= len(r):
                        continue
                    q_text = str(r[text_i] or "").strip()
                    if not q_text:
                        continue

                    target_entry = None
                    if id_i is not None and id_i < len(r) and r[id_i] is not None:
                        try:
                            qid = int(float(str(r[id_i]).strip()))
                            target_entry = by_id.get(qid)
                        except ValueError:
                            pass
                    if not target_entry and title_i is not None and title_i < len(r) and r[title_i]:
                        target_entry = by_title.get(str(r[title_i]).strip().lower())

                    if target_entry is not None:
                        q_type = str(r[type_i] or "quote").strip().lower() if type_i is not None and type_i < len(r) else "quote"
                        if q_type not in ("quote", "note"):
                            q_type = "quote"
                        q_page = None
                        if page_i is not None and page_i < len(r) and r[page_i] is not None and str(r[page_i]).strip() != "":
                            try:
                                q_page = int(float(str(r[page_i]).strip()))
                            except ValueError:
                                q_page = None

                        existing_texts = {n.get("text", "").strip() for n in target_entry["notes"]}
                        if q_text not in existing_texts:
                            target_entry["notes"].append({
                                "page": q_page,
                                "type": q_type,
                                "text": q_text,
                            })

    return parsed

# ---------------- HANDLERS ----------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    saved_book_id = get_selected_book_id(context)
    context.user_data.clear()
    set_selected_book(context, saved_book_id)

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


async def export_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target = update.message or update.callback_query.message
    excel_file = build_library_excel_bytes()
    await target.reply_document(
        document=excel_file,
        caption="📤 Exported **Read**, **Reading**, **To Read**, **All Books**, and **Full Quotes & Notes** (.xlsx).",
        parse_mode="Markdown",
    )


async def export_zip_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target = update.message or update.callback_query.message
    db = load_db()
    sync_all_book_covers(db.get("books", []))
    zip_file = create_zip_backup_bytes(db)
    await target.reply_document(
        document=zip_file,
        caption="📦 Exported full backup (.zip) with **books_library.json**, **personal_growth_books.json**, **covers/**, and **quote_photos/**.",
        parse_mode="Markdown",
    )


async def sync_growth_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Force-pushes personal_growth_books.json to GitHub and reports exact status."""
    target = update.message or update.callback_query.message
    db = load_db()
    payload, result = await asyncio.to_thread(
        sync_personal_growth_json,
        db,
        True,
        "sync: manual /sync_growth from Book Bot",
        True,
    )
    ok, detail = result or (False, "Unknown sync status")
    icon = "✅" if ok else "❌"
    await target.reply_text(
        f"{icon} **GitHub Books Sync:** `{detail}`\nBooks in payload: **{len(payload['books'])}**",
        parse_mode="Markdown",
    )


async def export_growth_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target = update.message or update.callback_query.message
    db = load_db()
    payload, result = await asyncio.to_thread(
        sync_personal_growth_json,
        db,
        True,
        "sync: update personal_growth_books.json",
        True,
    )
    ok, detail = result or (False, "Not pushed")
    status_icon = "✅" if ok else "⚠️"
    growth_file = build_growth_json_bytes(db)
    count = len(payload.get("books", []))
    await target.reply_document(
        document=growth_file,
        caption=(
            f"🌱 Exported **`personal_growth_books.json`** ({count} books) for your Personal Growth website.\n"
            f"{status_icon} GitHub sync: `{detail}`\n"
            f"Your full archive (`books_library.json` with quotes, pages, and notes) remains unchanged."
        ),
        parse_mode="Markdown",
    )


async def room_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target = update.message or update.callback_query.message
    db = load_db()
    sync_all_book_covers(db.get("books", []))
    save_db(db, create_backup=False, push_remote=False)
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


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data

    if data == "main_menu":
        await start(update, context)

    elif data == "export_excel":
        await export_command(update, context)

    elif data == "export_zip":
        await export_zip_command(update, context)

    elif data == "export_growth":
        await export_growth_command(update, context)

    elif data == "open_room":
        await room_command(update, context)

    elif data.startswith("book_quotes:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        if not book:
            await query.message.reply_text("Book not found.")
            return
        await send_book_quotes_list(query.message, book)

    elif data.startswith("read_quote:"):
        _, bid_str, idx_str = data.split(":")
        bid, idx = int(bid_str), int(idx_str)
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        if not book:
            await query.message.reply_text("Book not found.")
            return
        await send_full_quote_detail(query.message, book, idx)

    elif data.startswith("del_quote:"):
        _, bid_str, idx_str = data.split(":")
        bid, idx = int(bid_str), int(idx_str)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                notes = b.setdefault("notes", [])
                if 0 <= idx < len(notes):
                    removed = notes.pop(idx)
                    remove_quote_photo_file(removed)
                target = b
        save_db(db, commit_msg=f"books: delete quote #{idx + 1} on #{bid}")
        if target:
            await query.message.reply_text("🗑 Quote deleted.")
            await send_book_quotes_list(query.message, target)

    elif data.startswith("add_summary:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "manual_summary"
        book = get_book_by_id(bid)
        current_sum = (book or {}).get("summary", "").strip()
        preview = f"\n\nCurrent summary:\n*{current_sum[:300]}*" if current_sum else ""
        await query.message.reply_text(
            f"✍️ Type or paste the **summary** you want to save for **{book['title'] if book else 'this book'}** (English or فارسی):{preview}",
            parse_mode="Markdown",
        )

    elif data.startswith("quote_photo:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "quote_photo"
        book = get_book_by_id(bid)
        await query.message.reply_text(
            f"📸 Send a **photo of a quote or page** to save with **{book['title'] if book else 'this book'}** "
            "(you can also add an optional caption).",
            parse_mode="Markdown",
        )

    elif data.startswith("bulk_excel:"):
        status = data.split(":")[1]
        context.user_data["awaiting"] = "bulk_excel_file"
        context.user_data["target_status"] = status
        await query.message.reply_text(
            f"📊 Send your **`.xlsx` Excel file** to import into **{status.upper()}**.\n"
            "Use a `Title` column (plus optional `Author`, `Status`, `Rating`, `Pages`, `Language`, `Notes`, `Summary`).",
            parse_mode="Markdown",
        )

    elif data == "bulk_zip_import":
        context.user_data["awaiting"] = "bulk_zip_file"
        await query.message.reply_text(
            "📦 Send your **`.zip` backup file** containing `books_library.json` and `covers/`.\n"
            "Each imported book will be matched with its cover image automatically.",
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
        saved_book_id = get_selected_book_id(context)
        context.user_data.clear()
        set_selected_book(context, saved_book_id)
        context.user_data["awaiting"] = "ocr_photo_to_text"
        await query.message.reply_text(
            "📷 **Photo to Text (English & Persian)**\n"
            "Send a photo of a book page, quote, or note—I will extract the text in its original language.",
            parse_mode="Markdown",
        )

    elif data == "save_ocr_quote":
        ocr_text = context.user_data.get("last_ocr_text", "").strip()
        bid = get_selected_book_id(context)
        if not ocr_text:
            await query.message.reply_text("⚠️ No scanned text found to save. Scan a photo first.")
            return

        db = load_db()
        if not db["books"]:
            await query.message.reply_text("⚠️ Your library has no books yet.", reply_markup=main_menu_keyboard())
            return

        if not bid:
            kb_rows = [
                [InlineKeyboardButton(b["title"][:42], callback_data=f"save_ocr_to:{b['id']}")]
                for b in db["books"][:15]
            ]
            kb_rows.append([InlineKeyboardButton("🏠 Main Menu", callback_data="main_menu")])
            await query.message.reply_text(
                "Choose which book to save this text as a quote/note on:",
                reply_markup=InlineKeyboardMarkup(kb_rows),
            )
            return

        set_selected_book(context, bid)
        context.user_data.pop("awaiting", None)
        context.user_data.pop("last_ocr_text", None)

        target = None
        new_idx = 0
        for b in db["books"]:
            if b["id"] == bid:
                notes = b.setdefault("notes", [])
                notes.append({
                    "page": b.get("current_page"),
                    "type": "quote",
                    "text": ocr_text,
                })
                new_idx = len(notes) - 1
                target = b
        save_db(db, commit_msg=f"books: save OCR quote on #{bid}")
        if target:
            kb = InlineKeyboardMarkup([
                [InlineKeyboardButton("📖 View Full Quote", callback_data=f"read_quote:{target['id']}:{new_idx}")],
                *book_detail_keyboard(target).inline_keyboard,
            ])
            await query.message.reply_text(
                f"📌 Saved scanned text as a quote on **{target['title']}**.",
                reply_markup=kb,
                parse_mode="Markdown",
            )
        else:
            await query.message.reply_text("⚠️ Selected book not found.", reply_markup=main_menu_keyboard())

    elif data.startswith("save_ocr_to:"):
        bid = int(data.split(":")[1])
        ocr_text = context.user_data.get("last_ocr_text", "").strip()
        set_selected_book(context, bid)
        context.user_data.pop("awaiting", None)
        if not ocr_text:
            book = get_book_by_id(bid)
            await query.message.reply_text(
                f"Selected **{book['title'] if book else 'book'}**.",
                reply_markup=book_detail_keyboard(book) if book else main_menu_keyboard(),
                parse_mode="Markdown",
            )
            return
        context.user_data.pop("last_ocr_text", None)
        db = load_db()
        target = None
        new_idx = 0
        for b in db["books"]:
            if b["id"] == bid:
                notes = b.setdefault("notes", [])
                notes.append({
                    "page": b.get("current_page"),
                    "type": "quote",
                    "text": ocr_text,
                })
                new_idx = len(notes) - 1
                target = b
        save_db(db, commit_msg=f"books: save OCR quote on #{bid}")
        if target:
            kb = InlineKeyboardMarkup([
                [InlineKeyboardButton("📖 View Full Quote", callback_data=f"read_quote:{target['id']}:{new_idx}")],
                *book_detail_keyboard(target).inline_keyboard,
            ])
            await query.message.reply_text(
                f"📌 Saved scanned text as a quote on **{target['title']}**.",
                reply_markup=kb,
                parse_mode="Markdown",
            )

    elif data.startswith("fetch_cover:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        if not book:
            await query.message.reply_text("Book not found.")
            return
        msg = await query.message.reply_text("🔍 Searching cover...")
        cands = search_book_candidates(f"{book['title']} {book['authors']}", max_results=3)
        found_url = next((c["cover_url"] for c in cands if c.get("cover_url")), "")
        if not found_url:
            await msg.edit_text("⚠️ No cover found automatically. You can tap **🖼 Set Cover Photo** to upload one.")
            return
        db = load_db()
        for b in db["books"]:
            if b["id"] == bid:
                b["cover_url"] = found_url
                download_and_save_cover(bid, found_url, overwrite=True)
                book = b
        save_db(db, push_remote=False)
        await msg.delete()
        await send_book_card(query.message, book)

    elif data == "clear_all_confirm":
        kb = InlineKeyboardMarkup([
            [
                InlineKeyboardButton("⚠️ Yes, Wipe All Shelves", callback_data="clear_all_execute"),
                InlineKeyboardButton("❌ Cancel", callback_data="main_menu"),
            ]
        ])
        await query.message.reply_text(
            "⚠️ **Clear all shelves?**\nThis removes every book from Reading, Read, and To Read (a ZIP backup is still saved in `backups/`).",
            reply_markup=kb,
            parse_mode="Markdown",
        )

    elif data == "clear_all_execute":
        context.user_data.clear()
        save_db({"books": []}, commit_msg="books: clear all shelves")
        await query.message.reply_text(
            "🧹 All shelves cleared. You can start adding books fresh!",
            reply_markup=main_menu_keyboard(),
        )

    elif data == "bulk_import_menu":
        kb = InlineKeyboardMarkup([
            [
                InlineKeyboardButton("📊 Excel → Read", callback_data="bulk_excel:read"),
                InlineKeyboardButton("📊 Excel → To Read", callback_data="bulk_excel:toread"),
            ],
            [
                InlineKeyboardButton("📋 Paste List → Read", callback_data="bulk_text:read"),
                InlineKeyboardButton("📋 Paste List → To Read", callback_data="bulk_text:toread"),
            ],
            [
                InlineKeyboardButton("📷 Shelf Photo → Read", callback_data="bulk_photo:read"),
                InlineKeyboardButton("📦 Import Zip Backup", callback_data="bulk_zip_import"),
            ],
            [InlineKeyboardButton("🏠 Main Menu", callback_data="main_menu")],
        ])
        await query.message.reply_text(
            "📥 **Bulk Import**\n\n"
            "• **Excel / Paste List / Shelf Photo:** Adds books and caches covers in `covers/`\n"
            "• **Import Zip Backup:** Restores books and matches their saved cover images",
            reply_markup=kb,
            parse_mode="Markdown",
        )

    elif data.startswith("bulk_text:"):
        status = data.split(":")[1]
        context.user_data["awaiting"] = "bulk_text_list"
        context.user_data["target_status"] = status
        await query.message.reply_text(
            f"📋 Paste your list for **{status.upper()}** (one book per line).\n"
            "Optional format: `Title - Author - Rating(1-5)`\n"
            "Example:\n`The Brothers Karamazov - Dostoevsky - 5`\n`بوف کور - صادق هدایت - 5`\n`Dune`",
            parse_mode="Markdown",
        )

    elif data.startswith("bulk_photo:"):
        status = data.split(":")[1]
        context.user_data["awaiting"] = "bulk_shelf_photo"
        context.user_data["target_status"] = status
        await query.message.reply_text(
            f"📷 Send a clear **photo of your bookshelf or stack of books** to add to **{status.upper()}**:",
            parse_mode="Markdown",
        )

    elif data.startswith("view:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        if not book:
            await query.message.reply_text("Book not found.")
            return
        await send_book_card(query.message, book)

    elif data == "add_book_prompt":
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("📖 Currently Reading", callback_data="add_to:reading")],
            [InlineKeyboardButton("✅ Already Read", callback_data="add_to:read")],
            [InlineKeyboardButton("🛒 Bought / To Read", callback_data="add_to:toread")],
            [InlineKeyboardButton("🏠 Cancel", callback_data="main_menu")],
        ])
        await query.message.reply_text("Choose a shelf:", reply_markup=kb)

    elif data.startswith("add_to:"):
        status = data.split(":")[1]
        context.user_data["awaiting"] = "new_book_title"
        context.user_data["target_status"] = status
        await query.message.reply_text("✍️ Send the **Book Title** (English or فارسی):", parse_mode="Markdown")

    elif data.startswith("pick_cand:"):
        choice = data.split(":")[1]
        status = context.user_data.get("target_status", "toread")
        candidates = context.user_data.get("pending_candidates", [])
        raw_title = context.user_data.get("pending_title", "Untitled")
        raw_author = context.user_data.get("pending_author", "") or "Unknown Author"
        context.user_data.clear()

        if choice == "exact":
            meta = {
                "title": raw_title,
                "authors": raw_author,
                "page_count": 0,
                "description": "",
                "cover_url": "",
                "language": detect_language(raw_title),
            }
        else:
            idx = int(choice)
            if idx >= len(candidates):
                await query.message.reply_text("⚠️ Selection expired. Please add the book again.")
                return
            meta = candidates[idx]
            if raw_author != "Unknown Author" and (not meta.get("authors") or meta["authors"] == "Unknown Author"):
                meta["authors"] = raw_author

        await finalize_and_save_book(query.message, context, meta, status)

    elif data == "retry_with_author":
        status = context.user_data.get("target_status", "toread")
        context.user_data.clear()
        context.user_data["awaiting"] = "new_book_title"
        context.user_data["target_status"] = status
        await query.message.reply_text(
            "✍️ Send the **Book Title** first:",
            parse_mode="Markdown",
        )

    elif data.startswith("upd_page:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "update_page"
        await query.message.reply_text("🔢 Enter the **page number** you are on:", parse_mode="Markdown")

    elif data.startswith("checkpoint:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "checkpoint_input"
        await query.message.reply_text(
            "📍 Send page and chapter/section note, e.g.:\n`142 - Finished Part II: The Harbor`",
            parse_mode="Markdown",
        )

    elif data.startswith("jump_page:"):
        _, bid_str, page_str = data.split(":")
        bid, new_page = int(bid_str), int(page_str)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["current_page"] = new_page
                target = b
        save_db(db, push_remote=False)
        if target:
            await query.message.reply_text(
                f"⏭ Bookmark jumped to **page {new_page}** for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif data.startswith("recap:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        if not book or book.get("current_page", 0) <= 0:
            await query.message.reply_text("⚠️ Update your current page first.")
            return
        msg = await query.message.reply_text("⏳ Generating spoiler-free recap...")
        recap = generate_progress_recap(
            book["title"],
            book["authors"],
            book["current_page"],
            book.get("page_count", 0),
            book.get("language", "en"),
            book.get("last_checkpoint", ""),
        )
        db = load_db()
        for b in db["books"]:
            if b["id"] == bid:
                b["last_recap"] = recap
        save_db(db, push_remote=False)
        await msg.edit_text(
            f"🧠 **{book['title']} — Recap (up to p. {book['current_page']}):**\n\n{recap}",
            reply_markup=book_detail_keyboard(book),
            parse_mode="Markdown",
        )

    elif data.startswith("refresh_sum:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        book = get_book_by_id(bid)
        msg = await query.message.reply_text("⏳ Updating book summary...")
        summary = generate_finished_summary(
            book["title"], book["authors"], book.get("summary", ""), book.get("language", "en")
        )
        db = load_db()
        for b in db["books"]:
            if b["id"] == bid:
                b["summary"] = summary
        save_db(db, push_remote=False)
        await msg.edit_text(
            f"📝 **{book['title']} — Summary:**\n\n{summary}",
            reply_markup=book_detail_keyboard(book),
            parse_mode="Markdown",
        )

    elif data.startswith("rate_menu:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        kb = InlineKeyboardMarkup([
            [
                InlineKeyboardButton("1⭐", callback_data=f"set_rate:{bid}:1"),
                InlineKeyboardButton("2⭐", callback_data=f"set_rate:{bid}:2"),
                InlineKeyboardButton("3⭐", callback_data=f"set_rate:{bid}:3"),
                InlineKeyboardButton("4⭐", callback_data=f"set_rate:{bid}:4"),
                InlineKeyboardButton("5⭐", callback_data=f"set_rate:{bid}:5"),
            ]
        ])
        await query.message.reply_text("Select your star rating:", reply_markup=kb)

    elif data.startswith("set_rate:"):
        _, bid_str, rating_str = data.split(":")
        bid, rating = int(bid_str), int(rating_str)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["rating"] = rating
                target = b
        save_db(db, push_remote=False)
        if target:
            await query.message.reply_text(
                f"Saved **{'⭐' * rating}** for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif data.startswith("add_note:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "note_text"
        await query.message.reply_text(
            "✍️ Type your note or quote.\nOptional: prefix with page like `p.84: your quote here`.",
            parse_mode="Markdown",
        )

    elif data.startswith("ocr_photo:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "ocr_photo"
        await query.message.reply_text(
            "📷 Send a **photo of the book page** to extract text and detect the page number.",
            parse_mode="Markdown",
        )

    elif data.startswith("set_cover:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        context.user_data["awaiting"] = "cover_photo"
        await query.message.reply_text(
            "🖼 Send a **photo of the book cover** to save it locally for this book.",
            parse_mode="Markdown",
        )

    elif data.startswith("toggle_lang:"):
        bid = int(data.split(":")[1])
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["language"] = "fa" if b.get("language") == "en" else "en"
                target = b
        save_db(db, push_remote=False)
        if target:
            await query.message.reply_text(
                f"🌐 Language set to **{'Persian (فارسی)' if target['language'] == 'fa' else 'English'}** for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif data == "theme_search_prompt":
        context.user_data["awaiting"] = "theme_search"
        await query.message.reply_text(
            "🔎 Ask a question or enter a theme across your library (e.g., *'Which books cover habits or decision-making?'*):",
            parse_mode="Markdown",
        )

    elif data == "pick_next_menu":
        kb = InlineKeyboardMarkup([
            [
                InlineKeyboardButton("🇬🇧 English", callback_data="pick_next:English"),
                InlineKeyboardButton("🇮🇷 Persian (فارسی)", callback_data="pick_next:Persian (فارسی)"),
            ],
            [
                InlineKeyboardButton("⚡ Shorter Reads", callback_data="pick_next:Shorter book (< 260 pages)"),
                InlineKeyboardButton("📚 Deep / Longer", callback_data="pick_next:Longer / in-depth book"),
            ],
            [InlineKeyboardButton("✨ Best Match for My Taste", callback_data="pick_next:Best match based on my top-rated books")],
        ])
        await query.message.reply_text("🎯 **What Should I Read Next?** Pick a filter:", reply_markup=kb, parse_mode="Markdown")

    elif data.startswith("pick_next:"):
        criteria = data.split(":", 1)[1]
        db = load_db()
        to_read = [b for b in db["books"] if b["status"] == "toread"]
        if not to_read:
            await query.message.reply_text("Your **To Read** shelf is empty.", reply_markup=main_menu_keyboard(), parse_mode="Markdown")
            return
        read_books = [b for b in db["books"] if b["status"] == "read"]
        msg = await query.message.reply_text("🎯 Ranking your To Read shelf...")
        try:
            result = smart_next_book_pick(to_read, read_books, criteria)
            await msg.edit_text(result[:4000], reply_markup=main_menu_keyboard(), parse_mode="Markdown")
        except Exception as e:
            await msg.edit_text(
                f"⚠️ Couldn't pick right now (Gemini busy/error: `{e}`). Try again in a moment.",
                reply_markup=main_menu_keyboard(),
                parse_mode="Markdown",
            )

    elif data == "stats_menu":
        db = load_db()
        books = db["books"]
        read_b = [b for b in books if b["status"] == "read"]
        reading_b = [b for b in books if b["status"] == "reading"]
        toread_b = [b for b in books if b["status"] == "toread"]

        pages_finished = sum(b.get("page_count") or 0 for b in read_b)
        pages_in_progress = sum(b.get("current_page") or 0 for b in reading_b)
        total_pages_read = pages_finished + pages_in_progress

        fa_count = sum(1 for b in books if b.get("language") == "fa")
        en_count = sum(1 for b in books if b.get("language", "en") == "en")

        rated = [b["rating"] for b in books if b.get("rating")]
        avg_rating = f"{sum(rated)/len(rated):.1f} / 5" if rated else "N/A"

        top_books = sorted([b for b in read_b if b.get("rating")], key=lambda x: x["rating"], reverse=True)[:3]
        top_str = "\n".join(f"• {b['title']} ({'⭐' * b['rating']})" for b in top_books) or "• None rated yet"

        stats_text = (
            f"📊 **Reading Stats & Wrapped**\n\n"
            f"• **Finished:** {len(read_b)} | **Reading:** {len(reading_b)} | **To Read:** {len(toread_b)}\n"
            f"• **Pages Read (est.):** {total_pages_read:,}\n"
            f"• **Languages:** {en_count} English, {fa_count} Persian (فارسی)\n"
            f"• **Average Rating:** {avg_rating}\n\n"
            f"🏆 **Top-Rated Finished Books:**\n{top_str}"
        )
        await query.message.reply_text(stats_text, reply_markup=main_menu_keyboard(), parse_mode="Markdown")

    elif data.startswith("move:"):
        _, bid_str, new_status = data.split(":")
        bid = int(bid_str)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["status"] = new_status
                if new_status == "read" and not b.get("summary"):
                    b["summary"] = generate_finished_summary(
                        b["title"], b["authors"], b.get("summary", ""), b.get("language", "en")
                    )
                target = b
        save_db(db, commit_msg=f"books: move #{bid} to {new_status}")
        if target:
            await query.message.reply_text(
                f"✅ Moved **{target['title']}** to **{new_status.upper()}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif data.startswith("delete:"):
        bid = int(data.split(":")[1])
        if get_selected_book_id(context) == bid:
            context.user_data.pop("active_book_id", None)
            context.user_data.pop("target_book_id", None)
        db = load_db()
        for b in db["books"]:
            if b["id"] == bid:
                for n in b.get("notes", []):
                    remove_quote_photo_file(n)
        db["books"] = [b for b in db["books"] if b["id"] != bid]
        local_cover = get_cover_path(bid)
        if os.path.exists(local_cover):
            try:
                os.remove(local_cover)
            except OSError:
                pass
        save_db(db, commit_msg=f"books: delete #{bid}")
        await query.message.reply_text("🗑 Book removed.", reply_markup=main_menu_keyboard())


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    state = context.user_data.get("awaiting")
    bid = get_selected_book_id(context)

    photo_obj = update.message.photo[-1]
    tg_file = await photo_obj.get_file()
    img_bytes = bytes(await tg_file.download_as_bytearray())

    if state == "ocr_photo_to_text":
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)

        status_msg = await update.message.reply_text("🔍 Scanning photo (EN / FA)...")
        try:
            extracted = extract_bilingual_text_from_image(img_bytes, mime_type="image/jpeg")
        except Exception as e:
            await status_msg.edit_text(f"⚠️ Could not read text from photo: {e}")
            return

        if not extracted:
            await status_msg.edit_text("⚠️ No readable English or Persian text found in that photo.")
            return

        context.user_data["last_ocr_text"] = extracted
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("📌 Save as Quote / Note", callback_data="save_ocr_quote")],
            [InlineKeyboardButton("🏠 Main Menu", callback_data="main_menu")],
        ])

        await status_msg.delete()
        for i in range(0, len(extracted), 3900):
            chunk = extracted[i:i + 3900]
            is_last = (i + 3900) >= len(extracted)
            await update.message.reply_text(
                chunk,
                reply_markup=kb if is_last else None,
            )
        return

    if state == "quote_photo":
        if not bid:
            await update.message.reply_text(
                "⚠️ No book was selected. Open a book first, then tap **📸 Quote Photo**."
            )
            return
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)

        caption_text = (update.message.caption or "").strip()
        page_val = None
        clean_text = caption_text
        if caption_text:
            m = re.match(r"^(?:p\.?|page\s*)(\d+)\s*[:\-]\s*(.*)$", caption_text, flags=re.IGNORECASE | re.DOTALL)
            if m:
                page_val = int(m.group(1))
                clean_text = (m.group(2) or "").strip()

        db = load_db()
        target = None
        new_idx = 0
        for b in db["books"]:
            if b["id"] == bid:
                page_val = page_val or b.get("current_page")
                notes = b.setdefault("notes", [])
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                photo_filename = f"{bid}_{stamp}_{len(notes) + 1}.jpg"
                photo_path = os.path.join(QUOTE_PHOTOS_DIR, photo_filename)
                with open(photo_path, "wb") as f:
                    f.write(img_bytes)

                notes.append({
                    "page": page_val,
                    "type": "quote_photo",
                    "photo_path": photo_path,
                    "text": clean_text or "Photo quote",
                })
                new_idx = len(notes) - 1
                target = b
        save_db(db, commit_msg=f"books: add quote photo on #{bid}")

        if target:
            kb = InlineKeyboardMarkup([
                [InlineKeyboardButton("📸 View Saved Quote Photo", callback_data=f"read_quote:{bid}:{new_idx}")],
                *book_detail_keyboard(target).inline_keyboard,
            ])
            await update.message.reply_text(
                f"📸 Saved quote photo on **{target['title']}**.",
                reply_markup=kb,
                parse_mode="Markdown",
            )
        return

    if state == "bulk_shelf_photo":
        target_status = context.user_data.get("target_status") or context.user_data.get("shelf_status") or "reading"
        context.user_data.pop("awaiting", None)
        msg = await update.message.reply_text("🔍 Scanning bookshelf spines with Gemini Vision...")
        try:
            detected = extract_books_from_shelf_photo(img_bytes)
        except Exception as e:
            await msg.edit_text(f"⚠️ Could not scan shelf photo ({e}). Try a closer photo.")
            return

        if not detected:
            await msg.edit_text("⚠️ No readable book spines detected. Try better lighting or a closer angle.")
            return

        db = load_db()
        existing_titles = {b["title"].strip().lower() for b in db["books"]}
        next_id = max([b.get("id", 0) for b in db["books"]], default=0) + 1
        added_lines = []

        for item in detected:
            q = f"{item['title']} {item['author']}".strip()
            cands = search_book_candidates(q, max_results=1)
            meta = cands[0] if cands else {
                "title": item["title"],
                "authors": item["author"] or "Unknown Author",
                "page_count": 0,
                "description": "",
                "cover_url": "",
                "language": item["language"],
            }
            if meta["title"].strip().lower() in existing_titles:
                continue
            existing_titles.add(meta["title"].strip().lower())

            cover_url = (meta.get("cover_url") or "").strip()
            db["books"].append({
                "id": next_id,
                "title": meta["title"],
                "authors": meta["authors"],
                "status": target_status,
                "language": meta["language"],
                "page_count": meta["page_count"],
                "current_page": 0,
                "rating": None,
                "cover_url": cover_url,
                "summary": meta["description"],
                "last_recap": "",
                "last_checkpoint": "",
                "checkpoints": [],
                "notes": [],
            })
            if cover_url:
                download_and_save_cover(next_id, cover_url)
            added_lines.append(f"• {meta['title']} — *{meta['authors']}*")
            next_id += 1

        save_db(db, commit_msg=f"books: import {len(added_lines)} from shelf photo")
        preview = "\n".join(added_lines[:25]) or "All detected books were already in your library."
        await msg.edit_text(
            f"✅ **Imported {len(added_lines)} books** to **{target_status.upper()}**:\n\n{preview}",
            reply_markup=main_menu_keyboard(),
            parse_mode="Markdown",
        )
        return

    if state == "cover_photo":
        if not bid:
            await update.message.reply_text(
                "⚠️ No book was selected. Please open a book first and try setting the cover again."
            )
            return
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        os.makedirs(COVERS_DIR, exist_ok=True)
        save_path = get_cover_path(bid)
        with open(save_path, "wb") as f:
            f.write(img_bytes)
        db = load_db()
        for b in db["books"]:
            if b["id"] == bid:
                b["cover_url"] = f"covers/{bid}.jpg"
        save_db(db, push_remote=False)
        book = get_book_by_id(bid)
        await update.message.reply_text(
            f"🖼 Saved custom cover photo for **{book['title']}**.",
            reply_markup=book_detail_keyboard(book),
            parse_mode="Markdown",
        )
        return

    if state == "ocr_photo":
        if not bid:
            await update.message.reply_text(
                "⚠️ No book was selected for this quote. Please open a book first and try scanning the quote again."
            )
            return
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        msg = await update.message.reply_text("🔍 Extracting quote and page number from photo...")
        try:
            ocr = ocr_book_photo(img_bytes)
        except Exception as e:
            await msg.edit_text(f"⚠️ Could not extract quote from photo: {e}")
            return

        extracted_text = ocr["text"]
        detected_page = ocr["page"]

        db = load_db()
        target = None
        prev_page = 0
        new_idx = 0
        for b in db["books"]:
            if b["id"] == bid:
                prev_page = b.get("current_page") or 0
                notes = b.setdefault("notes", [])
                notes.append({
                    "page": detected_page or prev_page,
                    "type": "quote",
                    "text": extracted_text,
                })
                new_idx = len(notes) - 1
                target = b
        save_db(db, commit_msg=f"books: save photo OCR quote on #{bid}")

        buttons = []
        if target:
            buttons.append([InlineKeyboardButton("📖 View Full Quote", callback_data=f"read_quote:{bid}:{new_idx}")])

        page_note = ""
        if detected_page and target and target["status"] == "reading" and detected_page > prev_page:
            page_note = f"\n🔖 Detected **page {detected_page}** (you were on p. {prev_page})"
            buttons.append([
                InlineKeyboardButton(
                    f"⏭ Jump Bookmark to p. {detected_page}",
                    callback_data=f"jump_page:{bid}:{detected_page}",
                )
            ])
        elif detected_page:
            page_note = f"\n🔖 Detected **page {detected_page}**"

        if target:
            for row in book_detail_keyboard(target).inline_keyboard:
                buttons.append(row)

        await msg.edit_text(
            f"💬 **Saved Quote from Photo:**\n{extracted_text}{page_note}",
            reply_markup=InlineKeyboardMarkup(buttons) if buttons else None,
            parse_mode="Markdown",
        )
        return

    await update.message.reply_text(
        "📷 Send a photo after choosing an action from the menu (like **Photo → Text (EN/FA)**, **📸 Quote Photo**, **📷 Quote OCR**, **Scan Shelf**, or **Set Cover**)."
    )


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    state = context.user_data.get("awaiting")
    text = update.message.text.strip()

    if state == "new_book_title":
        title_input = text.strip()
        split_match = re.match(r"^(.*?)\s+(?:[-–—|]|\bby\b)\s+(.+)$", title_input, flags=re.IGNORECASE)
        if split_match:
            parsed_title = split_match.group(1).strip()
            parsed_author = split_match.group(2).strip()
            context.user_data["pending_title"] = parsed_title
            context.user_data["pending_author"] = parsed_author
            context.user_data["awaiting"] = "confirm_book_choice"
            candidates = search_book_candidates(f"{parsed_title} {parsed_author}", max_results=5)
            context.user_data["pending_candidates"] = candidates
        else:
            context.user_data["pending_title"] = title_input
            context.user_data["awaiting"] = "new_book_author"
            await update.message.reply_text(
                f"✍️ Title: **{title_input}**\nNow send the **Author's name** (or send `-` if unknown):",
                parse_mode="Markdown",
            )
            return

        kb_rows = []
        for idx, c in enumerate(candidates):
            pages_tag = f" · {c['page_count']}p" if c.get("page_count") else ""
            btn_label = f"{c['title'][:30]} — {c['authors'][:22]}{pages_tag}"
            kb_rows.append([InlineKeyboardButton(btn_label, callback_data=f"pick_cand:{idx}")])

        kb_rows.append([
            InlineKeyboardButton("✍️ Edit Title & Author", callback_data="retry_with_author"),
            InlineKeyboardButton("📌 Use My Title & Author", callback_data="pick_cand:exact"),
        ])
        kb_rows.append([InlineKeyboardButton("❌ Cancel", callback_data="main_menu")])

        header_text = (
            "🤔 **Do you mean one of these?**"
            if candidates
            else f"⚠️ No catalog match found for **{parsed_title}** (*{parsed_author}*)."
        )
        await update.message.reply_text(
            header_text,
            reply_markup=InlineKeyboardMarkup(kb_rows),
            parse_mode="Markdown",
        )

    elif state == "new_book_author":
        raw_title = context.user_data.get("pending_title", "Untitled").strip()
        raw_author = "" if text.strip() in ("-", "unknown", "?") else text.strip()
        context.user_data["pending_author"] = raw_author
        context.user_data["awaiting"] = "confirm_book_choice"

        msg = await update.message.reply_text("🔍 Searching matching books...")
        query = f"{raw_title} {raw_author}".strip()
        candidates = search_book_candidates(query, max_results=5)
        context.user_data["pending_candidates"] = candidates

        kb_rows = []
        for idx, c in enumerate(candidates):
            pages_tag = f" · {c['page_count']}p" if c.get("page_count") else ""
            btn_label = f"{c['title'][:30]} — {c['authors'][:22]}{pages_tag}"
            kb_rows.append([InlineKeyboardButton(btn_label, callback_data=f"pick_cand:{idx}")])

        kb_rows.append([
            InlineKeyboardButton("✍️ Edit Title & Author", callback_data="retry_with_author"),
            InlineKeyboardButton("📌 Use My Title & Author", callback_data="pick_cand:exact"),
        ])
        kb_rows.append([InlineKeyboardButton("❌ Cancel", callback_data="main_menu")])

        header_text = (
            "🤔 **Do you mean one of these?**"
            if candidates
            else f"⚠️ No catalog match found for **{raw_title}** (*{raw_author or 'Unknown Author'}*)."
        )
        await msg.edit_text(
            header_text,
            reply_markup=InlineKeyboardMarkup(kb_rows),
            parse_mode="Markdown",
        )

    elif state == "manual_summary":
        bid = get_selected_book_id(context)
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["summary"] = text
                target = b
        save_db(db, push_remote=False)
        if target:
            await update.message.reply_text(
                f"📖 Saved your custom summary for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )
        else:
            await update.message.reply_text("⚠️ Book not found.", reply_markup=main_menu_keyboard())

    elif state == "update_page":
        bid = get_selected_book_id(context)
        if not text.isdigit():
            await update.message.reply_text("⚠️ Send a valid page number (e.g., `120`).", parse_mode="Markdown")
            return
        page_num = int(text)
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["current_page"] = page_num
                target = b
        save_db(db, push_remote=False)
        if target:
            await update.message.reply_text(
                f"🔖 Bookmark saved at **page {page_num}** for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif state == "bulk_text_list":
        target_status = context.user_data.get("target_status", "read")
        context.user_data.pop("awaiting", None)
        raw_lines = [ln.strip(" •-*0123456789.)\t ") for ln in text.splitlines() if ln.strip()]
        if not raw_lines:
            await update.message.reply_text("⚠️ No lines detected.")
            return

        msg = await update.message.reply_text(f"⏳ Importing {len(raw_lines)} books (matching titles & covers)...")
        db = load_db()
        existing_titles = {b["title"].strip().lower() for b in db["books"]}
        next_id = max([b.get("id", 0) for b in db["books"]], default=0) + 1
        imported = 0

        for line in raw_lines:
            parts = [p.strip() for p in re.split(r"\s*[-–—|]\s*", line) if p.strip()]
            rating_val = None
            if len(parts) >= 2 and parts[-1].isdigit() and 1 <= int(parts[-1]) <= 5:
                rating_val = int(parts.pop())

            title_part = parts[0]
            author_part = parts[1] if len(parts) >= 2 else ""
            search_q = f"{title_part} {author_part}".strip()

            cands = search_book_candidates(search_q, max_results=1)
            meta = cands[0] if cands else {
                "title": title_part,
                "authors": author_part or "Unknown Author",
                "page_count": 0,
                "description": "",
                "cover_url": "",
                "language": detect_language(title_part),
            }
            if meta["title"].strip().lower() in existing_titles:
                continue
            existing_titles.add(meta["title"].strip().lower())

            cover_url = (meta.get("cover_url") or "").strip()
            db["books"].append({
                "id": next_id,
                "title": meta["title"],
                "authors": meta["authors"],
                "status": target_status,
                "language": meta["language"],
                "page_count": meta["page_count"],
                "current_page": 0,
                "rating": rating_val,
                "cover_url": cover_url,
                "summary": meta["description"],
                "last_recap": "",
                "last_checkpoint": "",
                "checkpoints": [],
                "notes": [],
            })
            if cover_url:
                download_and_save_cover(next_id, cover_url)
            next_id += 1
            imported += 1

        save_db(db, commit_msg=f"books: bulk import {imported} ({target_status})")
        await msg.edit_text(
            f"✅ Imported **{imported}** new books into **{target_status.upper()}** (duplicates skipped automatically).",
            reply_markup=main_menu_keyboard(),
            parse_mode="Markdown",
        )

    elif state == "checkpoint_input":
        bid = get_selected_book_id(context)
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        m = re.match(r"^\s*(\d+)\s*[-–—:|]\s*(.+)$", text)
        if m:
            cp_page = int(m.group(1))
            cp_label = m.group(2).strip()
        elif text.isdigit():
            cp_page = int(text)
            cp_label = f"Page {cp_page} checkpoint"
        else:
            await update.message.reply_text(
                "⚠️ Use format `142 - Chapter 5 ended` or just a page number.",
                parse_mode="Markdown",
            )
            return

        db = load_db()
        target = None
        for b in db["books"]:
            if b["id"] == bid:
                b["current_page"] = cp_page
                b["last_checkpoint"] = cp_label
                b.setdefault("checkpoints", []).append({
                    "page": cp_page,
                    "label": cp_label,
                    "saved_at": datetime.now().isoformat(timespec="seconds"),
                })
                target = b
        save_db(db, push_remote=False)
        if target:
            await update.message.reply_text(
                f"📍 Saved checkpoint at **p. {cp_page}** (*{cp_label}*) for **{target['title']}**.",
                reply_markup=book_detail_keyboard(target),
                parse_mode="Markdown",
            )

    elif state == "note_text":
        bid = get_selected_book_id(context)
        context.user_data.pop("awaiting", None)
        set_selected_book(context, bid)
        page_val = None
        clean_note = text
        m = re.match(r"^(?:p\.?|page\s*)(\d+)\s*[:\-]\s*(.+)$", text, flags=re.IGNORECASE | re.DOTALL)
        if m:
            page_val = int(m.group(1))
            clean_note = (m.group(2) or "").strip()

        db = load_db()
        target = None
        new_idx = 0
        for b in db["books"]:
            if b["id"] == bid:
                page_val = page_val or b.get("current_page")
                notes = b.setdefault("notes", [])
                notes.append({
                    "page": page_val,
                    "type": "quote",
                    "text": clean_note,
                })
                new_idx = len(notes) - 1
                target = b
        save_db(db, commit_msg=f"books: add note on #{bid}")
        if target:
            kb = InlineKeyboardMarkup([
                [InlineKeyboardButton("📖 View Full Quote", callback_data=f"read_quote:{target['id']}:{new_idx}")],
                *book_detail_keyboard(target).inline_keyboard,
            ])
            await update.message.reply_text(
                f"📝 Saved quote/note on **{target['title']}**.",
                reply_markup=kb,
                parse_mode="Markdown",
            )

    elif state == "theme_search":
        context.user_data.pop("awaiting", None)
        db = load_db()
        if not db["books"]:
            await update.message.reply_text("Your library is empty.", reply_markup=main_menu_keyboard())
            return
        msg = await update.message.reply_text("🔎 Searching across your summaries, ratings, and notes...")
        try:
            answer = cross_book_theme_search(db["books"], text)
            await msg.edit_text(answer[:4000], reply_markup=main_menu_keyboard(), parse_mode="Markdown")
        except Exception as e:
            await msg.edit_text(
                f"⚠️ Search hit an error ({e}). Please try again.",
                reply_markup=main_menu_keyboard(),
            )

    else:
        await update.message.reply_text("Use the menu buttons below:", reply_markup=main_menu_keyboard())


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logger.exception("Unhandled bot error: %s", context.error)
    if isinstance(context.user_data, dict):
        context.user_data.pop("awaiting", None)
    if isinstance(update, Update) and update.effective_message:
        try:
            await update.effective_message.reply_text(
                "⚠️ Something went wrong processing that action. Please try again.",
                reply_markup=main_menu_keyboard(),
            )
        except Exception:
            pass


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    state = context.user_data.get("awaiting")
    default_status = context.user_data.get("target_status", "read")
    doc = update.message.document
    filename = (doc.file_name or "").lower()

    if state == "bulk_zip_file" or filename.endswith(".zip"):
        if not filename.endswith(".zip"):
            await update.message.reply_text("⚠️ Please send a valid **`.zip`** backup file.", parse_mode="Markdown")
            return
        context.user_data.pop("awaiting", None)
        tg_file = await doc.get_file()
        zip_bytes = bytes(await tg_file.download_as_bytearray())
        msg = await update.message.reply_text("📦 Importing ZIP backup and matching covers...")
        try:
            res = import_zip_backup_bytes(zip_bytes, default_status=default_status)
            await msg.edit_text(
                f"✅ **ZIP Import Complete**\n"
                f"• **Books Added:** {res['imported_books']}\n"
                f"• **Covers Matched:** {res['matched_covers']}\n"
                f"• **Duplicates Skipped:** {res['skipped_duplicates']}",
                reply_markup=main_menu_keyboard(),
                parse_mode="Markdown",
            )
        except Exception as e:
            await msg.edit_text(f"⚠️ Could not import ZIP backup: {e}", reply_markup=main_menu_keyboard())
        return

    if state != "bulk_excel_file":
        await update.message.reply_text(
            "Tap **📥 Bulk Import** first, then send your **`.xlsx`** or **`.zip`** file.",
            parse_mode="Markdown",
        )
        return

    if not filename.endswith(".xlsx"):
        await update.message.reply_text("⚠️ Please send a valid **`.xlsx`** Excel file.", parse_mode="Markdown")
        return

    tg_file = await doc.get_file()
    file_bytes = bytes(await tg_file.download_as_bytearray())
    context.user_data.pop("awaiting", None)

    msg = await update.message.reply_text("📊 Importing Excel spreadsheet...")
    try:
        entries = parse_excel_books(file_bytes, default_status=default_status)
    except Exception as e:
        await msg.edit_text(f"⚠️ Could not read Excel file: {e}")
        return

    if not entries:
        await msg.edit_text("⚠️ No book titles found in that Excel file.")
        return

    db = load_db()
    existing_titles = {b["title"].strip().lower() for b in db["books"]}
    next_id = max([b.get("id", 0) for b in db["books"]], default=0) + 1
    imported = 0
    skipped = 0

    for item in entries:
        final_title = item["title"].strip()
        key = final_title.lower()
        if key in existing_titles:
            skipped += 1
            continue
        existing_titles.add(key)

        final_author = item["author"].strip() if item.get("author") else "Unknown Author"
        pages = item.get("page_count") or 0

        query_str = f"{final_title} {final_author if final_author != 'Unknown Author' else ''}".strip()
        cands = search_book_candidates(query_str, max_results=1)
        auto_cover = (cands[0].get("cover_url", "") if cands else "").strip()
        auto_pages = pages or (cands[0].get("page_count", 0) if cands else 0)

        db["books"].append({
            "id": next_id,
            "title": final_title,
            "authors": final_author,
            "status": item["status"],
            "language": item["language"],
            "page_count": auto_pages,
            "current_page": 0,
            "rating": item["rating"],
            "cover_url": auto_cover,
            "summary": item.get("summary", ""),
            "last_recap": "",
            "last_checkpoint": "",
            "checkpoints": [],
            "notes": item["notes"],
        })
        if auto_cover:
            download_and_save_cover(next_id, auto_cover)
        next_id += 1
        imported += 1

    save_db(db, commit_msg=f"books: import {imported} from Excel")
    await msg.edit_text(
        f"✅ Imported **{imported}** books from Excel ({skipped} duplicates skipped), with covers saved to `covers/`.",
        reply_markup=main_menu_keyboard(),
        parse_mode="Markdown",
    )


def main():
    gh_tok, gh_repo, gh_branch, gh_path = get_github_books_sync_config()
    logger.info(
        "GitHub Books Sync config: repo=%r branch=%r path=%r token_set=%s",
        gh_repo,
        gh_branch,
        gh_path,
        bool(gh_tok),
    )

    initial_db = load_db()
    sync_all_book_covers(initial_db.get("books", []))
    _, init_res = sync_personal_growth_json(
        initial_db,
        push_remote=True,
        commit_msg="sync: startup personal_growth_books.json",
        blocking=True,
    )
    if init_res:
        logger.info("Startup GitHub Books Sync: ok=%s detail=%s", init_res[0], init_res[1])

    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("export", export_command))
    app.add_handler(CommandHandler("export_zip", export_zip_command))
    app.add_handler(CommandHandler("export_growth", export_growth_command))
    app.add_handler(CommandHandler("sync_growth", sync_growth_command))
    app.add_handler(CommandHandler("room", room_command))
    app.add_handler(CallbackQueryHandler(handle_callback))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
    app.add_error_handler(error_handler)

    logger.info("Book Bot is running...")
    app.run_polling()


if __name__ == "__main__":
    main()
