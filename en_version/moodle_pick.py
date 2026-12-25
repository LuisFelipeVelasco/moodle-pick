#!/usr/bin/env python3
import getpass
import html as html_lib
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import unicodedata
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlencode, urljoin, urlparse, urlunparse

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter

# Ensure UTF-8 input/output across Windows (cp1252/cp850), macOS, and minimal Linux (LANG=C) terminals
for _stream in (sys.stdout, sys.stdin):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

CONFIG_PATH = Path(__file__).resolve().parent / "moodle_config.json"
BASE_URL: str | None = None
WORK_DIR = Path.cwd().resolve()
THREADS = 6

# Protects concurrent writes to links.md and prevents two threads from claiming the same filename
_DISK_LOCK = threading.Lock()

# Windows forbids these device names even when followed by an extension (e.g. "CON.pdf")
_WIN_RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

MIME_TO_EXT = {
    "application/pdf": ".pdf",
    "application/msword": ".doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/vnd.ms-excel": ".xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/vnd.ms-powerpoint": ".ppt",
    "application/vnd.openxmlformats-officedocument.presentationml.presentation": ".pptx",
    "application/vnd.oasis.opendocument.text": ".odt",
    "application/vnd.oasis.opendocument.spreadsheet": ".ods",
    "application/vnd.oasis.opendocument.presentation": ".odp",
    "text/plain": ".txt",
    "text/markdown": ".md",
    "text/csv": ".csv",
    "text/html": ".html",
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/svg+xml": ".svg",
    "application/zip": ".zip",
    "application/x-zip-compressed": ".zip",
    "application/x-compressed": ".zip",
    "application/x-rar-compressed": ".rar",
    "application/vnd.rar": ".rar",
    "application/x-7z-compressed": ".7z",
    "application/x-tar": ".tar",
    "application/gzip": ".gz",
    "application/x-gzip": ".gz",
    "application/x-bzip2": ".bz2",
    "application/x-xz": ".xz",
    "application/json": ".json",
    "text/json": ".json",
    "application/x-ipynb+json": ".ipynb",
    "application/xml": ".xml",
    "text/xml": ".xml",
    "text/yaml": ".yaml",
    "application/yaml": ".yaml",
    "application/x-yaml": ".yaml",
    "application/toml": ".toml",
    "application/sql": ".sql",
    "text/x-sql": ".sql",
    "application/x-sql": ".sql",
    "application/x-sqlite3": ".sqlite",
    "application/vnd.sqlite3": ".sqlite",
    # Programming & script MIME types
    "text/x-python": ".py",
    "text/x-python-script": ".py",
    "application/x-python-code": ".py",
    "text/x-java-source": ".java",
    "text/x-java": ".java",
    "application/java-archive": ".jar",
    "text/x-c": ".c",
    "text/x-csrc": ".c",
    "text/x-c++": ".cpp",
    "text/x-c++src": ".cpp",
    "text/x-cpp": ".cpp",
    "text/x-chdr": ".h",
    "text/x-csharp": ".cs",
    "text/javascript": ".js",
    "application/javascript": ".js",
    "application/x-javascript": ".js",
    "text/typescript": ".ts",
    "application/typescript": ".ts",
    "text/css": ".css",
    "text/x-scala": ".scala",
    "text/x-haskell": ".hs",
    "text/x-scheme": ".scm",
    "text/x-racket": ".rkt",
    "text/x-go": ".go",
    "text/x-rust": ".rs",
    "text/x-ruby": ".rb",
    "text/x-php": ".php",
    "application/x-httpd-php": ".php",
    "application/x-sh": ".sh",
    "text/x-sh": ".sh",
    "text/x-shellscript": ".sh",
    "application/x-bat": ".bat",
    "application/x-powershell": ".ps1",
    "text/x-tex": ".tex",
    "application/x-latex": ".tex",
    "video/mp4": ".mp4",
    "video/webm": ".webm",
    "audio/mpeg": ".mp3",
    "audio/wav": ".wav",
}

# Moodle instances may render month names in Spanish or English depending on course/user locale
MONTHS = {
    "enero": 1, "ene": 1, "jan": 1, "january": 1,
    "febrero": 2, "feb": 2, "february": 2,
    "marzo": 3, "mar": 3, "march": 3,
    "abril": 4, "abr": 4, "apr": 4, "april": 4,
    "mayo": 5, "may": 5,
    "junio": 6, "jun": 6, "june": 6,
    "julio": 7, "jul": 7, "july": 7,
    "agosto": 8, "ago": 8, "aug": 8, "august": 8,
    "septiembre": 9, "sep": 9, "sept": 9, "setiembre": 9, "september": 9,
    "octubre": 10, "oct": 10, "october": 10,
    "noviembre": 11, "nov": 11, "november": 11,
    "diciembre": 12, "dic": 12, "dec": 12, "december": 12,
}

# Moodle activity patterns matched in single-pass DOM order:
# (url_substring, trailing_type_noise, label_prefix, fallback_label, kind)
_ACTIVITY_SPECS = (
    ("/mod/resource/view.php", r"Archivo|File", "", "file", "file"),
    ("/pluginfile.php/", r"Archivo|File", "", "file", "file"),
    ("/mod/page/view.php", r"Página|Pagina|Page", "", "page", "page"),
    ("/mod/url/view.php", r"URL|Enlace|Link", "[LINK] ", "link", "link"),
    ("/mod/assign/view.php", r"Tarea|Assignment", "[ASSIGN] ", "assignment", "assignment"),
    ("/mod/forum/view.php", r"Foro|Forum", "[FORUM] ", "forum", "forum"),
    ("/mod/workshop/view.php", r"Taller|Workshop", "[WORKSHOP] ", "workshop", "workshop"),
    ("/mod/workshop/submission.php", r"Entrega|Submission", "[SUBMISSION] ", "submission", "submission"),
)

_DOWNLOADABLE_SELECTOR = (
    'a[href*="/mod/resource/view.php"], '
    'a[href*="/pluginfile.php/"], '
    'a[href*="/mod/folder/view.php"], '
    'a[href*="/mod/page/view.php"], '
    'a[href*="/mod/url/view.php"], '
    'a[href*="/mod/assign/view.php"], '
    'a[href*="/mod/forum/view.php"], '
    'a[href*="/mod/workshop/view.php"], '
    'a[href*="/mod/workshop/submission.php"]'
)

BACK = object()
CD_UP = object()


class GoToCourses(Exception):
    # Used to jump straight back to the course list from any nested prompt
    pass


# ── Terminal UI helpers ───────────────────────────────────────────────────────

def print_header(title: str) -> None:
    print(f"\n┌─ {title}")
    print("│")


def print_footer(*options: str) -> None:
    # Close the box first, then print global/navigation options once outside the box
    print("└─────────────────────────────────────────")
    bar = " | ".join(opt for opt in options if opt)
    if bar:
        print(f"  {bar}")


def ask_input(
    prompt: str, allow_back: bool = False, allow_courses: bool = True
) -> str | object:
    val = input(prompt).strip()
    low = val.lower()
    if low == "exit":
        print("\n  Goodbye!")
        raise SystemExit(0)
    if allow_courses and low == "courses":
        raise GoToCourses()
    if allow_back and low == "back":
        return BACK
    return val


def ask_password(prompt: str) -> str:
    val = getpass.getpass(prompt)
    if val.strip().lower() == "exit":
        print("\n  Goodbye!")
        raise SystemExit(0)
    return val


# ── String, path, and date sanitizers ─────────────────────────────────────────

def clean_name(name: str | None, max_len: int = 100) -> str:
    # Normalize macOS NFD decomposed accents to NFC so names match consistently on all OSes
    raw = unicodedata.normalize("NFC", str(name or ""))
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw).strip(" .")
    if not cleaned:
        return "untitled"

    # Only treat a trailing '.ext' (1-10 alphanumeric chars, no spaces) as a real file extension;
    # otherwise titles like "SESIÓN 1.2 PUNTO DE EQUILIBRIO" would lose everything after "1".
    m_ext = re.search(r"(\.[A-Za-z0-9]{1,10})$", cleaned)
    if m_ext and cleaned[: m_ext.start()].strip(" ."):
        stem = cleaned[: m_ext.start()].strip(" .")
        suffix = m_ext.group(1)
    else:
        stem = cleaned
        suffix = ""

    # Windows checks the token before the first dot against reserved device names (e.g. "CON.1.pdf")
    if stem.split(".", 1)[0].strip().upper() in _WIN_RESERVED:
        stem = f"_{stem}"

    budget = max(1, max_len - len(suffix))
    stem = stem[:budget].rstrip(" .") or "untitled"

    # Linux (ext4) and macOS (APFS) cap filenames at 255 UTF-8 bytes (multi-byte accents/emojis)
    max_stem_bytes = max(16, 240 - len(suffix.encode("utf-8")))
    while len(stem.encode("utf-8")) > max_stem_bytes and len(stem) > 1:
        stem = stem[:-1].rstrip(" .") or "untitled"
    return f"{stem}{suffix}"


def clean_rel_path(raw: str) -> Path:
    parts = [p for p in re.split(r"[\\/]+", str(raw or "").strip()) if p and p not in (".", "..")]
    if not parts:
        return Path(".")
    return Path(*[clean_name(p, 80) for p in parts])


def validate_folder_path(raw: str | None) -> Path | None:
    """
    Clean up a user-supplied folder path across Windows, macOS, and Linux (handling quotes
    from 'Copy as path' or Finder/file-manager drag-and-drop) and reject invalid paths or files.
    """
    if not raw or not isinstance(raw, str):
        return None
    text = unicodedata.normalize("NFC", raw.strip().strip('"').strip("'").strip())
    if not text or re.search(r"[\x00-\x1f]", text):
        return None

    # On POSIX (Linux/macOS), Finder/terminal drag-and-drop often escapes spaces as '\ '
    if not sys.platform.startswith("win") and "\\ " in text:
        text = text.replace("\\ ", " ")

    # Windows forbids < > : " | ? * anywhere after an optional drive prefix like "C:"
    if sys.platform.startswith("win"):
        tail = text[2:] if re.match(r"^[A-Za-z]:", text) else text
        if re.search(r'[<>:"|?*]', tail):
            return None
    else:
        # Even on Linux/macOS, reject obvious wildcard/redirection typos like * ? < > | "
        if re.search(r'[<>"|?*]', text):
            return None

    try:
        resolved = Path(text).expanduser().resolve()
        if resolved.exists() and resolved.is_file():
            return None
        return resolved
    except Exception:
        return None


def fix_mojibake(text: str) -> str:
    # Some servers send UTF-8 filenames in HTTP headers decoded as Latin-1 ('SESIÃ“N' -> 'SESIÓN')
    try:
        return text.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return text


def parse_http_date(header_val: str | None) -> datetime | None:
    if not header_val:
        return None
    try:
        dt = parsedate_to_datetime(header_val)
        return dt.astimezone().replace(tzinfo=None) if dt.tzinfo else dt
    except Exception:
        return None


def fmt_date(dt: datetime | None, with_time: bool = False) -> str:
    if not dt:
        return "No date"
    return dt.strftime("%Y-%m-%d %H:%M" if with_time else "%Y-%m-%d")


def section_letter(index: int) -> str:
    # 0 -> 'a', 25 -> 'z', 26 -> 'aa', etc.
    chars = []
    n = index
    while True:
        chars.append(chr(ord("a") + (n % 26)))
        n = n // 26 - 1
        if n < 0:
            break
    return "".join(reversed(chars))


# ── Configuration & concurrency ───────────────────────────────────────────────

def parse_threads(value) -> int:
    # Read the thread count from JSON with no upper limit; any invalid value becomes 0 (sequential).
    # Note: bool is a subclass of int in Python, so reject booleans explicitly.
    if isinstance(value, bool) or value is None:
        return 0
    if isinstance(value, int):
        return value if value >= 0 else 0
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return 0


def run_parallel(fn, items: list, workers: int | None = None) -> list:
    count = THREADS if workers is None else parse_threads(workers)
    if count <= 0 or len(items) <= 1:
        return [fn(item) for item in items]
    with ThreadPoolExecutor(max_workers=count) as pool:
        return list(pool.map(fn, items))


def default_config() -> dict:
    return {
        "credentials": {"user": None, "password": None},
        "default": {"base_url": None, "download_root": None, "threads": 6},
        "courses": {},
    }


def save_config(path: Path, cfg: dict) -> None:
    path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _clean_optional_str(val) -> str | None:
    if val is None or isinstance(val, (bool, list, dict)):
        return None
    s = unicodedata.normalize("NFC", str(val).strip())
    return s or None


def load_config(path: Path) -> dict:
    cfg = default_config()
    if not path.exists():
        save_config(path, cfg)
        return cfg

    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            return cfg
    except Exception:
        print(f"  ! Could not parse '{path.name}' — using defaults.")
        return cfg

    creds = raw.get("credentials")
    if isinstance(creds, dict):
        cfg["credentials"]["user"] = _clean_optional_str(creds.get("user"))
        cfg["credentials"]["password"] = _clean_optional_str(creds.get("password"))

    dflt = raw.get("default")
    if isinstance(dflt, dict):
        cfg["default"]["base_url"] = _clean_optional_str(dflt.get("base_url"))
        cfg["default"]["download_root"] = _clean_optional_str(dflt.get("download_root"))
        cfg["default"]["threads"] = parse_threads(dflt.get("threads"))
    else:
        cfg["default"]["threads"] = 0

    courses_map = raw.get("courses")
    if isinstance(courses_map, dict):
        cleaned_courses = {}
        for k, v in courses_map.items():
            ck, cv = _clean_optional_str(k), _clean_optional_str(v)
            if ck and cv:
                cleaned_courses[ck] = cv
        cfg["courses"] = cleaned_courses

    return cfg


def apply_runtime_config(cfg: dict) -> None:
    global THREADS, WORK_DIR
    dflt = cfg.get("default") if isinstance(cfg, dict) else None
    if not isinstance(dflt, dict):
        THREADS = 0
        WORK_DIR = Path.cwd().resolve()
        return

    THREADS = parse_threads(dflt.get("threads"))
    valid_root = validate_folder_path(dflt.get("download_root"))
    WORK_DIR = valid_root if valid_root is not None else Path.cwd().resolve()


def has_config_flag(argv: list[str]) -> bool:
    return "-config" in [str(a).strip().lower() for a in argv]


def parse_cli_args(argv: list[str]) -> tuple[str | None, int]:
    """
    Parse optional quick-download flags:
      -last -f      -> ('f', 1)
      -last -s      -> ('s', 1)
      -last -f -x   -> ('f', x)
      -last -s -x   -> ('s', x)
    """
    tokens = [str(a).strip().lower() for a in argv]
    if "-last" not in tokens:
        return None, 0

    rest = tokens[tokens.index("-last") + 1 :]
    mode: str | None = None
    count = 1
    for tok in rest:
        if tok in ("-f", "-s"):
            mode = tok[1:]
        elif re.fullmatch(r"-\d+", tok):
            n = int(tok[1:])
            if n >= 1:
                count = n
        else:
            break
    return (mode, count) if mode else (None, 0)


