#!/usr/bin/env python3
"""
moodle-pick — Interactive CLI to browse Moodle courses and selectively download
files, links, pages, assignments, workshops, submissions, and forums.
"""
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

_DOWNLOADABLE_SELECTOR = ", ".join(
    f'a[href*="{marker}"]'
    for marker in (*(spec[0] for spec in _ACTIVITY_SPECS), "/mod/folder/view.php")
)

BACK = object()
CD_UP = object()


class GoToCourses(Exception):
    # Used to jump straight back to the course list from any nested prompt
    """Signal raised from nested prompts to jump straight back to the course list."""
    pass


# ── Terminal UI helpers ───────────────────────────────────────────────────────

def _enable_ansi_colors() -> bool:
    """Enable ANSI colors on Windows, macOS, and Linux (respects NO_COLOR, dumb terminals, and pipes)."""
    if os.environ.get("NO_COLOR") or os.environ.get("TERM", "").lower() == "dumb" or not sys.stdout.isatty():
        return False
    if sys.platform.startswith("win"):
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
            mode = ctypes.c_uint32()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
                return bool(kernel32.SetConsoleMode(handle, mode.value | 0x0004))
        except Exception:
            return False
    return True



_USE_COLORS = _enable_ansi_colors()
_RED = "\033[31m" if _USE_COLORS else ""
_GREEN = "\033[32m" if _USE_COLORS else ""
_BOLD_WHITE = "\033[1;37m" if _USE_COLORS else ""
_RESET = "\033[0m" if _USE_COLORS else ""


def c_red(text: str) -> str:
    """Wrap an error or warning message in ANSI red when terminal colors are enabled."""
    return f"{_RED}{text}{_RESET}" if _RED else text


def c_green(text: str) -> str:
    """Wrap a success message in ANSI green when terminal colors are enabled."""
    return f"{_GREEN}{text}{_RESET}" if _GREEN else text


def c_opt(text: str) -> str:
    """Wrap a command hint or option bar in bold white when terminal colors are enabled."""
    return f"{_BOLD_WHITE}{text}{_RESET}" if _BOLD_WHITE else text


def print_header(title: str) -> None:
    """Print the top border and title of a minimalist console panel."""
    print(f"\n┌─ {title}")
    print("│")


def print_footer(*options: str) -> None:
    # Close the box first, then print global/navigation options once outside the box in bold white
    """Close a console panel and print navigation commands once outside the box."""
    print("└─────────────────────────────────────────")
    bar = " | ".join(opt for opt in options if opt)
    if bar:
        print(c_opt(f"  {bar}"))


def ask_input(
    prompt: str, allow_back: bool = False, allow_courses: bool = True
) -> str | object:
    """Read trimmed user input while handling global exit, back, and courses shortcuts."""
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
    """Read a hidden password from the terminal, still allowing the user to type 'exit'."""
    val = getpass.getpass(prompt)
    if val.strip().lower() == "exit":
        print("\n  Goodbye!")
        raise SystemExit(0)
    return val


# ── String, path, and date sanitizers ─────────────────────────────────────────

def clean_name(name: str | None, max_len: int = 100) -> str:
    # Normalize macOS NFD decomposed accents to NFC so names match consistently on all OSes
    """Sanitize a filename so it is safe on Windows, macOS, and Linux filesystems."""
    raw = unicodedata.normalize("NFC", str(name or ""))
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", raw).strip().rstrip(".")
    if not cleaned or not cleaned.strip(" ."):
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
    """Split and sanitize a user-typed relative path, rejecting traversal tricks like '..'."""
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
    """Repair Latin-1/UTF-8 mojibake commonly found in Moodle Content-Disposition headers."""
    try:
        return text.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return text


def parse_http_date(header_val: str | None) -> datetime | None:
    """Parse an HTTP Last-Modified header into a timezone-naive local datetime."""
    if not header_val:
        return None
    try:
        dt = parsedate_to_datetime(header_val)
        return dt.astimezone().replace(tzinfo=None) if dt.tzinfo else dt
    except Exception:
        return None


def fmt_date(dt: datetime | None, with_time: bool = False) -> str:
    """Format a datetime as YYYY-MM-DD, returning 'No date' when unavailable."""
    if not dt:
        return "No date"
    return dt.strftime("%Y-%m-%d %H:%M" if with_time else "%Y-%m-%d")


def section_letter(index: int) -> str:
    # 0 -> 'a', 25 -> 'z', 26 -> 'aa', etc.
    """Convert a zero-based section index into Excel-style letters (a..z, aa..)."""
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
    """Parse the configured thread count, treating invalid or negative values as 0."""
    if isinstance(value, bool) or value is None:
        return 0
    if isinstance(value, int):
        return value if value >= 0 else 0
    if isinstance(value, str) and value.strip().isdigit():
        return int(value.strip())
    return 0


def run_parallel(fn, items: list, workers: int | None = None) -> list:
    """Map a function over items using a thread pool when THREADS > 1, preserving order."""
    count = THREADS if workers is None else parse_threads(workers)
    if count <= 0 or len(items) <= 1:
        return [fn(item) for item in items]
    with ThreadPoolExecutor(max_workers=count) as pool:
        return list(pool.map(fn, items))


def default_config() -> dict:
    """Return the default JSON configuration structure for credentials, defaults, and courses."""
    return {
        "credentials": {"user": None, "password": None},
        "default": {"base_url": None, "download_root": None, "threads": 6},
        "courses": {},
    }


def save_config(path: Path, cfg: dict) -> None:
    """Persist the JSON configuration file to disk with readable UTF-8 indentation."""
    path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _clean_optional_str(val) -> str | None:
    """Normalize an optional config string, converting blank values into None."""
    if val is None or isinstance(val, (bool, list, dict)):
        return None
    s = unicodedata.normalize("NFC", str(val).strip())
    return s or None


def load_config(path: Path) -> dict:
    """Load moodle_config.json (creating it with defaults if missing or corrupted)."""
    cfg = default_config()
    if not path.exists():
        save_config(path, cfg)
        return cfg

    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(raw, dict):
            return cfg
    except Exception:
        print(c_red(f"  ! Could not parse '{path.name}' — using defaults."))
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
    """Apply the configured thread count and default root directory to module globals."""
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
    """Check whether the CLI was launched with the -config flag."""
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


# ── Moodle authentication & course discovery ─────────────────────────────────

def validate_moodle_url(session: requests.Session, url: str) -> tuple[str | None, str]:
    """Verify a Moodle base URL (probing /moodle automatically) and extract its login token."""
    clean_url = str(url or "").strip().rstrip("/")
    parsed = urlparse(clean_url)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        print(c_red("  ! URL must start with http:// or https://"))
        return None, ""

    # Strip common page suffixes in case the user pasted a full browser URL
    for suffix in ("/login/index.php", "/my/courses.php", "/my"):
        if clean_url.lower().endswith(suffix):
            clean_url = clean_url[: -len(suffix)].rstrip("/")

    # Some universities host Moodle at the root domain, others under /moodle
    candidates = [f"{clean_url}/login/index.php"]
    if not clean_url.lower().endswith("/moodle"):
        candidates.append(f"{clean_url}/moodle/login/index.php")

    last_err = None
    for login_url in candidates:
        try:
            page = session.get(login_url, timeout=20, allow_redirects=True)
            if page.status_code != 200:
                last_err = f"HTTP {page.status_code}: {login_url}"
                continue
            low = page.text.lower()
            if not ("logintoken" in low or "moodle" in low or 'name="username"' in low):
                last_err = f"Not a Moodle login page: {page.url}"
                continue

            # Keep the real base path after redirects (e.g. Univalle redirects / -> /moodle)
            final_parsed = urlparse(page.url)
            final_path = re.sub(r"/login/index\.php.*$", "", final_parsed.path, flags=re.I).rstrip("/")
            resolved_base = f"{final_parsed.scheme}://{final_parsed.netloc}{final_path}"

            soup = BeautifulSoup(page.text, "html.parser")
            token_el = soup.find("input", {"name": "logintoken"})
            return resolved_base, (token_el["value"] if token_el and token_el.has_attr("value") else "")
        except Exception as e:
            last_err = f"Could not connect to '{login_url}': {e}"

    print(c_red(f"  ! {last_err or 'Invalid Moodle URL.'}"))
    return None, ""


def make_session(cfg: dict) -> tuple[requests.Session, str, str]:
    """Create an authenticated requests.Session using saved config values or interactive prompts."""
    global BASE_URL
    apply_runtime_config(cfg)

    s = requests.Session()
    pool_size = max(10, THREADS + 4)
    adapter = HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
    })

    print_header("moodle-pick")
    print(f"│  Config:  {CONFIG_PATH}")
    print(f"│  Threads: {THREADS} | Root: {WORK_DIR}")
    print_footer("exit = quit")

    # 1. Resolve and verify the Moodle base URL
    candidate_url = cfg["default"]["base_url"]
    login_token = ""
    while True:
        if not candidate_url:
            candidate_url = ask_input("\n  > Moodle BASE_URL: ", allow_courses=False)
        valid_url, login_token = validate_moodle_url(s, candidate_url)
        if valid_url:
            BASE_URL = valid_url
            print(c_green(f"  ✓ Connected to Moodle: {BASE_URL}"))
            break
        candidate_url = None

    # 2. Authenticate and confirm we actually landed in an authenticated session
    login_url = f"{BASE_URL}/login/index.php"
    cfg_user = cfg["credentials"]["user"]
    cfg_pass = cfg["credentials"]["password"]
    first_try = True

    while True:
        if first_try:
            username = cfg_user or ""
            password = cfg_pass
            first_try = False
        else:
            _, login_token = validate_moodle_url(s, BASE_URL)
            username = ""
            password = None

        while not username:
            username = ask_input("\n  > Username: ", allow_courses=False)
            if not username:
                print(c_red("  ! Username cannot be empty."))
        if password is None:
            password = ask_password("  > Password (hidden): ")

        try:
            resp = s.post(
                login_url,
                data={"username": username, "password": password, "logintoken": login_token},
                timeout=25,
                allow_redirects=True,
            )
        except Exception as e:
            print(c_red(f"  ✗ Connection error during login: {e}"))
            continue

        resp_low = resp.text.lower()
        if "/login/" in resp.url or "loginerrors" in resp_low or "invalidlogin" in resp_low:
            print(c_red("  ✗ Login failed. Check your username and password."))
            continue

        try:
            courses_page = s.get(f"{BASE_URL}/my/courses.php", timeout=25, allow_redirects=True)
        except Exception as e:
            print(c_red(f"  ✗ Connection error verifying session: {e}"))
            continue

        cp_low = courses_page.text.lower()
        if "/login/" in courses_page.url or "logout.php?sesskey=" not in cp_low or "notloggedin" in cp_low:
            print(c_red("  ✗ Login failed. Check your username and password."))
            continue

        m = (
            re.search(r'"sesskey":"([^"]+)"', courses_page.text)
            or re.search(r'M\.cfg\.sesskey\s*=\s*["\']([^"\']+)["\']', courses_page.text)
            or re.search(r'name="sesskey"\s+value="([^"]+)"', courses_page.text)
        )
        sesskey = m.group(1) if m else ""
        if not sesskey:
            print(c_red("  ✗ Could not verify Moodle session key."))
            continue

        print(c_green("  ✓ Login successful."))
        return s, sesskey, courses_page.text


def _parse_course_links(container) -> list[dict]:
    """Extract unique Moodle course entries (id, name, url) from a DOM container."""
    seen: set[int] = set()
    courses: list[dict] = []
    for a in container.select('a[href*="/course/view.php?id="]'):
        href = a.get("href", "")
        qs = parse_qs(urlparse(href).query)
        if "id" not in qs or not qs["id"][0].isdigit():
            continue
        cid = int(qs["id"][0])
        name = unicodedata.normalize("NFC", a.get_text(" ", strip=True))
        if cid in seen or not name:
            continue
        seen.add(cid)
        courses.append({"id": cid, "fullname": name, "url": urljoin(BASE_URL or "", href)})
    return courses


def get_all_courses(
    session: requests.Session, sesskey: str, prefetched_html: str | None = None
) -> list[dict]:
    """Fetch every enrolled course using Moodle's AJAX API with an HTML fallback."""
    if sesskey:
        ajax_url = f"{BASE_URL}/lib/ajax/service.php?sesskey={sesskey}"
        payload = [{
            "index": 0,
            "methodname": "core_course_get_enrolled_courses_by_timeline_classification",
            "args": {
                "offset": 0,
                "limit": 0,
                "classification": "all",
                "sort": "fullname",
                "customfieldname": "",
                "customfieldvalue": "",
            },
        }]
        try:
            data = session.post(ajax_url, json=payload, timeout=25).json()
            if isinstance(data, list) and data and not data[0].get("error"):
                raw_courses = data[0].get("data", {}).get("courses", [])
                if raw_courses:
                    return [
                        {
                            "id": c["id"],
                            "fullname": unicodedata.normalize("NFC", c.get("fullname") or c.get("shortname") or "Unnamed"),
                            "url": c.get("viewurl") or f"{BASE_URL}/course/view.php?id={c['id']}",
                        }
                        for c in raw_courses
                        if "id" in c
                    ]
        except Exception:
            pass

    html_text = prefetched_html if prefetched_html is not None else session.get(f"{BASE_URL}/my/courses.php", timeout=25).text
    return _parse_course_links(BeautifulSoup(html_text, "html.parser"))


def get_current_semester_courses(
    session: requests.Session, sesskey: str, prefetched_html: str | None = None
) -> list[dict]:
    # Prefer the 'Semestre actual' tab when present (e.g. Univalle); otherwise fall back to all courses
    """Return courses in the current-semester block, falling back to all courses if absent."""
    html_text = prefetched_html if prefetched_html is not None else session.get(f"{BASE_URL}/my/courses.php", timeout=25).text
    soup = BeautifulSoup(html_text, "html.parser")

    for tab_btn in soup.select('a[role="tab"], button[role="tab"], .nav-link'):
        if "semestre actual" in tab_btn.get_text(" ", strip=True).lower():
            target_id = (
                tab_btn.get("href", "").lstrip("#")
                or tab_btn.get("data-bs-target", "").lstrip("#")
                or tab_btn.get("data-target", "").lstrip("#")
                or tab_btn.get("aria-controls", "")
            )
            if target_id:
                container = soup.find(id=target_id)
                if container:
                    found = _parse_course_links(container)
                    if found:
                        return found
                break

    return get_all_courses(session, sesskey, prefetched_html=html_text)


def load_extra_courses(
    courses: list[dict],
    session: requests.Session,
    sesskey: str,
    courses_html: str | None,
) -> list[dict]:
    """Fetch all courses outside the current-semester list for the 'more' view."""
    print("\n  ↻ Loading all other courses...")
    current_ids = {c["id"] for c in courses}
    all_enrolled = get_all_courses(session, sesskey, prefetched_html=courses_html)
    rest = [c for c in all_enrolled if c["id"] not in current_ids]
    return rest if rest else all_enrolled


# ── Resource discovery & downloading ─────────────────────────────────────────

def add_query_param(url: str, key: str, value: str) -> str:
    """Append or replace a single query parameter in a URL without breaking existing params."""
    parsed = urlparse(url)
    qs = parse_qs(parsed.query, keep_blank_values=True)
    qs[key] = [value]
    return urlunparse(parsed._replace(query=urlencode(qs, doseq=True)))


def extract_embedded_pluginfile_url(html_text: str, base_url: str) -> str | None:
    # Moodle often wraps PDFs/Office files inside an HTML page with an <object> or <iframe>
    """Find a direct /pluginfile.php/ download URL embedded inside an HTML wrapper page."""
    soup = BeautifulSoup(html_text, "html.parser")
    for css, attr in (
        ('object[data*="/pluginfile.php/"]', "data"),
        ('iframe[src*="/pluginfile.php/"]', "src"),
        ('embed[src*="/pluginfile.php/"]', "src"),
        ('source[src*="/pluginfile.php/"]', "src"),
        ('a[href*="/pluginfile.php/"]', "href"),
    ):
        el = soup.select_one(css)
        if el and el.get(attr):
            return urljoin(base_url, el.get(attr))

    m = re.search(r'(https?://[^"\'<>\s\\]+/pluginfile\.php/[^"\'<>\s\\]+)', html_text)
    if m:
        return m.group(1)
    m_rel = re.search(r'((?:/[^"\'<>\s\\]*)?/pluginfile\.php/[^"\'<>\s\\]+)', html_text)
    return urljoin(base_url, m_rel.group(1)) if m_rel else None


def _has_real_ext(name: str) -> bool:
    """Return True only when name ends with a realistic file extension (e.g. .pdf, .py), not a decimal like '1.2 Title'."""
    return bool(re.search(r"\.[A-Za-z0-9]{1,10}$", name))


def resolve_name_from_response(resp: requests.Response, fallback_name: str) -> str:
    """Determine the best filename from Content-Disposition, final URL path, and MIME type."""
    fallback = clean_name(fix_mojibake(fallback_name), 120)
    filename = None

    cd = resp.headers.get("Content-Disposition", "")
    m_utf = re.search(r"filename\*\s*=\s*UTF-8''([^;]+)", cd, re.I)
    m_std = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m_utf:
        raw_utf = unquote(m_utf.group(1), encoding="utf-8", errors="replace").strip(" .")
        if raw_utf:
            filename = clean_name(raw_utf, 120)
    elif m_std:
        raw_std = fix_mojibake(unquote(m_std.group(1).strip(), encoding="utf-8", errors="replace")).strip(" .")
        if raw_std:
            filename = clean_name(raw_std, 120)

    if not filename or not _has_real_ext(filename):
        path_name = unquote(Path(urlparse(resp.url).path).name, encoding="utf-8", errors="replace")
        is_pluginfile = "/pluginfile.php/" in resp.url and path_name.lower() != "pluginfile.php"
        if path_name and _has_real_ext(path_name) and (is_pluginfile or not path_name.lower().endswith(".php")):
            filename = clean_name(fix_mojibake(path_name), 120)

    if not filename:
        filename = fallback

    if not _has_real_ext(filename):
        ctype = resp.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
        ext = MIME_TO_EXT.get(ctype, "")
        if ext:
            filename = clean_name(f"{filename}{ext}", 120)

    return filename


def resolve_resource_metadata(
    session: requests.Session, url: str, fallback_name: str
) -> tuple[str, datetime | None, str, bool]:
    """Probe a Moodle activity URL to discover its real filename, date, and direct download URL."""
    if "/mod/page/view.php" in url:
        name = clean_name(fallback_name, 115)
        if not name.lower().endswith(".html"):
            name += ".html"
        return name, None, url, True
    if "/mod/forum/view.php" in url:
        name = clean_name(re.sub(r"^\[FORUM\]\s*", "", fallback_name, flags=re.I).strip() or "forum", 115)
        if not name.lower().endswith(".md"):
            name += ".md"
        return name, None, url, True
    if any(m in url for m in ("/mod/url/view.php", "/mod/assign/view.php", "/mod/workshop/view.php", "/mod/workshop/submission.php")):
        return fallback_name, None, url, True

    candidate_url = add_query_param(url, "redirect", "1") if "/mod/resource/view.php" in url else url

    for _ in range(2):
        try:
            with session.get(candidate_url, stream=True, allow_redirects=True, timeout=20) as r:
                if getattr(r, "status_code", 200) >= 400 or "/login/" in r.url:
                    return clean_name(fallback_name, 120), None, r.url, False

                ctype = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
                if ctype == "text/html" and "/pluginfile.php/" not in r.url:
                    embedded = extract_embedded_pluginfile_url(r.text, r.url)
                    if embedded and embedded != candidate_url:
                        candidate_url = embedded
                        continue
                    return clean_name(fallback_name, 120), None, r.url, False

                filename = resolve_name_from_response(r, fallback_name)
                file_dt = parse_http_date(r.headers.get("Last-Modified"))
                return filename, file_dt, r.url, True
        except Exception:
            break

    return clean_name(fallback_name, 120), None, candidate_url, False


def extract_date_from_section(sec_el, sec_name: str) -> datetime | None:
    """Infer a section's date from Spanish or English date patterns in its title or markup."""
    t_el = sec_el.select_one("time[datetime]")
    if t_el and t_el.get("datetime"):
        try:
            return datetime.fromisoformat(t_el["datetime"].replace("Z", "+00:00")).replace(tzinfo=None)
        except Exception:
            pass

    summary_el = sec_el.select_one(".summary, .section-summary-text")
    text = f"{sec_name} {summary_el.get_text(' ', strip=True) if summary_el else ''}"

    m_iso = re.search(r"\b(20\d{2})[-/](\d{1,2})[-/](\d{1,2})\b", text)
    if m_iso:
        try:
            return datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            pass

    m_dmy = re.search(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", text)
    if m_dmy:
        try:
            return datetime(int(m_dmy.group(3)), int(m_dmy.group(2)), int(m_dmy.group(1)))
        except ValueError:
            pass

    month_pat = "|".join(MONTHS.keys())
    m_txt = re.search(
        rf"\b(\d{{1,2}})\s+(?:de\s+)?({month_pat})(?:\s+(?:de\s+)?(20\d{{2}}))?\b",
        text.lower(),
    )
    if m_txt:
        day = int(m_txt.group(1))
        month = MONTHS[m_txt.group(2)]
        year = int(m_txt.group(3)) if m_txt.group(3) else datetime.now().year
        try:
            return datetime(year, month, day)
        except ValueError:
            pass

    return None


def extract_clean_section_title(sec) -> str:
    # Strip Moodle's accessibility noise ("Seleccionar sección ... Colapsar Expandir ...")
    """Extract a clean Moodle section title while stripping accessibility toggle text."""
    title_el = sec.select_one(
        ".sectionname a, .sectionname, h3.sectionname, [data-for='section_title'] a, "
        "[data-for='section_title'], h2, h3"
    )
    if not title_el:
        return "General"

    raw = title_el.get_text(" ", strip=True)
    raw = re.sub(r"^\s*(Seleccionar sección|Select section)\s+", "", raw, flags=re.I)
    raw = re.split(r"\s+(?:Colapsar|Expandir|Collapse|Expand)\b", raw, maxsplit=1, flags=re.I)[0]
    return re.sub(r"\s+", " ", raw).strip() or "General"


def fetch_course_files(
    session: requests.Session,
    course_url: str,
    *_unused,
    prefetched_html: str | None = None,
) -> list[dict]:
    """Scan a course page in fast mode without resolving every file's extension upfront."""
    if prefetched_html is None:
        resp = session.get(course_url, timeout=25)
        if "/login/" in resp.url:
            raise SystemExit(c_red("  ✗ Session expired. Please run the script again."))
        course_html = resp.text
    else:
        course_html = prefetched_html

    soup = BeautifulSoup(course_html, "html.parser")
    sections = soup.select("li.section, div.course-section, [data-for='section']") or [soup]

    per_section: list[tuple[datetime | None, list[dict]]] = []
    seen_urls: set[str] = set()

    for sec_idx, sec in enumerate(sections):
        sec_name = extract_clean_section_title(sec)
        sec_dt = extract_date_from_section(sec, sec_name)
        sec_items: list[dict] = []

        # Single-pass walk keeps the exact top-to-bottom order shown on the Moodle page
        for a in sec.find_all("a", href=True):
            raw_href = a["href"]
            href = urljoin(course_url, raw_href)
            clean_href = urlunparse(urlparse(href)._replace(fragment=""))

            if "/mod/folder/view.php" in clean_href:
                if clean_href in seen_urls:
                    continue
                seen_urls.add(clean_href)
                try:
                    fr = session.get(clean_href, timeout=20)
                    if "/login/" in fr.url:
                        continue
                    fsoup = BeautifulSoup(fr.text, "html.parser")
                    for fa in fsoup.select('a[href*="/pluginfile.php/"]'):
                        furl = urljoin(clean_href, fa.get("href", ""))
                        if furl in seen_urls:
                            continue
                        seen_urls.add(furl)
                        sec_items.append({
                            "url": furl,
                            "label": fa.get_text(" ", strip=True) or "file",
                            "section": sec_name,
                            "section_order": sec_idx,
                            "sec_dt": sec_dt,
                            "kind": "file",
                        })
                except Exception:
                    pass
                continue

            for marker, strip_pat, prefix, fallback, kind in _ACTIVITY_SPECS:
                if marker in clean_href:
                    if clean_href not in seen_urls:
                        seen_urls.add(clean_href)
                        raw_label = re.sub(
                            rf"\s+({strip_pat})$", "", a.get_text(" ", strip=True), flags=re.I
                        ).strip()
                        sec_items.append({
                            "url": clean_href,
                            "label": f"{prefix}{raw_label or fallback}",
                            "section": sec_name,
                            "section_order": sec_idx,
                            "sec_dt": sec_dt,
                            "kind": kind,
                        })
                    break

        if sec_items:
            per_section.append((sec_dt, sec_items))

    # For sections without a visible date in the HTML, probe 1-2 items in parallel for Last-Modified
    undated = [items for sec_dt, items in per_section if sec_dt is None]
    if undated:
        def _probe_date(items: list[dict]) -> datetime:
            for sample in items[:2]:
                _, dt, _, _ = resolve_resource_metadata(session, sample["url"], sample["label"])
                if dt:
                    return dt
            return datetime.now()

        for items, probed_dt in zip(undated, run_parallel(_probe_date, undated)):
            for it in items:
                it["sec_dt"] = probed_dt

    raw_items = [it for _, items in per_section for it in items]
    print(c_green(f"  ✓ Loaded {len(raw_items)} resource(s) (fast mode)."))
    return [
        {
            "filename": clean_name(it["label"], 120),
            "fileurl": it["url"],
            "section": it["section"],
            "section_order": it["section_order"],
            "item_order": idx,
            "file_dt": it["sec_dt"],
            "kind": it["kind"],
            "resolved": it["kind"] in ("link", "assignment", "forum", "workshop", "submission"),
        }
        for idx, it in enumerate(raw_items)
    ]


def resolve_external_link(session: requests.Session, mod_url: str) -> str:
    """Follow a Moodle /mod/url/ activity page to uncover the real destination URL."""
    r = session.get(add_query_param(mod_url, "redirect", "1"), allow_redirects=True, timeout=20)
    if "/mod/url/view.php" not in r.url and "/login/" not in r.url:
        return r.url
    soup = BeautifulSoup(r.text, "html.parser")
    a = soup.select_one(".urlworkaround a[href]") or soup.select_one("#region-main a[href^='http']")
    return a["href"] if a and a.get("href") else mod_url


def save_link_to_md(dest_dir: Path, name: str, link: str) -> Path:
    """Append a unique 'name: url' bullet entry to links.md in a thread-safe way."""
    clean_label = re.sub(r"^\[LINK\]\s*", "", str(name or ""), flags=re.I).strip() or "link"
    entry = f"{clean_label}:{link}"
    with _DISK_LOCK:
        dest_dir.mkdir(parents=True, exist_ok=True)
        md_path = dest_dir / "links.md"
        existing = md_path.read_text(encoding="utf-8").splitlines() if md_path.exists() else []
        if entry not in existing:
            with open(md_path, "a", encoding="utf-8") as f:
                f.write(entry + "\n")
    return md_path


def _html_to_markdown(el) -> str:
    """Convert Moodle HTML fragments (headings, lists, links, breaks) into clean Markdown."""
    if el is None:
        return ""
    text = str(el)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.I)
    text = re.sub(r"</p>|</div>|</li>|</tr>", "\n", text, flags=re.I)
    text = re.sub(r"<li[^>]*>", "- ", text, flags=re.I)
    text = re.sub(
        r"<h[1-6][^>]*>(.*?)</h[1-6]>",
        lambda m: f"\n## {re.sub(r'<[^>]+>', '', m.group(1)).strip()}\n",
        text,
        flags=re.I | re.S,
    )
    text = re.sub(
        r"<a[^>]*href=[\"']([^\"']+)[\"'][^>]*>(.*?)</a>",
        lambda m: f"[{re.sub(r'<[^>]+>', '', m.group(2)).strip() or m.group(1)}]({m.group(1)})",
        text,
        flags=re.I | re.S,
    )
    text = re.sub(r"<[^>]+>", "", text)
    lines = [ln.replace("\xa0", " ").strip() for ln in html_lib.unescape(text).splitlines()]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lines)).strip()


def save_assignment(session: requests.Session, assign_url: str, label: str, dest_dir: Path) -> Path:
    """Save an assignment into its own subfolder with instructions.md, links.md, attachments, and images."""
    raw_title = re.sub(r"^\[ASSIGN\]\s*", "", label, flags=re.I).strip() or "Assignment"
    folder, _ = _save_activity_folder(session, assign_url, raw_title, dest_dir, "instructions.md", "Instructions")
    return folder


def _save_activity_folder(
    session: requests.Session,
    page_url: str,
    title_fallback: str,
    dest_dir: Path,
    md_filename: str,
    section_heading: str,
) -> tuple[Path, BeautifulSoup]:
    """Shared helper to save a Moodle activity page (assignment/workshop/submission) as a folder with Markdown, links, and files."""
    r = session.get(page_url, allow_redirects=True, timeout=25)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("Session expired while reading activity.")

    soup = BeautifulSoup(r.text, "html.parser")
    # Always name the folder after the selected option (Moodle workshops put 'Cerrado'/'Closed' in the first h2)
    h1 = soup.select_one("#region-main h1, #region-main h2")
    title = title_fallback.strip() or (h1.get_text(" ", strip=True) if h1 else "Activity")
    folder = dest_dir / clean_name(title, 90)
    folder.mkdir(parents=True, exist_ok=True)

    dates_el = soup.select_one('[data-region="activity-dates"], .activity-dates')
    intro_el = (
        soup.select_one("#intro")
        or soup.select_one(".activity-description")
        or soup.select_one(".submission-full .content")
        or soup.select_one("#region-main .generalbox")
    )
    md_parts = [f"# {title}\n"]
    if dates_el:
        md_parts.append("\n**Dates:**\n" + dates_el.get_text("\n", strip=True) + "\n")
    md_parts.append(f"\n**Source:** {page_url}\n")
    if intro_el:
        md_parts.append(f"\n## {section_heading}\n\n" + _html_to_markdown(intro_el) + "\n")
    (folder / md_filename).write_text("\n".join(md_parts), encoding="utf-8")

    if intro_el:
        for a in intro_el.select("a[href]"):
            raw_href = a["href"].strip()
            if not raw_href or raw_href.startswith("#") or raw_href.lower().startswith(("mailto:", "javascript:", "tel:")):
                continue
            href = urljoin(page_url, raw_href)
            if "/pluginfile.php/" in href:
                continue
            save_link_to_md(folder, a.get_text(" ", strip=True) or href, href)

    file_urls: list[tuple[str, str]] = []
    seen_furls: set[str] = set()
    scope = soup.select_one("#region-main") or soup
    for a in scope.select('a[href*="/pluginfile.php/"]'):
        furl = urljoin(page_url, a["href"])
        if furl not in seen_furls:
            seen_furls.add(furl)
            file_urls.append((furl, a.get_text(" ", strip=True) or "attachment"))
    if intro_el:
        for idx_img, img in enumerate(intro_el.select('img[src*="/pluginfile.php/"]'), start=1):
            iurl = urljoin(page_url, img["src"])
            if iurl not in seen_furls:
                seen_furls.add(iurl)
                file_urls.append((iurl, img.get("alt") or f"image_{idx_img}"))

    for furl, flabel in file_urls:
        try:
            download_file(session, furl, folder / clean_name(flabel, 100), avoid_overwrite=True)
        except Exception:
            pass

    return folder, soup


def save_submission(session: requests.Session, sub_url: str, label: str, dest_dir: Path) -> Path:
    """Save a workshop/activity submission into its own folder with submission.md, links.md, and files."""
    raw_title = re.sub(r"^\[SUBMISSION\]\s*", "", label, flags=re.I).strip() or "Submission"
    folder, _ = _save_activity_folder(session, sub_url, raw_title, dest_dir, "submission.md", "Content")
    return folder


def save_workshop(session: requests.Session, ws_url: str, label: str, dest_dir: Path) -> Path:
    """Save a workshop into a folder with instructions.md, attachments, and any linked submissions."""
    raw_title = re.sub(r"^\[WORKSHOP\]\s*", "", label, flags=re.I).strip() or "Workshop"
    folder, soup = _save_activity_folder(session, ws_url, raw_title, dest_dir, "instructions.md", "Instructions")

    scope = soup.select_one("#region-main") or soup
    seen_subs: set[str] = set()
    sub_links: list[tuple[str, str]] = []
    for a in scope.select('a[href*="/mod/workshop/submission.php"]'):
        surl = urlunparse(urlparse(urljoin(ws_url, a["href"]))._replace(fragment=""))
        if surl not in seen_subs:
            seen_subs.add(surl)
            sub_links.append((surl, a.get_text(" ", strip=True) or f"Submission_{len(seen_subs)}"))

    if sub_links:
        subs_dir = folder / "submissions"
        for surl, slabel in sub_links:
            try:
                save_submission(session, surl, slabel, subs_dir)
            except Exception:
                pass
    return folder


def save_forum_md(session: requests.Session, forum_url: str, label: str, dest_dir: Path) -> Path:
    """Save a Moodle forum and its discussion threads into a single Markdown (.md) file."""
    r = session.get(forum_url, allow_redirects=True, timeout=25)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("Session expired while reading forum.")

    soup = BeautifulSoup(r.text, "html.parser")
    raw_title = re.sub(r"^\[FORUM\]\s*", "", label, flags=re.I).strip() or "Forum"
    h1 = soup.select_one("#region-main h1, #region-main h2")
    title = raw_title or (h1.get_text(" ", strip=True) if h1 else "Forum")

    md_lines = [f"# {title}", "", f"**Source:** {forum_url}", ""]
    intro_el = soup.select_one("#intro, .activity-description")
    if intro_el:
        intro_md = _html_to_markdown(intro_el)
        if intro_md:
            md_lines.extend(["## Description", "", intro_md, ""])

    scope = soup.select_one("#region-main") or soup
    seen_disc_ids: set[str] = set()
    discussions: list[tuple[str, str]] = []
    for a in scope.select('a[href*="/mod/forum/discuss.php"]'):
        durl = urlunparse(urlparse(urljoin(forum_url, a["href"]))._replace(fragment=""))
        qs = parse_qs(urlparse(durl).query)
        disc_id = qs.get("d", [""])[0]
        if not disc_id or "parent" in qs or disc_id in seen_disc_ids:
            continue
        dtitle = a.get_text(" ", strip=True)
        if not dtitle:
            continue
        seen_disc_ids.add(disc_id)
        discussions.append((durl, dtitle))

    if discussions:
        att_folder_name = f"{clean_name(title, 85)}_attachments"
        att_dir = dest_dir / att_folder_name
        downloaded_atts: dict[str, str] = {}

        def _download_forum_attachment(furl: str, fallback_label: str) -> str:
            with _DISK_LOCK:
                if furl in downloaded_atts:
                    return downloaded_atts[furl]
            try:
                saved = download_file(
                    session,
                    furl,
                    att_dir / clean_name(fallback_label, 100),
                    avoid_overwrite=True,
                )
                rel_link = f"{quote(att_folder_name)}/{quote(saved.name)}"
                with _DISK_LOCK:
                    downloaded_atts[furl] = rel_link
                return rel_link
            except Exception:
                return furl

        def _fetch_discussion(pair: tuple[str, str]) -> list[str]:
            durl, dtitle = pair
            out = [f"## {dtitle}", "", f"**Thread:** {durl}", ""]
            try:
                dr = session.get(durl, allow_redirects=True, timeout=25)
                if dr.status_code >= 400 or "/login/" in dr.url:
                    return out
                dsoup = BeautifulSoup(dr.text, "html.parser")
                # Moodle 4 nests div.forumpost inside article.forum-post-container; select only one layer
                posts = (
                    dsoup.select("article.forum-post-container")
                    or dsoup.select("div.forumpost")
                    or [dsoup.select_one("#region-main") or dsoup]
                )
                seen_post_keys: set[str] = set()
                for post in posts:
                    post_id = post.get("data-post-id") or post.get("id") or ""
                    if post_id and post_id in seen_post_keys:
                        continue
                    subj_el = post.select_one(".subject, h3.h6, [data-region-content='forum-post-core-subject']")
                    author_el = post.select_one(".author a, .author, [data-region='header'] address a")
                    time_el = post.select_one("time[datetime], time")
                    body_el = post.select_one(".post-content-container, .posting, .content .fullpost")
                    if not post_id:
                        fallback_sig = (
                            f"{subj_el.get_text(' ', strip=True) if subj_el else ''}|"
                            f"{time_el.get_text(' ', strip=True) if time_el else ''}|"
                            f"{body_el.get_text(' ', strip=True)[:80] if body_el else ''}"
                        )
                        if fallback_sig in seen_post_keys:
                            continue
                        seen_post_keys.add(fallback_sig)
                    else:
                        seen_post_keys.add(post_id)
                    if subj_el and subj_el.get_text(strip=True):
                        out.append(f"### {subj_el.get_text(' ', strip=True)}")
                    meta = []
                    if author_el and author_el.get_text(strip=True):
                        meta.append(author_el.get_text(" ", strip=True))
                    if time_el and time_el.get_text(strip=True):
                        meta.append(time_el.get_text(" ", strip=True))
                    if meta:
                        out.append(f"*{' — '.join(meta)}*\n")
                    att_entries: list[tuple[str, str, str, str, bool]] = []
                    seen_post_atts: set[str] = set()
                    for fa in post.select('a[href*="/pluginfile.php/"]'):
                        raw_href = fa["href"]
                        furl = urljoin(durl, raw_href)
                        if furl in seen_post_atts:
                            continue
                        seen_post_atts.add(furl)
                        ftxt = fa.get_text(" ", strip=True) or "attachment"
                        local_or_remote = _download_forum_attachment(furl, ftxt)
                        att_entries.append((raw_href, furl, ftxt, local_or_remote, False))
                    if body_el:
                        for idx_img, img in enumerate(body_el.select('img[src*="/pluginfile.php/"]'), start=1):
                            raw_src = img["src"]
                            iurl = urljoin(durl, raw_src)
                            if iurl in seen_post_atts:
                                continue
                            seen_post_atts.add(iurl)
                            alt_txt = (img.get("alt") or "").strip() or f"image_{idx_img}"
                            local_or_remote = _download_forum_attachment(iurl, alt_txt)
                            att_entries.append((raw_src, iurl, alt_txt, local_or_remote, True))
                        body_md = _html_to_markdown(body_el)
                        for raw_h, full_h, _, local_h, _ in att_entries:
                            if full_h != local_h and raw_h != full_h:
                                body_md = body_md.replace(raw_h, local_h)
                            if full_h != local_h:
                                body_md = body_md.replace(full_h, local_h)
                        out.append(body_md + "\n")
                    for _, _, ftxt, local_or_remote, is_img in att_entries:
                        if is_img:
                            out.append(f"![{ftxt}]({local_or_remote})")
                        else:
                            out.append(f"- Attachment: [{ftxt}]({local_or_remote})")
                    out.append("")
            except Exception as e:
                out.append(f"> Could not fetch thread: {e}\n")
            return out

        for block in run_parallel(_fetch_discussion, discussions):
            md_lines.extend(block)
    else:
        md_lines.append("*No discussions found in this forum.*")

    dest_dir.mkdir(parents=True, exist_ok=True)
    md_path = dest_dir / f"{clean_name(title, 100)}.md"
    md_path.write_text("\n".join(md_lines).rstrip() + "\n", encoding="utf-8")
    return md_path


def save_moodle_page_html(session: requests.Session, page_url: str, dest: Path) -> Path:
    """Save a Moodle Page activity (/mod/page/) as a self-contained styled HTML file."""
    r = session.get(page_url, allow_redirects=True, timeout=30)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("Session expired while downloading page.")
    soup = BeautifulSoup(r.text, "html.parser")
    content = (
        soup.select_one("#region-main .generalbox.centerclearfix")
        or soup.select_one("#region-main .generalbox")
        or soup.select_one("#region-main .no-overflow")
        or soup.select_one("[role='main']")
        or soup.body
    )
    if not dest.name.lower().endswith(".html"):
        dest = dest.with_name(dest.name + ".html")
    title = html_lib.escape(dest.stem)
    inner_html = str(content) if content else r.text
    doc = (
        "<!DOCTYPE html>\n"
        f'<html lang="en"><head><meta charset="utf-8"><title>{title}</title>'
        "<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:860px;"
        "margin:2rem auto;padding:0 1rem;line-height:1.6;color:#222}"
        "img{max-width:100%;height:auto}table{border-collapse:collapse;width:100%}"
        "td,th{border:1px solid #ddd;padding:6px 10px}</style></head><body>"
        f"<h1>{title}</h1>\n{inner_html}\n</body></html>\n"
    )
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(doc, encoding="utf-8")
    return dest


def _reserve_unique_path(dest: Path) -> Path:
    """Return a non-colliding sibling path (e.g. notes_2.pdf) when a distinct attachment shares a name."""
    if not dest.exists():
        return dest
    stem = dest.stem if _has_real_ext(dest.name) else dest.name
    suffix = dest.suffix if _has_real_ext(dest.name) else ""
    counter = 2
    while True:
        candidate = dest.with_name(f"{stem}_{counter}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def download_file(
    session: requests.Session,
    fileurl: str,
    dest: Path,
    avoid_overwrite: bool = False,
) -> Path:
    """
    Stream a file to disk, creating its parent folder only after confirming valid content
    so backing out or hitting an error never leaves empty folders behind.
    """
    if "/mod/page/view.php" in fileurl:
        return save_moodle_page_html(session, fileurl, dest)

    target_url = fileurl
    for _ in range(2):
        with session.get(target_url, stream=True, allow_redirects=True, timeout=60) as r:
            r.raise_for_status()
            if "/login/" in r.url:
                raise RuntimeError("Session expired while downloading file.")

            ctype = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
            if ctype == "text/html" and "/pluginfile.php/" not in r.url:
                embedded = extract_embedded_pluginfile_url(r.text, r.url)
                if embedded and embedded != target_url:
                    target_url = embedded
                    continue
                raise RuntimeError("Returned an HTML page instead of a file.")

            resolved = resolve_name_from_response(r, dest.name)
            if _has_real_ext(resolved):
                dest = dest.with_name(resolved)

            chunks = r.iter_content(chunk_size=8192)
            first_chunk = next(chunks, b"")

            # Fallback magic-byte sniffing if headers and URL had no extension
            if not _has_real_ext(dest.name) and first_chunk:
                for sig, ext in (
                    (b"%PDF", ".pdf"),
                    (b"\x89PNG", ".png"),
                    (b"\xff\xd8\xff", ".jpg"),
                    (b"GIF8", ".gif"),
                    (b"PK\x03\x04", ".zip"),
                    (b"Rar!\x1a\x07", ".rar"),
                    (b"7z\xbc\xaf\x27\x1c", ".7z"),
                    (b"\x1f\x8b", ".gz"),
                    (b"BZh", ".bz2"),
                    (b"\xfd7zXZ\x00", ".xz"),
                    (b"SQLite format 3\x00", ".sqlite"),
                ):
                    if first_chunk.startswith(sig):
                        dest = dest.with_name(dest.name + ext)
                        break

            with _DISK_LOCK:
                dest.parent.mkdir(parents=True, exist_ok=True)
                if avoid_overwrite:
                    dest = _reserve_unique_path(dest)
                # Touch the chosen path while holding the lock so parallel threads cannot claim it
                dest.open("wb").close()

            try:
                with open(dest, "wb") as f:
                    if first_chunk:
                        f.write(first_chunk)
                    for chunk in chunks:
                        if chunk:
                            f.write(chunk)
            except BaseException:
                dest.unlink(missing_ok=True)
                raise
            return dest

    raise RuntimeError("Could not resolve a downloadable file URL.")


# ── Course, tab, file, and folder navigation ──────────────────────────────────

def select_course(
    courses: list[dict],
    showing_more: bool = False,
    saved_roots: dict[str, str] | None = None,
    allow_back: bool = False,
    header_prefix: str = "Courses",
) -> dict | str | object:
    """Display the course list (current semester or 'more') and return the user's choice."""
    subtitle = "All / Other Semesters" if showing_more else "Current Semester"
    print_header(f"{header_prefix} — {subtitle}")
    for i, c in enumerate(courses, start=1):
        saved = saved_roots.get(c["fullname"]) if saved_roots else None
        suffix = f"  → {saved}" if saved else ""
        print(f"│  [{i}] {c['fullname']}{suffix}")

    toggle_opt = "courses = current semester" if showing_more else "more = other courses"
    back_opt = "back = menu" if allow_back else ""
    print_footer(toggle_opt, back_opt, "exit = quit")

    while True:
        choice = ask_input(
            f"  > Course (1-{len(courses)}): ",
            allow_back=allow_back,
            allow_courses=False,
        )
        if allow_back and choice is BACK:
            return BACK
        low = choice.lower()
        if not showing_more and low == "more":
            return "more"
        if showing_more and low == "courses":
            return "courses"
        if choice.isdigit() and 1 <= int(choice) <= len(courses):
            return courses[int(choice) - 1]
        print(c_red(f"  ! Enter a number from 1 to {len(courses)}."))


def display_files_grouped(files: list[dict]) -> tuple[list[dict], dict[str, list[int]]]:
    """Display course items sorted oldest-to-newest, grouped by date and lettered section."""
    groups: dict[str, list[dict]] = defaultdict(list)
    for f in files:
        groups[fmt_date(f.get("file_dt"), with_time=False)].append(f)

    indexed: list[dict] = []
    section_map: dict[str, list[int]] = {}
    sec_counter = 0

    print_header("Course Files (oldest → newest)")
    for date_label in sorted(groups.keys()):
        print(f"│\n│  ▸ {date_label}")
        last_section: str | None = None
        current_key = "a"
        for f in sorted(
            groups[date_label],
            key=lambda x: (x.get("section_order", 0), x.get("item_order", 0)),
        ):
            if f["section"] != last_section:
                current_key = section_letter(sec_counter)
                sec_counter += 1
                section_map[current_key] = []
                print(f"│    [{current_key}] {f['section']}")
                last_section = f["section"]
            indexed.append(f)
            section_map[current_key].append(len(indexed))
            print(f"│      {len(indexed):>2}. {f['filename']}")
    return indexed, section_map


def parse_selection(
    raw: str, max_idx: int, section_map: dict[str, list[int]]
) -> tuple[list[int], list[str]]:
    """Parse file numbers, ranges (1-3, 3..), and section letters (a, a-c, b..) into 1-based indices."""
    if max_idx <= 0:
        return [], ["no files available"]

    selected: list[int] = []
    seen: set[int] = set()
    errors: list[str] = []
    skeys = list(section_map.keys())
    spos = {k: i for i, k in enumerate(skeys)}

    def _add(n: int) -> None:
        if n not in seen:
            selected.append(n)
            seen.add(n)

    for part in raw.strip().split():
        low = part.lower()

        # Open-ended tail range: '5..' or 'b..'
        if low.endswith("..") and len(low) > 2:
            token = low[:-2].strip()
            if token.isdigit():
                start = int(token)
                if 1 <= start <= max_idx:
                    for n in range(start, max_idx + 1):
                        _add(n)
                else:
                    errors.append(f"'{part}' out of range (1-{max_idx})")
            elif token in spos:
                for k in skeys[spos[token] :]:
                    for n in section_map[k]:
                        _add(n)
            else:
                errors.append(f"'{part}' invalid tail range")
            continue

        if low in section_map:
            for n in section_map[low]:
                _add(n)
            continue

        if "-" in part:
            left, right = [x.strip().lower() for x in part.split("-", 1)]
            if left.isdigit() and right.isdigit():
                start, end = sorted((int(left), int(right)))
                if start < 1 or end > max_idx:
                    errors.append(f"'{part}' out of range (1-{max_idx})")
                else:
                    for n in range(start, end + 1):
                        _add(n)
            elif left.isalpha() and right.isalpha():
                if left in spos and right in spos:
                    s_start, s_end = sorted((spos[left], spos[right]))
                    for k in skeys[s_start : s_end + 1]:
                        for n in section_map[k]:
                            _add(n)
                else:
                    rng = f"{skeys[0]}-{skeys[-1]}" if skeys else "none"
                    errors.append(f"'{part}' out of range ({rng})")
            else:
                errors.append(f"'{part}' invalid range")
            continue

        if part.isdigit():
            n = int(part)
            if 1 <= n <= max_idx:
                _add(n)
            else:
                errors.append(f"'{part}' out of range (1-{max_idx})")
        else:
            errors.append(f"'{part}' unrecognized")

    return selected, errors


def prompt_file_selection(
    max_idx: int,
    section_map: dict[str, list[int]],
    in_preview: bool = False,
    allow_back: bool = True,
    allow_cd_up: bool = False,
) -> list[int] | tuple[str, list[int]] | object:
    """Prompt the user to pick items, inspect extensions (e -<sel>), or navigate back/up."""
    ext_opt = "" if in_preview else "e -<sel> = extensions"
    # Keep 'cd ..' for parent tab navigation and reserve 'back' only for exiting extension preview
    back_opt = "back = all files" if (in_preview and allow_back) else ""
    cd_opt = "cd .. = parent tab" if (allow_cd_up and not in_preview) else ""
    print_footer(
        "Enter = all",
        "1 2, 1-3, 3.. = files",
        "a, a-c, b.. = sections",
        ext_opt,
    )
    nav_bar = " | ".join(x for x in (cd_opt, back_opt, "courses = courses", "exit = quit") if x)
    print(c_opt(f"  {nav_bar}"))

    while True:
        raw = ask_input("  > Select: ", allow_back=(in_preview and allow_back))
        if in_preview and allow_back and raw is BACK:
            return BACK
        if allow_cd_up and not in_preview and re.fullmatch(r"cd\s*\.\.[\\/]*", raw.lower()):
            return CD_UP
        if raw == "":
            return list(range(1, max_idx + 1))

        m_ext = re.match(r"^e\s+-(.*)$", raw, flags=re.I)
        if m_ext:
            if in_preview:
                print(c_red("  ! Extensions are already shown in this view."))
                continue
            expr = m_ext.group(1).strip()
            if not expr:
                print(c_red("  ! Specify items after 'e -' (e.g. e -1, e -1-3, e -a, e -3..)."))
                continue
            picks, errors = parse_selection(expr, max_idx, section_map)
            for err in errors:
                print(c_red(f"  ! Ignored: {err}"))
            if picks:
                return ("ext", picks)
            print(c_red("  ! No valid items after 'e -'."))
            continue

        picks, errors = parse_selection(raw, max_idx, section_map)
        for err in errors:
            print(c_red(f"  ! Ignored: {err}"))
        if picks:
            return picks
        print(c_red("  ! Invalid selection."))


def select_destination_dir(
    start_dir: Path,
    title: str = "Save Destination",
    enter_label: str = "Enter = save here",
    back_label: str = "back = files",
    allow_courses: bool = True,
    allow_clear: bool = False,
) -> Path | None | object:
    """Folder navigator acting like cd / mkdir / cd .. without creating folders prematurely."""
    current = (validate_folder_path(str(start_dir)) or Path.cwd()).resolve()

    while True:
        subdirs: list[Path] = []
        perm_error = False
        if current.exists():
            try:
                subdirs = sorted(
                    [p for p in current.iterdir() if p.is_dir()],
                    key=lambda p: p.name.lower(),
                )
            except PermissionError:
                perm_error = True

        print_header(title)
        status = "" if current.exists() else "  (new — created on download)"
        print(f"│  Current: {current}{status}")
        print("│")
        if perm_error:
            print("│  (permission denied reading subfolders here)")
        elif subdirs:
            for i, d in enumerate(subdirs, start=1):
                print(f"│  [{i}] {d.name}/")
        else:
            print("│  (no subfolders here)")

        print_footer(
            enter_label,
            "<name> = new/open folder",
            "cd .. = parent folder",
        )
        nav_parts = [back_label]
        if allow_clear:
            nav_parts.append("none = clear")
        if allow_courses:
            nav_parts.append("courses = courses")
        nav_parts.append("exit = quit")
        print(c_opt(f"  {' | '.join(nav_parts)}"))

        prompt = f"  > Folder (1-{len(subdirs)}): " if subdirs else "  > Folder: "
        raw = ask_input(prompt, allow_back=True, allow_courses=allow_courses)
        if raw is BACK:
            return BACK
        if allow_clear and raw.lower() == "none":
            return None
        if re.fullmatch(r"cd\s*\.\.[\\/]*", raw.lower()):
            if current.parent == current:
                print(c_red("  ! Already at filesystem root."))
            else:
                current = current.parent
            continue
        if raw == "":
            return current
        if raw.isdigit():
            idx = int(raw)
            if 1 <= idx <= len(subdirs):
                current = subdirs[idx - 1]
                continue
            print(c_red(f"  ! No subfolder [{idx}]."))
            continue

        rel = clean_rel_path(raw)
        if str(rel) == ".":
            print(c_red("  ! Enter a valid folder name."))
            continue
        target = current / rel
        if target.exists() and target.is_file():
            print(c_red(f"  ! '{target.name}' is a file. Choose another name."))
            continue
        current = target


def extract_course_tab_rows(html_text: str, course_url: str) -> list[list[dict]]:
    """
    Parse Moodle 'onetopic' tab bars while ignoring messaging drawers ('Contactos', 'Peticiones'),
    popovers, and top navbars.
    """
    soup = BeautifulSoup(html_text, "html.parser")
    course_id = parse_qs(urlparse(course_url).query).get("id", [""])[0]
    if not course_id:
        return []

    scope = soup.select_one("#region-main, main, .course-content") or soup
    rows: list[list[dict]] = []
    seen_sigs: set[tuple[str, ...]] = set()
    excluded_classes = {"message-drawer", "popover-region", "navbar"}

    for tablist in scope.select("ul.nav-tabs, div.onetopic-tabs ul, [role='tablist']"):
        if tablist.find_parent(attrs={"data-region": "message-drawer"}) or tablist.find_parent(
            class_=lambda c: c and bool(excluded_classes & set(c if isinstance(c, list) else c.split()))
        ):
            continue

        row_items: list[dict] = []
        seen_sections: set[str] = set()
        for a in tablist.find_all("a", href=True):
            raw_href = a["href"].strip()
            if raw_href.startswith("#"):
                continue
            href = urljoin(course_url, raw_href)
            parsed = urlparse(href)
            if "/course/view.php" not in parsed.path:
                continue
            qs = parse_qs(parsed.query)
            if qs.get("id", [""])[0] != course_id or "section" not in qs:
                continue
            sec_num = qs["section"][0]
            title = re.sub(r"\s+", " ", a.get_text(" ", strip=True)).strip()
            if not title or sec_num in seen_sections:
                continue
            seen_sections.add(sec_num)

            classes = " ".join(a.get("class", [])).lower()
            parent_cls = " ".join(a.parent.get("class", [])).lower() if a.parent else ""
            is_active = (
                "active" in classes
                or "active" in parent_cls
                or a.get("aria-selected") == "true"
                or a.get("aria-current") in ("true", "page")
            )
            clean_href = urlunparse(parsed._replace(fragment=""))
            row_items.append({"title": title, "url": clean_href, "active": is_active})

        if len(row_items) >= 2:
            sig = tuple(it["url"] for it in row_items)
            if sig not in seen_sigs:
                seen_sigs.add(sig)
                rows.append(row_items)

    return rows


def page_has_downloadables(html_text: str) -> bool:
    """Check whether a Moodle course/tab HTML page contains any downloadable activity."""
    soup = BeautifulSoup(html_text, "html.parser")
    scope = soup.select_one("#region-main, main, .course-content") or soup
    return bool(scope.select_one(_DOWNLOADABLE_SELECTOR))


def select_course_tab(
    session: requests.Session,
    course: dict,
    initial_stack: list[tuple[str, str, int]] | None = None,
    page_cache: dict[str, str] | None = None,
    visible_cache: dict[tuple[str, int], list[dict]] | None = None,
) -> tuple[str, list[tuple[str, str, int]] | None] | object:
    """Navigate nested Moodle tabs like folders, hiding empty leaf tabs and blocking Enter on parent tabs."""
    if page_cache is None:
        page_cache = {}
    if visible_cache is None:
        visible_cache = {}

    def fetch_html(url: str) -> str:
        if url not in page_cache:
            try:
                r = session.get(url, timeout=25)
            except requests.RequestException as e:
                print(c_red(f"  ✗ Connection error loading section: {e}"))
                return ""
            if "/login/" in r.url:
                raise SystemExit(c_red("  ✗ Session expired. Please run the script again."))
            page_cache[url] = r.text
        return page_cache[url]

    def get_visible_tabs(current_url: str, depth: int) -> list[dict]:
        key = (current_url, depth)
        if key in visible_cache:
            return visible_cache[key]
        if depth >= 6:
            return []
        rows = extract_course_tab_rows(fetch_html(current_url), current_url)
        raw_row = rows[depth] if depth < len(rows) else []
        if not raw_row:
            visible_cache[key] = []
            return []

        def _has_content(tab: dict) -> bool:
            tab_html = fetch_html(tab["url"])
            sub_rows = extract_course_tab_rows(tab_html, tab["url"])
            if len(sub_rows) > depth + 1:
                return bool(get_visible_tabs(tab["url"], depth + 1))
            return page_has_downloadables(tab_html)

        flags = run_parallel(_has_content, raw_row, workers=None if depth == 0 else 0)
        visible_cache[key] = [tab for tab, keep in zip(raw_row, flags) if keep]
        return visible_cache[key]

    if not extract_course_tab_rows(fetch_html(course["url"]), course["url"]):
        return course["url"], None
    if not initial_stack and not get_visible_tabs(course["url"], 0):
        return course["url"], None

    stack: list[tuple[str, str, int]] = (
        list(initial_stack) if initial_stack else [(course["fullname"], course["url"], 0)]
    )

    while True:
        _, current_url, depth = stack[-1]
        active_row = get_visible_tabs(current_url, depth)
        # Leaf section reached: enter it immediately instead of asking to press Enter
        if not active_row:
            return current_url, stack

        breadcrumb = " / ".join(name for name, _, _ in stack)
        print_header("Course Sections")
        print(f"│  Current: {breadcrumb}")
        print("│")
        for i, tab in enumerate(active_row, start=1):
            mark = " *" if tab["active"] else ""
            print(f"│  [{i}] {tab['title']}/{mark}")
        print_footer("cd .. = parent tab", "courses = courses", "exit = quit")
        prompt = f"  > Section (1-{len(active_row)}): "

        raw = ask_input(prompt)
        if re.fullmatch(r"cd\s*\.\.[\\/]*", raw.lower()):
            if len(stack) > 1:
                stack.pop()
            else:
                print(c_red("  ! Already at top level of the course."))
            continue
        if raw.isdigit() and 1 <= int(raw) <= len(active_row):
            chosen = active_row[int(raw) - 1]
            stack.append((chosen["title"], chosen["url"], depth + 1))
            continue
        print(c_red("  ! Invalid input."))


def open_directory(path: Path) -> None:
    """Open a local folder in the OS file manager across Windows, macOS, Linux, and WSL."""
    if not path.exists():
        print(c_red(f"  ! Folder does not exist (no files were saved): {path}"))
        return
    try:
        if sys.platform.startswith("win") and hasattr(os, "startfile"):
            os.startfile(str(path))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        else:
            # Support standard Linux desktops (xdg-open / gio) and WSL on Windows (wslview / explorer.exe)
            opener = (
                shutil.which("xdg-open")
                or shutil.which("wslview")
                or (["gio", "open"] if shutil.which("gio") else None)
            )
            if opener is None and shutil.which("explorer.exe") and shutil.which("wslpath"):
                win_path = subprocess.check_output(["wslpath", "-w", str(path)], text=True).strip()
                subprocess.Popen(["explorer.exe", win_path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            elif opener is None:
                print(c_red(f"  ! No GUI file manager detected on this system. Path: {path}"))
                return
            else:
                cmd = [*opener, str(path)] if isinstance(opener, list) else [opener, str(path)]
                subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        print(c_green(f"  ✓ Opened folder: {path}"))
    except Exception as e:
        print(c_red(f"  ✗ Could not open folder: {e}"))


# ── Interactive -config menu ──────────────────────────────────────────────────

def set_course_download_root_flow(
    cfg: dict,
    courses: list[dict],
    session: requests.Session,
    sesskey: str,
    courses_html: str | None,
    extra_courses: list[dict] | None,
) -> list[dict] | None:
    """Let the user bind or clear a per-course default download root using the folder navigator."""
    showing_more = False
    while True:
        display_list = extra_courses if (showing_more and extra_courses) else courses
        selected = select_course(
            display_list,
            showing_more=showing_more,
            saved_roots=cfg["courses"],
            allow_back=True,
            header_prefix="Set Course Root",
        )
        if selected is BACK:
            return extra_courses
        if selected == "more":
            if extra_courses is None:
                extra_courses = load_extra_courses(courses, session, sesskey, courses_html)
            if not extra_courses:
                print(c_red("  ! No additional courses found."))
                continue
            showing_more = True
            continue
        if selected == "courses":
            showing_more = False
            continue

        chosen = selected
        saved_root = cfg["courses"].get(chosen["fullname"])
        start_dir = validate_folder_path(saved_root) or WORK_DIR
        picked = select_destination_dir(
            start_dir,
            title=f"Set Root — {chosen['fullname']}",
            enter_label="Enter = select this folder",
            back_label="back = courses",
            allow_courses=False,
            allow_clear=True,
        )
        if picked is BACK:
            continue
        if picked is None:
            cfg["courses"].pop(chosen["fullname"], None)
            save_config(CONFIG_PATH, cfg)
            print(c_green(f"  ✓ Cleared saved root for '{chosen['fullname']}'."))
            continue
        cfg["courses"][chosen["fullname"]] = str(picked)
        save_config(CONFIG_PATH, cfg)
        print(c_green(f"  ✓ Saved download root for '{chosen['fullname']}': {picked}"))


def _mask_secret(value: str | None) -> str:
    """Mask a saved password with bullets before displaying it in the configuration menu."""
    return "*" * min(len(value), 8) if value else "(not set)"


def _edit_credentials_menu(cfg: dict) -> bool:
    """Edit credentials in JSON. Returns True if user or password changed."""
    changed = False
    while True:
        user_disp = cfg["credentials"]["user"] or "(not set)"
        pass_disp = _mask_secret(cfg["credentials"]["password"])
        print_header("Config — Credentials")
        print(f"│  [1] User:     {user_disp}")
        print(f"│  [2] Password: {pass_disp}")
        print_footer("back = menu", "exit = quit")

        choice = ask_input("  > Option (1-2): ", allow_back=True, allow_courses=False)
        if choice is BACK:
            return changed
        if choice == "1":
            print(c_opt("  none = clear | Enter = keep | back = menu | exit = quit"))
            val = ask_input("  > New user: ", allow_back=True, allow_courses=False)
            if val is BACK or val == "":
                continue
            cfg["credentials"]["user"] = None if val.lower() == "none" else val
            save_config(CONFIG_PATH, cfg)
            changed = True
            print(c_green("  ✓ User updated."))
            continue
        if choice == "2":
            print(c_opt("  none = clear | Enter = keep | exit = quit"))
            val = ask_password("  > New password (hidden): ")
            if val == "":
                continue
            cfg["credentials"]["password"] = None if val.strip().lower() == "none" else val
            save_config(CONFIG_PATH, cfg)
            changed = True
            print(c_green("  ✓ Password updated."))
            continue
        print(c_red("  ! Enter 1 or 2."))


def _edit_defaults_menu(cfg: dict) -> bool:
    """Edit default values in JSON. Returns True if base_url changed."""
    url_changed = False
    while True:
        dflt = cfg["default"]
        base_disp = dflt.get("base_url") or "(not set)"
        root_disp = dflt.get("download_root") or "(current directory)"
        threads_disp = parse_threads(dflt.get("threads"))
        print_header("Config — Default Values")
        print(f"│  [1] base_url:      {base_disp}")
        print(f"│  [2] download_root: {root_disp}")
        print(f"│  [3] threads:       {threads_disp}")
        print_footer("back = menu", "exit = quit")

        choice = ask_input("  > Option (1-3): ", allow_back=True, allow_courses=False)
        if choice is BACK:
            return url_changed
        if choice == "1":
            print(c_opt("  none = clear | Enter = keep | back = menu | exit = quit"))
            val = ask_input("  > New base_url: ", allow_back=True, allow_courses=False)
            if val is BACK or val == "":
                continue
            if val.lower() == "none":
                dflt["base_url"] = None
            else:
                cleaned = val.strip().rstrip("/")
                parsed = urlparse(cleaned)
                if parsed.scheme not in ("http", "https") or not parsed.netloc:
                    print(c_red("  ! URL must start with http:// or https://"))
                    continue
                dflt["base_url"] = cleaned
            save_config(CONFIG_PATH, cfg)
            url_changed = True
            print(c_green("  ✓ base_url updated."))
            continue
        if choice == "2":
            print(c_opt("  none = current directory | Enter = keep | back = menu | exit = quit"))
            val = ask_input("  > New download_root: ", allow_back=True, allow_courses=False)
            if val is BACK or val == "":
                continue
            if val.lower() == "none":
                dflt["download_root"] = None
            else:
                resolved = validate_folder_path(val)
                if resolved is None:
                    print(c_red(f"  ! Invalid folder path (or points to a file): '{val}'"))
                    continue
                dflt["download_root"] = str(resolved)
            save_config(CONFIG_PATH, cfg)
            apply_runtime_config(cfg)
            print(c_green("  ✓ download_root updated."))
            continue
        if choice == "3":
            print(c_opt("  0 = sequential | none = 0 | Enter = keep | back = menu | exit = quit"))
            val = ask_input("  > New threads (>= 0): ", allow_back=True, allow_courses=False)
            if val is BACK or val == "":
                continue
            if val.lower() == "none":
                dflt["threads"] = 0
            elif val.isdigit():
                dflt["threads"] = int(val)
            else:
                print(c_red("  ! Enter a non-negative integer (0, 1, 6, ...)."))
                continue
            save_config(CONFIG_PATH, cfg)
            apply_runtime_config(cfg)
            print(c_green(f"  ✓ threads updated to {dflt['threads']}."))
            continue
        print(c_red("  ! Enter 1, 2, or 3."))


def run_config_menu(cfg: dict) -> None:
    """Run the interactive -config menu for credentials, defaults, and per-course roots."""
    session: requests.Session | None = None
    sesskey = ""
    courses_html: str | None = None
    courses: list[dict] = []
    extra_courses: list[dict] | None = None

    def _reset_session() -> None:
        nonlocal session, sesskey, courses_html, extra_courses
        courses.clear()
        extra_courses = None
        courses_html = None
        sesskey = ""
        if session is not None:
            session.cookies.clear()
            session.close()
            session = None

    try:
        while True:
            print_header("Configuration")
            print(f"│  File: {CONFIG_PATH}")
            print("│")
            print("│  [1] Edit credentials")
            print("│  [2] Edit default values")
            print("│  [3] Edit courses root")
            print_footer("exit = quit")

            choice = ask_input("  > Option (1-3): ", allow_back=False, allow_courses=False)
            if choice == "1":
                if _edit_credentials_menu(cfg):
                    _reset_session()
                continue
            if choice == "2":
                if _edit_defaults_menu(cfg):
                    _reset_session()
                continue
            if choice == "3":
                if session is None or not courses:
                    _reset_session()
                    session, sesskey, courses_html = make_session(cfg)
                    courses = get_current_semester_courses(session, sesskey, prefetched_html=courses_html)
                    if not courses:
                        print(c_red("  ✗ No courses found."))
                        continue
                extra_courses = set_course_download_root_flow(
                    cfg, courses, session, sesskey, courses_html, extra_courses
                )
                continue
            print(c_red("  ! Enter 1, 2, or 3."))
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrupted. Goodbye!")
    finally:
        _reset_session()


def post_download_menu(dest_dir: Path) -> object:
    """Show the post-download actions (open destination folder, navigate back, or jump to courses)."""
    print_header("Next Step")
    print("│  [1] Go to directory")
    print_footer("back = files", "courses = courses", "exit = quit")

    while True:
        choice = ask_input("  > Option: ", allow_back=True)
        if choice is BACK:
            return BACK
        if choice == "1":
            open_directory(dest_dir)
            continue
        print(c_red("  ! Enter 1."))


# ── Main download workflow ────────────────────────────────────────────────────

def _auto_select_last(files: list[dict], mode: str, count: int) -> list[dict]:
    """Select the last N files or last N sections for the -last -f/-s CLI shortcuts."""
    ordered = sorted(
        files,
        key=lambda x: (
            fmt_date(x.get("file_dt"), with_time=False),
            x.get("section_order", 0),
            x.get("item_order", 0),
        ),
    )
    if mode == "f":
        return ordered[-count:]

    seen_secs: list[tuple[int, str]] = []
    for it in ordered:
        sk = (it.get("section_order", 0), it["section"])
        if sk not in seen_secs:
            seen_secs.append(sk)
    keep_secs = set(seen_secs[-count:])
    return [it for it in ordered if (it.get("section_order", 0), it["section"]) in keep_secs]


def _path_claim_key(path: Path) -> str:
    # Windows (NTFS) and macOS (default APFS) are case-insensitive, while PosixPath on macOS is
    # case-sensitive in Python — casefold on both so two threads never write to the same inode.
    """Normalize a resolved path for cross-platform duplicate-download locking."""
    s = unicodedata.normalize("NFC", str(path))
    if sys.platform.startswith("win") or sys.platform == "darwin":
        return s.casefold()
    return s


def _download_selected_items(
    session: requests.Session,
    indexed: list[dict],
    picks: list[int],
    dest_dir: Path,
) -> tuple[int, int, int]:
    """Download or export all selected items in parallel and return (ok, skipped, failed) counts."""
    claimed_paths: set[str] = set()

    def _process_one(n: int) -> tuple[str, str]:
        item = indexed[n - 1]
        kind = item.get("kind", "file")
        orig_url = item["fileurl"]
        fname = item["filename"]

        if kind == "link":
            try:
                real_url = resolve_external_link(session, orig_url)
                md_path = save_link_to_md(dest_dir, fname, real_url)
                return "ok", f"[LINK] {fname} → {md_path.name}"
            except Exception as e:
                return "fail", f"[LINK] {fname}: {e}"

        if kind == "assignment":
            try:
                folder = save_assignment(session, orig_url, fname, dest_dir)
                return "ok", f"[ASSIGN] {folder.name}/"
            except Exception as e:
                return "fail", f"[ASSIGN] {fname}: {e}"

        if kind == "forum":
            try:
                md_path = save_forum_md(session, orig_url, fname, dest_dir)
                return "ok", f"[FORUM] {md_path.name}"
            except Exception as e:
                return "fail", f"[FORUM] {fname}: {e}"

        if kind == "workshop":
            try:
                folder = save_workshop(session, orig_url, fname, dest_dir)
                return "ok", f"[WORKSHOP] {folder.name}/"
            except Exception as e:
                return "fail", f"[WORKSHOP] {fname}: {e}"

        if kind == "submission":
            try:
                folder = save_submission(session, orig_url, fname, dest_dir)
                return "ok", f"[SUBMISSION] {folder.name}/"
            except Exception as e:
                return "fail", f"[SUBMISSION] {fname}: {e}"

        dl_url = orig_url
        if not item.get("resolved", True):
            fname, fdt, dl_url, is_real = resolve_resource_metadata(session, orig_url, fname)
            if not is_real:
                return "skip", f"{item['filename']} (not a downloadable file)"
            item["filename"] = fname
            if fdt:
                item["file_dt"] = fdt
            item["fileurl"] = dl_url
            item["resolved"] = True

        target = dest_dir / fname
        claim_key = _path_claim_key(target)
        with _DISK_LOCK:
            if target.exists() or claim_key in claimed_paths:
                return "skip", f"{fname} (already exists)"
            claimed_paths.add(claim_key)

        try:
            saved_path = download_file(session, dl_url, target)
            size_kb = saved_path.stat().st_size / 1024.0
            return "ok", f"{saved_path.name} ({size_kb:.1f} KB)"
        except Exception as e:
            with _DISK_LOCK:
                claimed_paths.discard(claim_key)
            return "fail", f"{fname}: {e}"

    ok_count = skip_count = fail_count = 0
    for status, msg in run_parallel(_process_one, picks):
        if status == "ok":
            print(c_green(f"  ✓ OK    {msg}"))
            ok_count += 1
        elif status == "skip":
            print(f"  - SKIP  {msg}")
            skip_count += 1
        else:
            print(c_red(f"  ✗ FAIL  {msg}"))
            fail_count += 1
    return ok_count, skip_count, fail_count


def main() -> None:
    """Entry point: parse CLI flags, authenticate, loop through courses/tabs/files, and clean up caches."""
    cfg = load_config(CONFIG_PATH)
    if has_config_flag(sys.argv[1:]):
        run_config_menu(cfg)
        return

    cli_mode, cli_count = parse_cli_args(sys.argv[1:])
    session: requests.Session | None = None
    courses_html: str | None = None
    courses: list[dict] = []
    extra_courses: list[dict] | None = None
    tab_page_cache: dict[str, str] = {}
    tab_visible_cache: dict[tuple[str, int], list[dict]] = {}
    page_files_cache: dict[str, list[dict]] = {}

    try:
        session, sesskey, courses_html = make_session(cfg)
        if cli_mode:
            unit = "file(s)" if cli_mode == "f" else "section(s)"
            print(f"  → CLI mode active: auto-selecting last {cli_count} {unit}.")

        courses = get_current_semester_courses(session, sesskey, prefetched_html=courses_html)
        if not courses:
            print(c_red("  ✗ No courses found."))
            return

        showing_more = False
        while True:
            display_list = extra_courses if (showing_more and extra_courses) else courses
            selected = select_course(display_list, showing_more=showing_more)
            if selected == "more":
                if extra_courses is None:
                    extra_courses = load_extra_courses(courses, session, sesskey, courses_html)
                if not extra_courses:
                    print(c_red("  ! No additional courses found."))
                    continue
                showing_more = True
                continue
            if selected == "courses":
                showing_more = False
                continue

            course = selected
            tab_stack: list[tuple[str, str, int]] | None = None
            tab_page_cache.clear()
            tab_visible_cache.clear()
            page_files_cache.clear()

            try:
                while True:
                    tab_res = select_course_tab(
                        session,
                        course,
                        initial_stack=tab_stack,
                        page_cache=tab_page_cache,
                        visible_cache=tab_visible_cache,
                    )
                    if tab_res is BACK:
                        break
                    target_url, tab_stack = tab_res

                    if target_url not in page_files_cache:
                        print(f"\n  ↻ Scanning '{course['fullname']}'...")
                        page_files_cache[target_url] = fetch_course_files(
                            session,
                            target_url,
                            prefetched_html=tab_page_cache.get(target_url),
                        )
                    else:
                        print(c_green("\n  ✓ Using cached list."))

                    all_files = page_files_cache[target_url]
                    if not all_files:
                        print(c_red("  ! No downloadable files found on this page."))
                        if tab_stack is None:
                            break
                        if len(tab_stack) > 1:
                            tab_stack.pop()
                        continue

                    preview_files: list[dict] | None = None
                    go_back_to_courses = False

                    while True:
                        in_preview = preview_files is not None
                        shown_files = preview_files if in_preview else all_files

                        if cli_mode and not in_preview:
                            indexed = _auto_select_last(shown_files, cli_mode, cli_count)
                            picks = list(range(1, len(indexed) + 1))
                            print_header(f"Auto-selected {len(indexed)} item(s)")
                            for i, it in enumerate(indexed, start=1):
                                print(f"│  {i:>2}. {it['filename']}  ({it['section']})")
                            print_footer()
                        else:
                            indexed, section_map = display_files_grouped(shown_files)
                            sel = prompt_file_selection(
                                len(indexed),
                                section_map,
                                in_preview=in_preview,
                                allow_back=in_preview,
                                allow_cd_up=(tab_stack is not None),
                            )

                            if sel is CD_UP:
                                if tab_stack and len(tab_stack) > 1:
                                    tab_stack.pop()
                                break

                            if sel is BACK:
                                if in_preview:
                                    preview_files = None
                                    continue
                                if tab_stack is None:
                                    go_back_to_courses = True
                                elif len(tab_stack) > 1:
                                    tab_stack.pop()
                                break

                            if isinstance(sel, tuple) and sel[0] == "ext":
                                ext_picks = sel[1]
                                print(f"\n  ↻ Resolving extensions for {len(ext_picks)} item(s)...")
                                to_resolve = [
                                    indexed[n - 1]
                                    for n in ext_picks
                                    if not indexed[n - 1].get("resolved", False)
                                ]
                                if to_resolve:
                                    def _resolve_one(it: dict):
                                        return (it, *resolve_resource_metadata(session, it["fileurl"], it["filename"]))

                                    for it, fn, dt, url, ok in run_parallel(_resolve_one, to_resolve):
                                        if not ok:
                                            print(f"  - SKIP  {it['filename']} (not a downloadable file)")
                                            it["_invalid"] = True
                                            continue
                                        it["filename"] = fn
                                        if dt:
                                            it["file_dt"] = dt
                                        it["fileurl"] = url
                                        it["resolved"] = True

                                resolved_subset = [
                                    indexed[n - 1]
                                    for n in ext_picks
                                    if not indexed[n - 1].get("_invalid", False)
                                ]
                                if not resolved_subset:
                                    print(c_red("  ! None of the selected items are downloadable files."))
                                    continue
                                preview_files = resolved_subset
                                continue

                            picks = sel

                        raw_course_root = cfg.get("courses", {}).get(course["fullname"])
                        nav_start = validate_folder_path(raw_course_root) or WORK_DIR
                        dest_dir = select_destination_dir(nav_start)
                        if dest_dir is BACK:
                            if cli_mode:
                                if tab_stack is None:
                                    go_back_to_courses = True
                                elif len(tab_stack) > 1:
                                    tab_stack.pop()
                                break
                            continue

                        print(f"\n  ↻ Processing {len(picks)} item(s) → '{dest_dir}'\n")
                        ok_c, skip_c, fail_c = _download_selected_items(session, indexed, picks, dest_dir)
                        print(f"\n  Summary: {ok_c} downloaded, {skip_c} skipped, {fail_c} failed.")

                        if post_download_menu(dest_dir) is BACK:
                            preview_files = None
                            if cli_mode:
                                if tab_stack is None:
                                    go_back_to_courses = True
                                elif len(tab_stack) > 1:
                                    tab_stack.pop()
                                break
                            continue

                    if go_back_to_courses:
                        break
            except GoToCourses:
                continue
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrupted. Goodbye!")
    finally:
        # Wipe all in-memory caches and session cookies whenever the program exits
        tab_page_cache.clear()
        tab_visible_cache.clear()
        page_files_cache.clear()
        courses.clear()
        if extra_courses is not None:
            extra_courses.clear()
        courses_html = None
        if session is not None:
            session.cookies.clear()
            session.close()


if __name__ == "__main__":
    main()
