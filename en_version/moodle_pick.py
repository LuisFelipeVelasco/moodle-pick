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


