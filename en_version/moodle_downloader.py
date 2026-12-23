import getpass
import os
import re
import sys
from collections import defaultdict
from datetime import datetime
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlencode, urljoin, urlparse, urlunparse

import requests
from bs4 import BeautifulSoup

# Ensure Unicode symbols render cleanly on Windows terminals
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

CONFIG_PATH = Path(__file__).resolve().parent / "moodle_config.md"
BASE_URL: str | None = None
WORK_DIR = Path.cwd().resolve()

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
    "application/x-rar-compressed": ".rar",
    "application/vnd.rar": ".rar",
    "application/x-7z-compressed": ".7z",
    "application/x-tar": ".tar",
    "application/gzip": ".gz",
    "application/json": ".json",
    "application/xml": ".xml",
    "application/sql": ".sql",
    "video/mp4": ".mp4",
    "video/webm": ".webm",
    "audio/mpeg": ".mp3",
    "audio/wav": ".wav",
}

SPANISH_MONTHS = {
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

# Sentinel / signal for navigation
BACK = object()


class GoToCourses(Exception):
    """Raised when the user types 'courses' to jump straight back to course selection."""


# ── UI Helpers ────────────────────────────────────────────────────────────────

def print_header(title: str) -> None:
    print(f"\n┌─ {title}")
    print("│")


def print_footer() -> None:
    print("└─────────────────────────────────────────")


def ask_input(
    prompt: str, allow_back: bool = False, allow_courses: bool = True
) -> str | object:
    """Read input consistently: 'exit' quits, 'courses' jumps to courses, 'back' returns BACK."""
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


# ── Name / Date Helpers ───────────────────────────────────────────────────────

def clean_name(name: str, max_len: int = 100) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    return name[:max_len] or "untitled"


def clean_rel_path(raw: str) -> Path:
    parts = [p for p in re.split(r"[\\/]+", raw.strip()) if p and p not in (".", "..")]
    if not parts:
        return Path(".")
    return Path(*[clean_name(p, 80) for p in parts])


def fix_mojibake(text: str) -> str:
    """Fix UTF-8 bytes decoded as latin-1 in HTTP headers (e.g. 'SESIÃ“N' -> 'SESIÓN')."""
    try:
        return text.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return text


def fmt_date(dt: datetime | None, with_time: bool = False) -> str:
    if not dt:
        return "No date"
    return dt.strftime("%Y-%m-%d %H:%M" if with_time else "%Y-%m-%d")


def section_letter(index: int) -> str:
    """Convert 0 -> 'a', 1 -> 'b', ..., 25 -> 'z', 26 -> 'aa', ..."""
    chars = []
    n = index
    while True:
        chars.append(chr(ord("a") + (n % 26)))
        n = n // 26 - 1
        if n < 0:
            break
    return "".join(reversed(chars))


# ── Moodle Auth & Courses ─────────────────────────────────────────────────────

def load_config(path: Path) -> dict[str, str | None]:
    """Read BASE_URL, USER, PASSWORD from moodle_config.md (creating defaults if missing)."""
    defaults: dict[str, str | None] = {
        "BASE_URL": None,
        "USER": None,
        "PASSWORD": None,
    }
    if not path.exists():
        path.write_text("BASE_URL = None\nUSER = None\nPASSWORD = None\n", encoding="utf-8")
        return defaults

    for line in path.read_text(encoding="utf-8").splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#") or "=" not in stripped:
            continue
        key, val = stripped.split("=", 1)
        key = key.strip().upper()
        val = val.strip().strip('"').strip("'").strip()
        if key in defaults:
            defaults[key] = None if val == "" or val.lower() == "none" else val
    return defaults


def ask_password(prompt: str) -> str:
    """Read a hidden password; typing 'exit' quits cleanly."""
    val = getpass.getpass(prompt)
    if val.strip().lower() == "exit":
        print("\n  Goodbye!")
        raise SystemExit(0)
    return val


def validate_moodle_url(session: requests.Session, url: str) -> tuple[str | None, str]:
    """
    Check that url is a reachable Moodle instance by probing /login/index.php.
    Returns (normalized_base_url, login_token) or (None, "") if invalid.
    """
    clean_url = url.strip().rstrip("/")
    parsed = urlparse(clean_url)
    if parsed.scheme not in ("http", "https") or not parsed.netloc:
        print("  ! URL must start with http:// or https://")
        return None, ""

    # Strip trailing /login/index.php or /my/courses.php if user pasted a full page URL
    for suffix in ("/login/index.php", "/my/courses.php", "/my"):
        if clean_url.lower().endswith(suffix):
            clean_url = clean_url[: -len(suffix)].rstrip("/")

    # Try {url}/login/index.php first, then {url}/moodle/login/index.php if needed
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
            text_low = page.text.lower()
            is_moodle = (
                "logintoken" in text_low
                or "moodle" in text_low
                or 'name="username"' in text_low
            )
            if not is_moodle:
                last_err = f"Not a Moodle login page: {page.url}"
                continue

            # Derive the REAL base URL from the final redirected login URL (e.g. keeps /moodle)
            final_parsed = urlparse(page.url)
            final_path = re.sub(r"/login/index\.php.*$", "", final_parsed.path, flags=re.I).rstrip("/")
            resolved_base = f"{final_parsed.scheme}://{final_parsed.netloc}{final_path}"

            soup = BeautifulSoup(page.text, "html.parser")
            token_input = soup.find("input", {"name": "logintoken"})
            login_token = token_input["value"] if token_input else ""
            return resolved_base, login_token
        except Exception as e:
            last_err = f"Could not connect to '{login_url}': {e}"

    print(f"  ! {last_err or 'Invalid Moodle URL.'}")
    return None, ""


def make_session() -> tuple[requests.Session, str]:
    global BASE_URL
    s = requests.Session()
    s.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
    })

    print_header("Moodle Downloader")
    print("│  Type 'exit' at any prompt to quit.")
    print(f"│  Config: {CONFIG_PATH}")
    print_footer()

    cfg = load_config(CONFIG_PATH)

    # 1) Verify BASE_URL (from moodle_config.md or prompt)
    candidate_url = cfg["BASE_URL"]
    login_token = ""
    while True:
        if not candidate_url:
            candidate_url = ask_input("\n  Moodle BASE_URL (or 'exit'): ")
        valid_url, login_token = validate_moodle_url(s, candidate_url)
        if valid_url:
            BASE_URL = valid_url
            print(f"  ✓ Connected to Moodle: {BASE_URL}")
            break
        candidate_url = None  # Re-prompt on invalid URL

    login_url = f"{BASE_URL}/login/index.php"
    cfg_user = cfg["USER"]
    cfg_pass = cfg["PASSWORD"]
    first_attempt = True

    # 2) Verify USER and PASSWORD (retry loop on failure, 'exit' allowed)
    while True:
        if first_attempt:
            username = cfg_user if cfg_user is not None else ask_input("\n  Username (código): ")
            password = cfg_pass if cfg_pass is not None else ask_password("  Password (hidden): ")
            first_attempt = False
        else:
            # Refresh login token before retrying
            _, login_token = validate_moodle_url(s, BASE_URL)
            username = ask_input("\n  Username (código, or 'exit'): ")
            password = ask_password("  Password (hidden, or 'exit'): ")

        data = {
            "username": username,
            "password": password,
            "logintoken": login_token,
        }
        try:
            resp = s.post(login_url, data=data, timeout=25, allow_redirects=True)
        except Exception as e:
            print(f"  ✗ Connection error during login: {e}. Try again (or type 'exit').")
            continue

        resp_low = resp.text.lower()
        if "/login/" in resp.url or "loginerrors" in resp_low or "invalidlogin" in resp_low:
            print("  ✗ Login failed. Check your username/password and try again (or type 'exit').")
            continue

        try:
            courses_page = s.get(f"{BASE_URL}/my/courses.php", timeout=25, allow_redirects=True)
        except Exception as e:
            print(f"  ✗ Connection error verifying login: {e}. Try again (or type 'exit').")
            continue

        cp_low = courses_page.text.lower()
        is_logged_in = (
            "/login/" not in courses_page.url
            and "logout.php?sesskey=" in cp_low
            and "notloggedin" not in cp_low
        )
        if not is_logged_in:
            print("  ✗ Login failed. Check your username/password and try again (or type 'exit').")
            continue

        m = (
            re.search(r'"sesskey":"([^"]+)"', courses_page.text)
            or re.search(r'M\.cfg\.sesskey\s*=\s*["\']([^"\']+)["\']', courses_page.text)
            or re.search(r'name="sesskey"\s+value="([^"]+)"', courses_page.text)
        )
        sesskey = m.group(1) if m else ""
        if not sesskey:
            print("  ✗ Login failed (could not verify session key). Try again (or type 'exit').")
            continue

        print("  ✓ Login successful.")
        return s, sesskey


def _parse_course_links(container) -> list[dict]:
    seen: set[int] = set()
    courses: list[dict] = []
    for a in container.select('a[href*="/course/view.php?id="]'):
        href = a.get("href", "")
        qs = parse_qs(urlparse(href).query)
        if "id" not in qs or not qs["id"][0].isdigit():
            continue
        cid = int(qs["id"][0])
        name = a.get_text(" ", strip=True)
        if cid in seen or not name:
            continue
        seen.add(cid)
        courses.append({"id": cid, "fullname": name, "url": urljoin(BASE_URL, href)})
    return courses


def get_current_semester_courses(session: requests.Session, sesskey: str) -> list[dict]:
    """
    If a 'Semestre actual' tab exists (e.g. Univalle), load only those courses.
    Otherwise, load ALL enrolled courses (works on any standard Moodle instance).
    """
    r = session.get(f"{BASE_URL}/my/courses.php", timeout=25)
    soup = BeautifulSoup(r.text, "html.parser")

    # 1) Use 'Semestre actual' tab only if this Moodle instance actually has one
    container = None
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
                break

    if container:
        courses = _parse_course_links(container)
        if courses:
            return courses

    # 2) Otherwise load ALL enrolled courses via Moodle's standard AJAX endpoint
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
            ar = session.post(ajax_url, json=payload, timeout=25)
            data = ar.json()
            if isinstance(data, list) and not data[0].get("error"):
                all_courses = data[0].get("data", {}).get("courses", [])
                if all_courses:
                    return [
                        {
                            "id": c["id"],
                            "fullname": c.get("fullname", c.get("shortname", "Unnamed")),
                            "url": c.get("viewurl") or f"{BASE_URL}/course/view.php?id={c['id']}",
                        }
                        for c in all_courses
                    ]
        except Exception:
            pass

    # 3) Final fallback: parse all course links directly from /my/courses.php
    return _parse_course_links(soup)


# ── Resource Discovery & Download ─────────────────────────────────────────────

def add_query_param(url: str, key: str, value: str) -> str:
    parsed = urlparse(url)
    qs = parse_qs(parsed.query, keep_blank_values=True)
    qs[key] = [value]
    return urlunparse(parsed._replace(query=urlencode(qs, doseq=True)))


def extract_embedded_pluginfile_url(html_text: str, base_url: str) -> str | None:
    soup = BeautifulSoup(html_text, "html.parser")
    selectors = [
        ('object[data*="/pluginfile.php/"]', "data"),
        ('iframe[src*="/pluginfile.php/"]', "src"),
        ('embed[src*="/pluginfile.php/"]', "src"),
        ('source[src*="/pluginfile.php/"]', "src"),
        ('a[href*="/pluginfile.php/"]', "href"),
    ]
    for css, attr in selectors:
        el = soup.select_one(css)
        if el and el.get(attr):
            return urljoin(base_url, el.get(attr))

    m = re.search(r'(https?://[^"\'<>\s\\]+/pluginfile\.php/[^"\'<>\s\\]+)', html_text)
    if m:
        return m.group(1)
    m_rel = re.search(r'(/moodle/pluginfile\.php/[^"\'<>\s\\]+)', html_text)
    if m_rel:
        return urljoin(base_url, m_rel.group(1))
    return None


def resolve_name_from_response(resp: requests.Response, fallback_name: str) -> str:
    fallback = clean_name(fix_mojibake(fallback_name), 120)
    filename = None

    cd = resp.headers.get("Content-Disposition", "")
    m_utf = re.search(r"filename\*\s*=\s*UTF-8''([^;]+)", cd, re.I)
    m_std = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m_utf:
        raw_name = unquote(m_utf.group(1), encoding="utf-8", errors="replace")
        filename = clean_name(raw_name, 120)
    elif m_std:
        raw_name = fix_mojibake(unquote(m_std.group(1).strip(), encoding="utf-8", errors="replace"))
        filename = clean_name(raw_name, 120)

    if not filename or not Path(filename).suffix:
        path_name = unquote(Path(urlparse(resp.url).path).name, encoding="utf-8", errors="replace")
        if path_name and "." in path_name and not path_name.lower().endswith(".php"):
            filename = clean_name(fix_mojibake(path_name), 120)

    if not filename:
        filename = fallback

    if not Path(filename).suffix:
        ctype = resp.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
        ext = MIME_TO_EXT.get(ctype, "")
        if ext:
            filename += ext

    return filename


def resolve_resource_metadata(
    session: requests.Session, url: str, fallback_name: str
) -> tuple[str, datetime | None, str, bool]:
    """Unwrap Moodle resource HTML pages and return (filename, file_dt, final_url, is_real_file)."""
    if "/mod/page/view.php" in url:
        name = clean_name(fallback_name, 115)
        if not name.lower().endswith(".html"):
            name += ".html"
        return name, None, url, True

    candidate_url = add_query_param(url, "redirect", "1") if "/mod/resource/view.php" in url else url

    for _ in range(2):
        try:
            with session.get(candidate_url, stream=True, allow_redirects=True, timeout=20) as r:
                ctype = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
                if ctype == "text/html" and "/pluginfile.php/" not in r.url:
                    embedded = extract_embedded_pluginfile_url(r.text, r.url)
                    if embedded and embedded != candidate_url:
                        candidate_url = embedded
                        continue
                    return clean_name(fallback_name, 120), None, r.url, False

                filename = resolve_name_from_response(r, fallback_name)
                lm = r.headers.get("Last-Modified")
                file_dt = (
                    parsedate_to_datetime(lm).astimezone().replace(tzinfo=None) if lm else None
                )
                return filename, file_dt, r.url, True
        except Exception:
            break

    return clean_name(fallback_name, 120), None, candidate_url, False


def extract_date_from_section(sec_el, sec_name: str) -> datetime | None:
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

    month_pat = "|".join(SPANISH_MONTHS.keys())
    m_txt = re.search(
        rf"\b(\d{{1,2}})\s+(?:de\s+)?({month_pat})(?:\s+(?:de\s+)?(20\d{{2}}))?\b",
        text.lower(),
    )
    if m_txt:
        day = int(m_txt.group(1))
        month = SPANISH_MONTHS[m_txt.group(2)]
        year = int(m_txt.group(3)) if m_txt.group(3) else datetime.now().year
        try:
            return datetime(year, month, day)
        except ValueError:
            pass

    return None


def extract_clean_section_title(sec) -> str:
    """Extract clean section title without Moodle's screen-reader / collapse / bulk-select text."""
    # Try the tightest title selector first
    title_el = sec.select_one(
        ".sectionname a, .sectionname, h3.sectionname, [data-for='section_title'] a, "
        "[data-for='section_title'], h2, h3"
    )
    if not title_el:
        return "General"

    # Prefer the exact data attribute if Moodle provides it
    raw = title_el.get_text(" ", strip=True)
    # Strip Moodle bulk-select / collapse accessibility noise
    raw = re.sub(r"^\s*(Seleccionar sección|Select section)\s+", "", raw, flags=re.I)
    raw = re.split(r"\s+(?:Colapsar|Expandir|Collapse|Expand)\b", raw, maxsplit=1, flags=re.I)[0]
    raw = re.sub(r"\s+", " ", raw).strip()
    return raw or "General"


def fetch_course_files(
    session: requests.Session,
    course_url: str,
    last_n_sections: int | None = None,
    resolve_metadata: bool = True,
) -> list[dict]:
    resp = session.get(course_url, timeout=25)
    if "/login/" in resp.url:
        raise SystemExit("  ✗ Session expired. Please re-run the script to log in again.")

    soup = BeautifulSoup(resp.text, "html.parser")
    sections = soup.select("li.section, div.course-section, [data-for='section']") or [soup]

    per_section_items: list[tuple[str, datetime | None, list[dict]]] = []
    seen_urls: set[str] = set()

    for sec_idx, sec in enumerate(sections):
        sec_name = extract_clean_section_title(sec)
        sec_dt = extract_date_from_section(sec, sec_name)
        sec_items: list[dict] = []

        for a in sec.select('a[href*="/mod/resource/view.php"], a[href*="/pluginfile.php/"]'):
            href = urljoin(course_url, a.get("href", ""))
            if href in seen_urls:
                continue
            seen_urls.add(href)
            label = re.sub(
                r"\s+(Archivo|File)$", "", a.get_text(" ", strip=True), flags=re.I
            ).strip()
            sec_items.append({
                "url": href,
                "label": label or "file",
                "section": sec_name,
                "section_order": sec_idx,
                "sec_dt": sec_dt,
            })

        # Moodle Page activities (/mod/page/view.php) — saved as clean standalone .html
        for a in sec.select('a[href*="/mod/page/view.php"]'):
            href = urljoin(course_url, a.get("href", ""))
            parsed_page = urlparse(href)
            clean_href = urlunparse(parsed_page._replace(fragment=""))
            if clean_href in seen_urls:
                continue
            seen_urls.add(clean_href)
            label = re.sub(
                r"\s+(Página|Pagina|Page)$", "", a.get_text(" ", strip=True), flags=re.I
            ).strip()
            sec_items.append({
                "url": clean_href,
                "label": label or "page",
                "section": sec_name,
                "section_order": sec_idx,
                "sec_dt": sec_dt,
            })

        for a in sec.select('a[href*="/mod/folder/view.php"]'):
            folder_url = urljoin(course_url, a.get("href", ""))
            if folder_url in seen_urls:
                continue
            seen_urls.add(folder_url)
            try:
                fr = session.get(folder_url, timeout=20)
                fsoup = BeautifulSoup(fr.text, "html.parser")
                for fa in fsoup.select('a[href*="/pluginfile.php/"]'):
                    furl = urljoin(folder_url, fa.get("href", ""))
                    if furl in seen_urls:
                        continue
                    seen_urls.add(furl)
                    flabel = fa.get_text(" ", strip=True) or "file"
                    sec_items.append({
                        "url": furl,
                        "label": flabel,
                        "section": sec_name,
                        "section_order": sec_idx,
                        "sec_dt": sec_dt,
                    })
            except Exception:
                pass

        if sec_items:
            per_section_items.append((sec_name, sec_dt, sec_items))

    if last_n_sections is not None and per_section_items:
        target_sections = per_section_items[-last_n_sections:]
    else:
        target_sections = per_section_items

    if not resolve_metadata:
        for _, sec_dt, sec_items in target_sections:
            if sec_dt is None and sec_items:
                probed_dt = None
                for probe_item in sec_items[:2]:
                    _, pdt, _, _ = resolve_resource_metadata(
                        session, probe_item["url"], probe_item["label"]
                    )
                    if pdt:
                        probed_dt = pdt
                        break
                fallback_dt = probed_dt or datetime.now()
                for it in sec_items:
                    it["sec_dt"] = fallback_dt

        raw_items = [item for _, _, items in target_sections for item in items]
        print(f"  ✓ Loaded {len(raw_items)} resource(s) (fast mode).")
        return [
            {
                "filename": clean_name(item["label"], 120),
                "fileurl": item["url"],
                "section": item["section"],
                "section_order": item["section_order"],
                "file_dt": item["sec_dt"],
                "resolved": False,
            }
            for item in raw_items
        ]

    raw_items = [item for _, _, items in target_sections for item in items]
    print(f"  ↻ Inspecting {len(raw_items)} resource(s)...")
    files: list[dict] = []
    seen_final_urls: set[str] = set()
    section_fallback_dt: dict[str, datetime] = {}

    for item in raw_items:
        fname, fdt, final_url, is_real = resolve_resource_metadata(
            session, item["url"], item["label"]
        )
        if not is_real or final_url in seen_final_urls:
            continue
        seen_final_urls.add(final_url)
        if fdt:
            section_fallback_dt.setdefault(item["section"], fdt)
        resolved_dt = (
            fdt
            or item["sec_dt"]
            or section_fallback_dt.get(item["section"])
            or datetime.now()
        )
        files.append({
            "filename": fname,
            "fileurl": final_url,
            "section": item["section"],
            "section_order": item["section_order"],
            "file_dt": resolved_dt,
            "resolved": True,
        })
    return files


def save_moodle_page_html(session: requests.Session, page_url: str, dest: Path) -> Path:
    """Download a Moodle Page (/mod/page/view.php) as a clean standalone UTF-8 HTML file."""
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
    title = dest.stem
    inner_html = str(content) if content else r.text
    doc = (
        "<!DOCTYPE html>\n"
        '<html lang="es"><head><meta charset="utf-8">'
        f"<title>{title}</title>"
        "<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:860px;"
        "margin:2rem auto;padding:0 1rem;line-height:1.6;color:#222}"
        "img{max-width:100%;height:auto}table{border-collapse:collapse;width:100%}"
        "td,th{border:1px solid #ddd;padding:6px 10px}</style></head><body>"
        f"<h1>{title}</h1>\n{inner_html}\n</body></html>\n"
    )
    if dest.suffix.lower() != ".html":
        dest = dest.with_suffix(".html")
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(doc, encoding="utf-8")
    return dest


def download_file(session: requests.Session, fileurl: str, dest: Path) -> Path:
    """
    Download a file and create its parent folder ONLY after confirming a valid
    response (prevents empty/orphaned folders on errors or 'back').
    """
    if "/mod/page/view.php" in fileurl:
        return save_moodle_page_html(session, fileurl, dest)

    target_url = fileurl

    for _ in range(2):
        with session.get(target_url, stream=True, allow_redirects=True, timeout=60) as r:
            r.raise_for_status()
            ctype = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()

            if ctype == "text/html" and "/pluginfile.php/" not in r.url:
                embedded = extract_embedded_pluginfile_url(r.text, r.url)
                if embedded and embedded != target_url:
                    target_url = embedded
                    continue
                raise RuntimeError("Returned an HTML page instead of a file.")

            resolved = resolve_name_from_response(r, dest.name)
            if Path(resolved).suffix:
                dest = dest.with_name(resolved)

            it = r.iter_content(chunk_size=8192)
            first_chunk = next(it, b"")

            if not dest.suffix and first_chunk:
                if first_chunk.startswith(b"%PDF"):
                    dest = dest.with_suffix(".pdf")
                elif first_chunk.startswith(b"\x89PNG"):
                    dest = dest.with_suffix(".png")
                elif first_chunk.startswith(b"\xff\xd8\xff"):
                    dest = dest.with_suffix(".jpg")
                elif first_chunk.startswith(b"GIF8"):
                    dest = dest.with_suffix(".gif")
                elif first_chunk.startswith(b"PK\x03\x04"):
                    dest = dest.with_suffix(".zip")

            # Safe to create folders now that we have valid file content
            dest.parent.mkdir(parents=True, exist_ok=True)
            with open(dest, "wb") as f:
                if first_chunk:
                    f.write(first_chunk)
                for chunk in it:
                    if chunk:
                        f.write(chunk)
            return dest

    raise RuntimeError("Could not resolve a downloadable file URL.")


# ── Interactive Prompts ───────────────────────────────────────────────────────

def select_course(courses: list[dict]) -> dict:
    print_header("Courses — Current Semester")
    for i, c in enumerate(courses, start=1):
        print(f"│  [{i}] {c['fullname']}")
    print_footer()

    while True:
        choice = ask_input(f"  > Course (1-{len(courses)}, exit): ", allow_courses=False)
        if isinstance(choice, str) and choice.isdigit():
            idx = int(choice)
            if 1 <= idx <= len(courses):
                return courses[idx - 1]
        print(f"  ! Enter a number from 1 to {len(courses)}, or 'exit'.")


def select_load_mode() -> tuple[int | None, bool, bool] | object:
    """Return (last_n_sections_or_None, resolve_metadata, auto_download_all) or BACK."""
    print_header("Load Mode")
    print("│  [a] load All files — fast (extensions resolved on download)")
    print("│  [b] load All files — full (shows real extensions upfront)")
    print("│  [c] Download ALL from last section (auto-select)")
    print("│  [d] Download ALL from course (auto-select)")
    print("│  [1-20] load Last N sections — fast")
    print_footer()

    while True:
        choice = ask_input("  > Mode (a-d, 1-20, back, courses, exit): ", allow_back=True)
        if choice is BACK:
            return BACK
        low = choice.lower()
        if low == "a":
            return None, False, False
        if low == "b":
            return None, True, False
        if low == "c":
            return 1, True, True
        if low == "d":
            return None, True, True
        if low.isdigit() and 1 <= int(low) <= 20:
            return int(low), False, False
        print("  ! Enter a, b, c, d, a number 1-20, 'back', 'courses', or 'exit'.")


def display_files_grouped(files: list[dict]) -> tuple[list[dict], dict[str, list[int]]]:
    groups: dict[str, list[dict]] = defaultdict(list)
    for f in files:
        groups[fmt_date(f["file_dt"], with_time=False)].append(f)

    sorted_dates = sorted(groups.keys())
    indexed: list[dict] = []
    section_map: dict[str, list[int]] = {}
    sec_counter = 0

    print_header("Course Files (oldest → newest)")
    for date_label in sorted_dates:
        print(f"│\n│  ▸ {date_label}")
        last_section: str | None = None
        current_key: str | None = None
        for f in sorted(
            groups[date_label],
            key=lambda x: (x.get("section_order", 0), x["filename"].lower()),
        ):
            if f["section"] != last_section:
                current_key = section_letter(sec_counter)
                sec_counter += 1
                section_map[current_key] = []
                print(f"│    [{current_key}] {f['section']}")
                last_section = f["section"]
            indexed.append(f)
            idx = len(indexed)
            section_map[current_key].append(idx)
            print(f"│      {idx:>2}. {f['filename']}")
    print_footer()
    return indexed, section_map


def parse_selection(
    raw: str, max_idx: int, section_map: dict[str, list[int]]
) -> tuple[list[int], list[str]]:
    selected: list[int] = []
    seen: set[int] = set()
    errors: list[str] = []
    skeys = list(section_map.keys())
    spos = {k: i for i, k in enumerate(skeys)}

    for part in raw.strip().split():
        low = part.lower()
        if low in section_map:
            for n in section_map[low]:
                if n not in seen:
                    selected.append(n)
                    seen.add(n)
            continue
        if "-" in part:
            bounds = part.split("-", 1)
            left, right = bounds[0].strip().lower(), bounds[1].strip().lower()
            if len(bounds) == 2 and left.isdigit() and right.isdigit():
                start, end = sorted((int(left), int(right)))
                if start < 1 or end > max_idx:
                    errors.append(f"'{part}' out of range (1-{max_idx})")
                for n in range(max(1, start), min(max_idx, end) + 1):
                    if n not in seen:
                        selected.append(n)
                        seen.add(n)
            elif len(bounds) == 2 and left.isalpha() and right.isalpha():
                if left in spos and right in spos:
                    s_start, s_end = sorted((spos[left], spos[right]))
                    for k in skeys[s_start : s_end + 1]:
                        for n in section_map[k]:
                            if n not in seen:
                                selected.append(n)
                                seen.add(n)
                else:
                    rng = f"{skeys[0]}-{skeys[-1]}" if skeys else "none"
                    errors.append(f"'{part}' out of range ({rng})")
            else:
                errors.append(f"'{part}' invalid range")
        elif part.isdigit():
            n = int(part)
            if 1 <= n <= max_idx:
                if n not in seen:
                    selected.append(n)
                    seen.add(n)
            else:
                errors.append(f"'{part}' out of range (1-{max_idx})")
        else:
            errors.append(f"'{part}' unrecognized")

    return selected, errors


def prompt_file_selection(max_idx: int, section_map: dict[str, list[int]]) -> list[int] | object:
    while True:
        raw = ask_input(
            "  > Select (1 2, 1-3, a, a-c), Enter = ALL, back, courses, exit: ",
            allow_back=True,
        )
        if raw is BACK:
            return BACK
        if raw == "":
            return list(range(1, max_idx + 1))
        picks, errors = parse_selection(raw, max_idx, section_map)
        for err in errors:
            print(f"  ! Ignored: {err}")
        if picks:
            return picks
        print("  ! No valid selection. Try numbers, ranges, section letters, Enter, 'back', 'courses', or 'exit'.")


def select_destination_dir(start_dir: Path) -> Path | object:
    """
    Interactive directory navigator acting like cd / mkdir / cd ..
    Starts at the exact directory where the program was called and allows
    'cd ..' / 'cd..' all the way up to the filesystem root.
    Directories are NEVER created on disk until files are actually downloaded.
    """
    current = start_dir.resolve()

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

        print_header("Save Destination (cd / mkdir / cd ..)")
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
        print("│")
        print("│  index = open folder   | name = create/enter folder")
        print("│  cd .. = parent folder | Enter = save here")
        print("│  back  = Moodle files  | courses = courses | exit = quit")
        print_footer()

        raw = ask_input("  > Destination: ", allow_back=True)
        if raw is BACK:
            return BACK
        if raw.lower() in ("cd ..", "cd.."):
            parent = current.parent
            if parent == current:
                print("  ! Already at filesystem root.")
            else:
                current = parent
            continue
        if raw == "":
            return current
        if raw.isdigit():
            idx = int(raw)
            if 1 <= idx <= len(subdirs):
                current = subdirs[idx - 1]
                continue
            print(f"  ! Enter 1-{len(subdirs)}, a folder name, 'cd ..', Enter, 'back', or 'exit'.")
            continue

        rel = clean_rel_path(raw)
        if str(rel) == ".":
            print("  ! Enter a valid folder name.")
            continue
        target = current / rel
        if target.exists() and target.is_file():
            print(f"  ! '{target.name}' is a file. Choose another name.")
            continue
        current = target


def extract_course_tab_rows(html_text: str, course_url: str) -> list[list[dict]]:
    """
    Detect Moodle 'onetopic' tab rows (top-level tabs, sub-tabs, sub-sub-tabs).
    Scoped to the main course content so messaging drawer tabs ('Contactos',
    'Peticiones', etc.) are never mistaken for course sections.
    """
    soup = BeautifulSoup(html_text, "html.parser")
    qs_course = parse_qs(urlparse(course_url).query)
    course_id = qs_course.get("id", [""])[0]
    if not course_id:
        return []

    scope = soup.select_one("#region-main, main, .course-content") or soup
    rows: list[list[dict]] = []
    seen_row_sigs: set[tuple[str, ...]] = set()

    for tablist in scope.select("ul.nav-tabs, div.onetopic-tabs ul, [role='tablist']"):
        # Skip messaging drawer / popover / navbar tablists (match exact class tokens, not 'drawers' layout wrapper)
        if tablist.find_parent(attrs={"data-region": "message-drawer"}) or tablist.find_parent(
            class_=lambda c: c and bool(
                {"message-drawer", "popover-region", "navbar"} & set(c if isinstance(c, list) else c.split())
            )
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
            clean_href = urlunparse(parsed._replace(fragment=""))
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
            row_items.append({"title": title, "url": clean_href, "active": is_active})

        if len(row_items) >= 2:
            sig = tuple(item["url"] for item in row_items)
            if sig not in seen_row_sigs:
                seen_row_sigs.add(sig)
                rows.append(row_items)

    return rows


def page_has_downloadables(html_text: str) -> bool:
    """Return True if a Moodle course/tab HTML contains at least one downloadable resource or Page."""
    soup = BeautifulSoup(html_text, "html.parser")
    scope = soup.select_one("#region-main, main, .course-content") or soup
    return bool(
        scope.select_one(
            'a[href*="/mod/resource/view.php"], '
            'a[href*="/pluginfile.php/"], '
            'a[href*="/mod/folder/view.php"], '
            'a[href*="/mod/page/view.php"]'
        )
    )


def select_course_tab(
    session: requests.Session,
    course: dict,
    initial_stack: list[tuple[str, str, int]] | None = None,
    page_cache: dict[str, str] | None = None,
    visible_cache: dict[tuple[str, int], list[dict]] | None = None,
) -> tuple[str, list[tuple[str, str, int]] | None] | object:
    """
    If a course uses nested tabs (Moodle onetopic format), let the user navigate
    them like folders (index / cd .. / Enter / back / exit).
    - Hides empty leaf tabs that have neither sub-tabs nor downloadable files.
    - Disables Enter while inside a tab that still has sub-tabs.
    Returns (chosen_url, stack) for tabbed courses, (course['url'], None) for normal
    courses, or BACK to return to course selection.
    """
    if page_cache is None:
        page_cache = {}
    if visible_cache is None:
        visible_cache = {}

    def fetch_html(url: str) -> str:
        if url not in page_cache:
            r = session.get(url, timeout=25)
            if "/login/" in r.url:
                raise SystemExit("  ✗ Session expired. Please re-run the script to log in again.")
            page_cache[url] = r.text
        return page_cache[url]

    def get_visible_tabs(current_url: str, depth: int) -> list[dict]:
        key = (current_url, depth)
        if key in visible_cache:
            return visible_cache[key]
        html = fetch_html(current_url)
        rows = extract_course_tab_rows(html, current_url)
        raw_row = rows[depth] if depth < len(rows) else []
        kept: list[dict] = []
        for tab in raw_row:
            tab_html = fetch_html(tab["url"])
            sub_rows = extract_course_tab_rows(tab_html, tab["url"])
            if len(sub_rows) > depth + 1 or page_has_downloadables(tab_html):
                kept.append(tab)
        visible_cache[key] = kept
        return kept

    root_html = fetch_html(course["url"])
    root_rows = extract_course_tab_rows(root_html, course["url"])
    if not root_rows:
        return course["url"], None

    # Preserve navigation stack when returning with 'back' from Load Mode
    stack: list[tuple[str, str, int]] = (
        list(initial_stack) if initial_stack else [(course["fullname"], course["url"], 0)]
    )

    while True:
        _, current_url, depth = stack[-1]
        active_row = get_visible_tabs(current_url, depth)
        breadcrumb = " / ".join(name for name, _, _ in stack)

        print_header("Course Sections (tabbed course)")
        print(f"│  Current: {breadcrumb}")
        print("│")
        if active_row:
            for i, tab in enumerate(active_row, start=1):
                mark = " *" if tab["active"] else ""
                print(f"│  [{i}] {tab['title']}/{mark}")
            print("│")
            print("│  index = open tab/folder | cd .. = parent tab")
            print("│  courses = courses       | exit  = quit")
        else:
            print("│  (no sub-tabs inside this section)")
            print("│")
            print("│  Enter = load files here | cd .. = parent tab")
            print("│  courses = courses       | exit  = quit")
        print_footer()

        raw = ask_input("  > Section: ")
        if raw.lower() in ("cd ..", "cd.."):
            if len(stack) > 1:
                stack.pop()
            else:
                print("  ! Already at top level of the course.")
            continue
        if raw == "":
            if active_row:
                print("  ! This section has sub-tabs. Open one first to load its files.")
                continue
            return current_url, stack
        if raw.isdigit():
            idx = int(raw)
            if 1 <= idx <= len(active_row):
                chosen = active_row[idx - 1]
                stack.append((chosen["title"], chosen["url"], depth + 1))
                continue
            print(f"  ! Enter 1-{len(active_row)}, 'cd ..', 'courses', or 'exit'.")
            continue
        print("  ! Invalid input. Enter a number, 'cd ..', 'courses', or 'exit'.")


def post_download_menu() -> str | object:
    print_header("Next Step")
    print("│  [1] Choose another load mode")
    print("│  [2] Choose another course")
    print_footer()

    while True:
        choice = ask_input("  > Option (1-2, back, courses, exit): ", allow_back=True)
        if choice is BACK:
            return BACK
        if choice in ("1", "2"):
            return choice
        print("  ! Enter 1, 2, 'back', or 'exit'.")


# ── Main Loop ─────────────────────────────────────────────────────────────────

def main() -> None:
    try:
        session, sesskey = make_session()
        courses = get_current_semester_courses(session, sesskey)
        if not courses:
            print("  ✗ No current-semester courses found.")
            return

        while True:
            course = select_course(courses)
            tab_stack: list[tuple[str, str, int]] | None = None
            tab_page_cache: dict[str, str] = {}
            tab_visible_cache: dict[tuple[str, int], list[dict]] = {}
            mode_cache: dict[tuple[str, int | None, bool], list[dict]] = {}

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
                    target_course_url, tab_stack = tab_res

                    last_mode: tuple[int | None, bool, bool] | None = None
                    reuse_last_mode = False
                    go_back_to_courses = False

                    while True:
                        if reuse_last_mode and last_mode is not None:
                            last_n, resolve_meta, _ = last_mode
                            auto_download_all = False
                            reuse_last_mode = False
                        else:
                            mode_choice = select_load_mode()
                            if mode_choice is BACK:
                                if tab_stack is None:
                                    go_back_to_courses = True
                                break
                            last_mode = mode_choice
                            last_n, resolve_meta, auto_download_all = mode_choice

                        mode_key = (target_course_url, last_n, resolve_meta)
                        if mode_key not in mode_cache:
                            print(f"\n  ↻ Scanning '{course['fullname']}'...")
                            mode_cache[mode_key] = fetch_course_files(
                                session,
                                target_course_url,
                                last_n_sections=last_n,
                                resolve_metadata=resolve_meta,
                            )
                        else:
                            print("\n  ✓ Using cached list.")

                        shown_files = mode_cache[mode_key]
                        if not shown_files:
                            print("  ! No downloadable files found.")
                            continue

                        if auto_download_all:
                            if last_n == 1:
                                sec_title = shown_files[-1]["section"]
                                print_header(f"Last Section: {sec_title} ({len(shown_files)} file(s))")
                                indexed = sorted(shown_files, key=lambda x: x["filename"].lower())
                                for idx, f in enumerate(indexed, start=1):
                                    print(f"│  {idx:>2}. {f['filename']}")
                                print_footer()
                            else:
                                indexed, _ = display_files_grouped(shown_files)
                            picks = list(range(1, len(indexed) + 1))
                        else:
                            indexed, section_map = display_files_grouped(shown_files)
                            picks = prompt_file_selection(len(indexed), section_map)
                            if picks is BACK:
                                continue

                        dest_dir = select_destination_dir(WORK_DIR)
                        if dest_dir is BACK:
                            if not auto_download_all:
                                reuse_last_mode = True
                            continue

                        print(f"\n  ↻ Processing {len(picks)} file(s) → '{dest_dir}'\n")
                        ok_count = 0
                        skip_count = 0
                        fail_count = 0

                        for n in picks:
                            item = indexed[n - 1]
                            orig_url = item["fileurl"]
                            fname = item["filename"]
                            dl_url = orig_url

                            if not item.get("resolved", True):
                                fname, _, dl_url, is_real = resolve_resource_metadata(
                                    session, orig_url, fname
                                )
                                if not is_real:
                                    print(f"  - SKIP  {item['filename']} (not a downloadable file)")
                                    skip_count += 1
                                    continue

                            target = dest_dir / fname
                            if target.exists():
                                print(f"  - SKIP  {fname} (already exists)")
                                skip_count += 1
                                continue

                            try:
                                saved_path = download_file(session, dl_url, target)
                                size_kb = saved_path.stat().st_size / 1024.0
                                print(f"  ✓ OK    {saved_path.name} ({size_kb:.1f} KB)")
                                ok_count += 1
                            except Exception as e:
                                print(f"  ✗ FAIL  {fname}: {e}")
                                fail_count += 1

                        print(f"\n  Summary: {ok_count} downloaded, {skip_count} skipped, {fail_count} failed.")

                        action = post_download_menu()
                        if action is BACK:
                            reuse_last_mode = True
                        elif action == "1":
                            continue
                        elif action == "2":
                            go_back_to_courses = True
                            break

                    if go_back_to_courses:
                        break
            except GoToCourses:
                continue
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrupted. Goodbye!")


if __name__ == "__main__":
    main()
