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

# Asegura entrada/salida UTF-8 en terminales de Windows (cp1252/cp850), macOS y Linux (incluso con LANG=C)
for _flujo in (sys.stdout, sys.stdin):
    try:
        _flujo.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

RUTA_CONFIG = Path(__file__).resolve().parent / "moodle_config_es.json"
URL_BASE: str | None = None
DIR_TRABAJO = Path.cwd().resolve()
HILOS = 6

# Evita condiciones de carrera al escribir en links.md o reservar nombres de archivo entre varios hilos
_CANDADO_DISCO = threading.Lock()

# Nombres reservados por Windows que fallan incluso si tienen extensión (ej. "CON.pdf")
_RESERVADOS_WIN = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

MIME_A_EXTENSION = {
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
    # Tipos MIME de lenguajes de programación y scripts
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

# Se incluyen meses en español e inglés porque dependen del idioma configurado en cada plataforma Moodle
MESES = {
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

# Patrones de actividades de Moodle recorridos en una sola pasada según el orden real en pantalla:
# (fragmento_url, sufijo_accesibilidad, prefijo, respaldo, tipo)
_TIPOS_ACTIVIDAD = (
    ("/mod/resource/view.php", r"Archivo|File", "", "archivo", "archivo"),
    ("/pluginfile.php/", r"Archivo|File", "", "archivo", "archivo"),
    ("/mod/page/view.php", r"Página|Pagina|Page", "", "pagina", "pagina"),
    ("/mod/url/view.php", r"URL|Enlace|Link", "[ENLACE] ", "enlace", "enlace"),
    ("/mod/assign/view.php", r"Tarea|Assignment", "[TAREA] ", "tarea", "tarea"),
    ("/mod/forum/view.php", r"Foro|Forum", "[FORO] ", "foro", "foro"),
    ("/mod/workshop/view.php", r"Taller|Workshop", "[TALLER] ", "taller", "taller"),
    ("/mod/workshop/submission.php", r"Entrega|Submission", "[ENTREGA] ", "entrega", "entrega"),
)

_SELECTOR_DESCARGABLES = (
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

ATRAS = object()
SUBIR_TAB = object()


class IrACursos(Exception):
    # Señal para saltar directamente a la lista de cursos desde cualquier submenú
    pass


# ── Utilidades de interfaz en consola ─────────────────────────────────────────

def imprimir_encabezado(titulo: str) -> None:
    print(f"\n┌─ {titulo}")
    print("│")


def imprimir_pie(*opciones: str) -> None:
    # Cierra la caja y muestra las opciones repetidas una sola vez fuera de ella
    print("└─────────────────────────────────────────")
    barra = " | ".join(op for op in opciones if op)
    if barra:
        print(f"  {barra}")


def pedir_entrada(
    mensaje: str, permitir_atras: bool = False, permitir_cursos: bool = True
) -> str | object:
    valor = input(mensaje).strip()
    minusc = valor.lower()
    if minusc == "salir":
        print("\n  ¡Hasta luego!")
        raise SystemExit(0)
    if permitir_cursos and minusc == "cursos":
        raise IrACursos()
    if permitir_atras and minusc in ("atras", "atrás"):
        return ATRAS
    return valor


def pedir_contrasena(mensaje: str) -> str:
    valor = getpass.getpass(mensaje)
    if valor.strip().lower() == "salir":
        print("\n  ¡Hasta luego!")
        raise SystemExit(0)
    return valor


# ── Limpieza de nombres, rutas y fechas ───────────────────────────────────────

def limpiar_nombre(nombre: str | None, max_largo: int = 100) -> str:
    # Normaliza acentos descompuestos (NFD de macOS) a NFC para mantener consistencia en todo sistema
    crudo = unicodedata.normalize("NFC", str(nombre or ""))
    limpio = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", crudo).strip(" .")
    if not limpio:
        return "sin_titulo"

    # Solo trata como extensión un '.ext' final corto y alfanumérico; así títulos como
    # "SESIÓN 1.2 PUNTO DE EQUILIBRIO" no se parten por el punto del "1.2".
    m_ext = re.search(r"(\.[A-Za-z0-9]{1,10})$", limpio)
    if m_ext and limpio[: m_ext.start()].strip(" ."):
        raiz = limpio[: m_ext.start()].strip(" .")
        ext = m_ext.group(1)
    else:
        raiz = limpio
        ext = ""

    # Windows bloquea nombres reservados incluso con varios puntos (ej. "CON.1.pdf")
    if raiz.split(".", 1)[0].strip().upper() in _RESERVADOS_WIN:
        raiz = f"_{raiz}"

    limite = max(1, max_largo - len(ext))
    raiz = raiz[:limite].rstrip(" .") or "sin_titulo"

    # Linux (ext4) y macOS (APFS) limitan cada nombre a 255 bytes UTF-8 (tildes/emojis ocupan varios bytes)
    max_bytes_raiz = max(16, 240 - len(ext.encode("utf-8")))
    while len(raiz.encode("utf-8")) > max_bytes_raiz and len(raiz) > 1:
        raiz = raiz[:-1].rstrip(" .") or "sin_titulo"
    return f"{raiz}{ext}"


def limpiar_ruta_relativa(texto: str) -> Path:
    partes = [p for p in re.split(r"[\\/]+", str(texto or "").strip()) if p and p not in (".", "..")]
    if not partes:
        return Path(".")
    return Path(*[limpiar_nombre(p, 80) for p in partes])


def validar_ruta_carpeta(crudo: str | None) -> Path | None:
    """
    Limpia una ruta en Windows, macOS o Linux (incluyendo comillas o espacios escapados al
    arrastrar carpetas a la terminal) y descarta rutas inválidas o que apunten a un archivo.
    """
    if not crudo or not isinstance(crudo, str):
        return None
    texto = unicodedata.normalize("NFC", crudo.strip().strip('"').strip("'").strip())
    if not texto or re.search(r"[\x00-\x1f]", texto):
        return None

    # En Linux/macOS, arrastrar una carpeta a la terminal suele escapar los espacios como '\ '
    if not sys.platform.startswith("win") and "\\ " in texto:
        texto = texto.replace("\\ ", " ")

    # Windows prohíbe < > : " | ? * fuera del prefijo de unidad como "C:"
    if sys.platform.startswith("win"):
        cola = texto[2:] if re.match(r"^[A-Za-z]:", texto) else texto
        if re.search(r'[<>:"|?*]', cola):
            return None
    else:
        # En Linux/macOS se permiten ':' en carpetas, pero descartamos comodines obvios * ? < > | "
        if re.search(r'[<>"|?*]', texto):
            return None

    try:
        resuelta = Path(texto).expanduser().resolve()
        if resuelta.exists() and resuelta.is_file():
            return None
        return resuelta
    except Exception:
        return None


def corregir_codificacion(texto: str) -> str:
    # Algunos servidores envían nombres UTF-8 interpretados como Latin-1 ('SESIÃ“N' -> 'SESIÓN')
    try:
        return texto.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return texto


def interpretar_fecha_http(cabecera: str | None) -> datetime | None:
    if not cabecera:
        return None
    try:
        dt = parsedate_to_datetime(cabecera)
        return dt.astimezone().replace(tzinfo=None) if dt.tzinfo else dt
    except Exception:
        return None


def formatear_fecha(dt: datetime | None, con_hora: bool = False) -> str:
    if not dt:
        return "Sin fecha"
    return dt.strftime("%Y-%m-%d %H:%M" if con_hora else "%Y-%m-%d")


def letra_seccion(indice: int) -> str:
    # 0 -> 'a', 25 -> 'z', 26 -> 'aa', etc.
    caracteres = []
    n = indice
    while True:
        caracteres.append(chr(ord("a") + (n % 26)))
        n = n // 26 - 1
        if n < 0:
            break
    return "".join(reversed(caracteres))


# ── Configuración y concurrencia ──────────────────────────────────────────────

def interpretar_hilos(valor) -> int:
    # Toma los hilos directamente del JSON sin poner un tope máximo; si no es válido, usa 0 (secuencial).
    # En Python bool hereda de int, así que descartamos booleanos explícitamente.
    if isinstance(valor, bool) or valor is None:
        return 0
    if isinstance(valor, int):
        return valor if valor >= 0 else 0
    if isinstance(valor, str) and valor.strip().isdigit():
        return int(valor.strip())
    return 0


def ejecutar_en_paralelo(fn, items: list, hilos: int | None = None) -> list:
    cantidad = HILOS if hilos is None else interpretar_hilos(hilos)
    if cantidad <= 0 or len(items) <= 1:
        return [fn(item) for item in items]
    with ThreadPoolExecutor(max_workers=cantidad) as grupo:
        return list(grupo.map(fn, items))


def config_por_defecto() -> dict:
    return {
        "credenciales": {"usuario": None, "contrasena": None},
        "por_defecto": {"url_base": None, "carpeta_raiz": None, "hilos": 6},
        "cursos": {},
    }


def guardar_configuracion(ruta: Path, config: dict) -> None:
    ruta.write_text(json.dumps(config, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _limpiar_cadena_opcional(val) -> str | None:
    if val is None or isinstance(val, (bool, list, dict)):
        return None
    texto = unicodedata.normalize("NFC", str(val).strip())
    return texto or None


def cargar_configuracion(ruta: Path) -> dict:
    config = config_por_defecto()
    if not ruta.exists():
        guardar_configuracion(ruta, config)
        return config

    try:
        crudo = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(crudo, dict):
            return config
    except Exception:
        print(f"  ! No se pudo leer '{ruta.name}' — usando valores por defecto.")
        return config

    creds = crudo.get("credenciales")
    if isinstance(creds, dict):
        config["credenciales"]["usuario"] = _limpiar_cadena_opcional(creds.get("usuario"))
        config["credenciales"]["contrasena"] = _limpiar_cadena_opcional(creds.get("contrasena"))

    dflt = crudo.get("por_defecto")
    if isinstance(dflt, dict):
        config["por_defecto"]["url_base"] = _limpiar_cadena_opcional(dflt.get("url_base"))
        config["por_defecto"]["carpeta_raiz"] = _limpiar_cadena_opcional(dflt.get("carpeta_raiz"))
        config["por_defecto"]["hilos"] = interpretar_hilos(dflt.get("hilos"))
    else:
        config["por_defecto"]["hilos"] = 0

    mapa_cursos = crudo.get("cursos")
    if isinstance(mapa_cursos, dict):
        cursos_limpios = {}
        for k, v in mapa_cursos.items():
            ck, cv = _limpiar_cadena_opcional(k), _limpiar_cadena_opcional(v)
            if ck and cv:
                cursos_limpios[ck] = cv
        config["cursos"] = cursos_limpios

    return config


def aplicar_config_ejecucion(config: dict) -> None:
    global HILOS, DIR_TRABAJO
    dflt = config.get("por_defecto") if isinstance(config, dict) else None
    if not isinstance(dflt, dict):
        HILOS = 0
        DIR_TRABAJO = Path.cwd().resolve()
        return

    HILOS = interpretar_hilos(dflt.get("hilos"))
    raiz_valida = validar_ruta_carpeta(dflt.get("carpeta_raiz"))
    DIR_TRABAJO = raiz_valida if raiz_valida is not None else Path.cwd().resolve()


def tiene_bandera_config(argv: list[str]) -> bool:
    return "-config" in [str(a).strip().lower() for a in argv]


def analizar_argumentos_cli(argv: list[str]) -> tuple[str | None, int]:
    """
    Analiza banderas opcionales de descarga rápida:
      -last -f      -> ('f', 1)
      -last -s      -> ('s', 1)
      -last -f -x   -> ('f', x)
      -last -s -x   -> ('s', x)
    """
    tokens = [str(a).strip().lower() for a in argv]
    if "-last" not in tokens:
        return None, 0

    resto = tokens[tokens.index("-last") + 1 :]
    modo: str | None = None
    cantidad = 1
    for tok in resto:
        if tok in ("-f", "-s"):
            modo = tok[1:]
        elif re.fullmatch(r"-\d+", tok):
            n = int(tok[1:])
            if n >= 1:
                cantidad = n
        else:
            break
    return (modo, cantidad) if modo else (None, 0)


# ── Autenticación en Moodle y consulta de cursos ──────────────────────────────

def validar_url_moodle(sesion: requests.Session, url: str) -> tuple[str | None, str]:
    url_limpia = str(url or "").strip().rstrip("/")
    analizada = urlparse(url_limpia)
    if analizada.scheme not in ("http", "https") or not analizada.netloc:
        print("  ! La URL debe comenzar con http:// o https://")
        return None, ""

    # Quita sufijos comunes por si el usuario pegó la URL completa desde el navegador
    for sufijo in ("/login/index.php", "/my/courses.php", "/my"):
        if url_limpia.lower().endswith(sufijo):
            url_limpia = url_limpia[: -len(sufijo)].rstrip("/")

    # Algunas universidades alojan Moodle en la raíz del dominio y otras bajo /moodle
    candidatas = [f"{url_limpia}/login/index.php"]
    if not url_limpia.lower().endswith("/moodle"):
        candidatas.append(f"{url_limpia}/moodle/login/index.php")

    ultimo_error = None
    for url_login in candidatas:
        try:
            pagina = sesion.get(url_login, timeout=20, allow_redirects=True)
            if pagina.status_code != 200:
                ultimo_error = f"HTTP {pagina.status_code}: {url_login}"
                continue
            minusc = pagina.text.lower()
            if not ("logintoken" in minusc or "moodle" in minusc or 'name="username"' in minusc):
                ultimo_error = f"No parece una página de acceso de Moodle: {pagina.url}"
                continue

            # Conserva la ruta real tras redirecciones (ej. Univalle redirige / -> /moodle)
            url_final = urlparse(pagina.url)
            ruta_final = re.sub(r"/login/index\.php.*$", "", url_final.path, flags=re.I).rstrip("/")
            base_resuelta = f"{url_final.scheme}://{url_final.netloc}{ruta_final}"

            sopa = BeautifulSoup(pagina.text, "html.parser")
            campo_token = sopa.find("input", {"name": "logintoken"})
            return base_resuelta, (campo_token["value"] if campo_token and campo_token.has_attr("value") else "")
        except Exception as e:
            ultimo_error = f"No se pudo conectar a '{url_login}': {e}"

    print(f"  ! {ultimo_error or 'URL de Moodle no válida.'}")
    return None, ""


def crear_sesion(config: dict) -> tuple[requests.Session, str, str]:
    global URL_BASE
    aplicar_config_ejecucion(config)

    sesion = requests.Session()
    tam_pool = max(10, HILOS + 4)
    adaptador = HTTPAdapter(pool_connections=tam_pool, pool_maxsize=tam_pool)
    sesion.mount("https://", adaptador)
    sesion.mount("http://", adaptador)
    sesion.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
    })

    imprimir_encabezado("Descargador de Moodle")
    print(f"│  Configuración: {RUTA_CONFIG}")
    print(f"│  Hilos: {HILOS} | Carpeta raíz: {DIR_TRABAJO}")
    imprimir_pie("salir = terminar")

    # 1. Validar URL base de Moodle
    url_candidata = config["por_defecto"]["url_base"]
    token_login = ""
    while True:
        if not url_candidata:
            url_candidata = pedir_entrada("\n  > URL_BASE de Moodle: ", permitir_cursos=False)
        url_valida, token_login = validar_url_moodle(sesion, url_candidata)
        if url_valida:
            URL_BASE = url_valida
            print(f"  ✓ Conectado a Moodle: {URL_BASE}")
            break
        url_candidata = None

    # 2. Iniciar sesión y comprobar que realmente tengamos sesión activa
    url_login = f"{URL_BASE}/login/index.php"
    usuario_cfg = config["credenciales"]["usuario"]
    contrasena_cfg = config["credenciales"]["contrasena"]
    primer_intento = True

    while True:
        if primer_intento:
            usuario = usuario_cfg or ""
            while not usuario:
                usuario = pedir_entrada("\n  > Usuario (código): ", permitir_cursos=False)
                if not usuario:
                    print("  ! El usuario no puede estar vacío.")
            contrasena = contrasena_cfg if contrasena_cfg is not None else pedir_contrasena("  > Contraseña (oculta): ")
            primer_intento = False
        else:
            _, token_login = validar_url_moodle(sesion, URL_BASE)
            usuario = ""
            while not usuario:
                usuario = pedir_entrada("\n  > Usuario (código): ", permitir_cursos=False)
                if not usuario:
                    print("  ! El usuario no puede estar vacío.")
            contrasena = pedir_contrasena("  > Contraseña (oculta): ")

        try:
            resp = sesion.post(
                url_login,
                data={"username": usuario, "password": contrasena, "logintoken": token_login},
                timeout=25,
                allow_redirects=True,
            )
        except Exception as e:
            print(f"  ✗ Error de conexión al iniciar sesión: {e}")
            continue

        resp_minusc = resp.text.lower()
        if "/login/" in resp.url or "loginerrors" in resp_minusc or "invalidlogin" in resp_minusc:
            print("  ✗ Inicio de sesión fallido. Verifica usuario y contraseña.")
            continue

        try:
            pagina_cursos = sesion.get(f"{URL_BASE}/my/courses.php", timeout=25, allow_redirects=True)
        except Exception as e:
            print(f"  ✗ Error al verificar la sesión: {e}")
            continue

        pc_minusc = pagina_cursos.text.lower()
        if "/login/" in pagina_cursos.url or "logout.php?sesskey=" not in pc_minusc or "notloggedin" in pc_minusc:
            print("  ✗ Inicio de sesión fallido. Verifica usuario y contraseña.")
            continue

        coincidencia = (
            re.search(r'"sesskey":"([^"]+)"', pagina_cursos.text)
            or re.search(r'M\.cfg\.sesskey\s*=\s*["\']([^"\']+)["\']', pagina_cursos.text)
            or re.search(r'name="sesskey"\s+value="([^"]+)"', pagina_cursos.text)
        )
        sesskey = coincidencia.group(1) if coincidencia else ""
        if not sesskey:
            print("  ✗ No se pudo verificar la clave de sesión de Moodle.")
            continue

        print("  ✓ Inicio de sesión exitoso.")
        return sesion, sesskey, pagina_cursos.text


def _extraer_enlaces_cursos(contenedor) -> list[dict]:
    vistos: set[int] = set()
    cursos: list[dict] = []
    for enlace in contenedor.select('a[href*="/course/view.php?id="]'):
        href = enlace.get("href", "")
        qs = parse_qs(urlparse(href).query)
        if "id" not in qs or not qs["id"][0].isdigit():
            continue
        id_curso = int(qs["id"][0])
        nombre = unicodedata.normalize("NFC", enlace.get_text(" ", strip=True))
        if id_curso in vistos or not nombre:
            continue
        vistos.add(id_curso)
        cursos.append({"id": id_curso, "nombre": nombre, "url": urljoin(URL_BASE or "", href)})
    return cursos


def obtener_todos_los_cursos(
    sesion: requests.Session, sesskey: str, html_precargado: str | None = None
) -> list[dict]:
    if sesskey:
        url_ajax = f"{URL_BASE}/lib/ajax/service.php?sesskey={sesskey}"
        carga = [{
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
            datos = sesion.post(url_ajax, json=carga, timeout=25).json()
            if isinstance(datos, list) and datos and not datos[0].get("error"):
                todos = datos[0].get("data", {}).get("courses", [])
                if todos:
                    return [
                        {
                            "id": c["id"],
                            "nombre": unicodedata.normalize("NFC", c.get("fullname") or c.get("shortname") or "Sin nombre"),
                            "url": c.get("viewurl") or f"{URL_BASE}/course/view.php?id={c['id']}",
                        }
                        for c in todos
                        if "id" in c
                    ]
        except Exception:
            pass

    texto_html = html_precargado if html_precargado is not None else sesion.get(f"{URL_BASE}/my/courses.php", timeout=25).text
    return _extraer_enlaces_cursos(BeautifulSoup(texto_html, "html.parser"))


def obtener_cursos_actuales(
    sesion: requests.Session, sesskey: str, html_precargado: str | None = None
) -> list[dict]:
    # Si existe la pestaña 'Semestre actual' (ej. Univalle), muestra esos cursos; si no, carga todos
    texto_html = html_precargado if html_precargado is not None else sesion.get(f"{URL_BASE}/my/courses.php", timeout=25).text
    sopa = BeautifulSoup(texto_html, "html.parser")

    for boton_tab in sopa.select('a[role="tab"], button[role="tab"], .nav-link'):
        if "semestre actual" in boton_tab.get_text(" ", strip=True).lower():
            id_destino = (
                boton_tab.get("href", "").lstrip("#")
                or boton_tab.get("data-bs-target", "").lstrip("#")
                or boton_tab.get("data-target", "").lstrip("#")
                or boton_tab.get("aria-controls", "")
            )
            if id_destino:
                contenedor = sopa.find(id=id_destino)
                if contenedor:
                    encontrados = _extraer_enlaces_cursos(contenedor)
                    if encontrados:
                        return encontrados
                break

    return obtener_todos_los_cursos(sesion, sesskey, html_precargado=texto_html)


def cargar_cursos_extra(
    cursos: list[dict],
    sesion: requests.Session,
    sesskey: str,
    html_cursos: str | None,
) -> list[dict]:
    print("\n  ↻ Cargando el resto de los cursos...")
    ids_actuales = {c["id"] for c in cursos}
    todos = obtener_todos_los_cursos(sesion, sesskey, html_precargado=html_cursos)
    resto = [c for c in todos if c["id"] not in ids_actuales]
    return resto if resto else todos


# ── Detección y descarga de recursos ──────────────────────────────────────────

def agregar_parametro_url(url: str, clave: str, valor: str) -> str:
    analizada = urlparse(url)
    qs = parse_qs(analizada.query, keep_blank_values=True)
    qs[clave] = [valor]
    return urlunparse(analizada._replace(query=urlencode(qs, doseq=True)))


def extraer_url_pluginfile_incrustada(texto_html: str, url_base: str) -> str | None:
    # Moodle suele envolver PDFs y documentos dentro de una página HTML con <object> o <iframe>
    sopa = BeautifulSoup(texto_html, "html.parser")
    for css, attr in (
        ('object[data*="/pluginfile.php/"]', "data"),
        ('iframe[src*="/pluginfile.php/"]', "src"),
        ('embed[src*="/pluginfile.php/"]', "src"),
        ('source[src*="/pluginfile.php/"]', "src"),
        ('a[href*="/pluginfile.php/"]', "href"),
    ):
        el = sopa.select_one(css)
        if el and el.get(attr):
            return urljoin(url_base, el.get(attr))

    m = re.search(r'(https?://[^"\'<>\s\\]+/pluginfile\.php/[^"\'<>\s\\]+)', texto_html)
    if m:
        return m.group(1)
    m_rel = re.search(r'((?:/[^"\'<>\s\\]*)?/pluginfile\.php/[^"\'<>\s\\]+)', texto_html)
    return urljoin(url_base, m_rel.group(1)) if m_rel else None


def resolver_nombre_desde_respuesta(resp: requests.Response, nombre_respaldo: str) -> str:
    respaldo = limpiar_nombre(corregir_codificacion(nombre_respaldo), 120)
    nombre_archivo = None

    cd = resp.headers.get("Content-Disposition", "")
    m_utf = re.search(r"filename\*\s*=\s*UTF-8''([^;]+)", cd, re.I)
    m_std = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m_utf:
        crudo_utf = unquote(m_utf.group(1), encoding="utf-8", errors="replace").strip(" .")
        if crudo_utf:
            nombre_archivo = limpiar_nombre(crudo_utf, 120)
    elif m_std:
        crudo_std = corregir_codificacion(unquote(m_std.group(1).strip(), encoding="utf-8", errors="replace")).strip(" .")
        if crudo_std:
            nombre_archivo = limpiar_nombre(crudo_std, 120)

    if not nombre_archivo or not Path(nombre_archivo).suffix:
        nombre_ruta = unquote(Path(urlparse(resp.url).path).name, encoding="utf-8", errors="replace")
        es_pluginfile = "/pluginfile.php/" in resp.url and nombre_ruta.lower() != "pluginfile.php"
        if nombre_ruta and "." in nombre_ruta and (es_pluginfile or not nombre_ruta.lower().endswith(".php")):
            nombre_archivo = limpiar_nombre(corregir_codificacion(nombre_ruta), 120)

    if not nombre_archivo:
        nombre_archivo = respaldo

    if not Path(nombre_archivo).suffix:
        tipo = resp.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
        ext = MIME_A_EXTENSION.get(tipo, "")
        if ext:
            nombre_archivo = limpiar_nombre(f"{nombre_archivo}{ext}", 120)

    return nombre_archivo


def resolver_metadatos_recurso(
    sesion: requests.Session, url: str, nombre_respaldo: str
) -> tuple[str, datetime | None, str, bool]:
    """Consulta una actividad de Moodle para obtener su nombre real, fecha y URL directa."""
    if "/mod/page/view.php" in url:
        nombre = limpiar_nombre(nombre_respaldo, 115)
        if not nombre.lower().endswith(".html"):
            nombre += ".html"
        return nombre, None, url, True
    if "/mod/forum/view.php" in url:
        nombre = limpiar_nombre(re.sub(r"^\[FORO\]\s*", "", nombre_respaldo, flags=re.I).strip() or "foro", 115)
        if not nombre.lower().endswith(".md"):
            nombre += ".md"
        return nombre, None, url, True
    if any(m in url for m in ("/mod/url/view.php", "/mod/assign/view.php", "/mod/workshop/view.php", "/mod/workshop/submission.php")):
        return nombre_respaldo, None, url, True

    url_candidata = agregar_parametro_url(url, "redirect", "1") if "/mod/resource/view.php" in url else url

    for _ in range(2):
        try:
            with sesion.get(url_candidata, stream=True, allow_redirects=True, timeout=20) as r:
                if getattr(r, "status_code", 200) >= 400 or "/login/" in r.url:
                    return limpiar_nombre(nombre_respaldo, 120), None, r.url, False

                tipo = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
                if tipo == "text/html" and "/pluginfile.php/" not in r.url:
                    incrustada = extraer_url_pluginfile_incrustada(r.text, r.url)
                    if incrustada and incrustada != url_candidata:
                        url_candidata = incrustada
                        continue
                    return limpiar_nombre(nombre_respaldo, 120), None, r.url, False

                nombre = resolver_nombre_desde_respuesta(r, nombre_respaldo)
                fecha = interpretar_fecha_http(r.headers.get("Last-Modified"))
                return nombre, fecha, r.url, True
        except Exception:
            break

    return limpiar_nombre(nombre_respaldo, 120), None, url_candidata, False


def extraer_fecha_seccion(el_seccion, nombre_seccion: str) -> datetime | None:
    el_tiempo = el_seccion.select_one("time[datetime]")
    if el_tiempo and el_tiempo.get("datetime"):
        try:
            return datetime.fromisoformat(el_tiempo["datetime"].replace("Z", "+00:00")).replace(tzinfo=None)
        except Exception:
            pass

    el_resumen = el_seccion.select_one(".summary, .section-summary-text")
    texto = f"{nombre_seccion} {el_resumen.get_text(' ', strip=True) if el_resumen else ''}"

    m_iso = re.search(r"\b(20\d{2})[-/](\d{1,2})[-/](\d{1,2})\b", texto)
    if m_iso:
        try:
            return datetime(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))
        except ValueError:
            pass

    m_dma = re.search(r"\b(\d{1,2})[/-](\d{1,2})[/-](20\d{2})\b", texto)
    if m_dma:
        try:
            return datetime(int(m_dma.group(3)), int(m_dma.group(2)), int(m_dma.group(1)))
        except ValueError:
            pass

    patron_mes = "|".join(MESES.keys())
    m_txt = re.search(
        rf"\b(\d{{1,2}})\s+(?:de\s+)?({patron_mes})(?:\s+(?:de\s+)?(20\d{{2}}))?\b",
        texto.lower(),
    )
    if m_txt:
        dia = int(m_txt.group(1))
        mes = MESES[m_txt.group(2)]
        anio = int(m_txt.group(3)) if m_txt.group(3) else datetime.now().year
        try:
            return datetime(anio, mes, dia)
        except ValueError:
            pass

    return None


def extraer_titulo_seccion_limpio(sec) -> str:
    # Limpia textos auxiliares de Moodle ("Seleccionar sección ... Colapsar Expandir ...")
    el_titulo = sec.select_one(
        ".sectionname a, .sectionname, h3.sectionname, [data-for='section_title'] a, "
        "[data-for='section_title'], h2, h3"
    )
    if not el_titulo:
        return "General"

    crudo = el_titulo.get_text(" ", strip=True)
    crudo = re.sub(r"^\s*(Seleccionar sección|Select section)\s+", "", crudo, flags=re.I)
    crudo = re.split(r"\s+(?:Colapsar|Expandir|Collapse|Expand)\b", crudo, maxsplit=1, flags=re.I)[0]
    return re.sub(r"\s+", " ", crudo).strip() or "General"


def obtener_archivos_curso(
    sesion: requests.Session,
    url_curso: str,
    *_sin_uso,
    html_precargado: str | None = None,
) -> list[dict]:
    """Escanea la página del curso en modo rápido sin descargar las extensiones de todo por adelantado."""
    if html_precargado is None:
        resp = sesion.get(url_curso, timeout=25)
        if "/login/" in resp.url:
            raise SystemExit("  ✗ La sesión expiró. Vuelve a ejecutar el programa.")
        html_curso = resp.text
    else:
        html_curso = html_precargado

    sopa = BeautifulSoup(html_curso, "html.parser")
    secciones = sopa.select("li.section, div.course-section, [data-for='section']") or [sopa]

    por_seccion: list[tuple[datetime | None, list[dict]]] = []
    urls_vistas: set[str] = set()

    for idx_sec, sec in enumerate(secciones):
        nombre_sec = extraer_titulo_seccion_limpio(sec)
        fecha_sec = extraer_fecha_seccion(sec, nombre_sec)
        elementos: list[dict] = []

        # Un solo recorrido conserva el orden exacto de arriba hacia abajo tal como aparece en Moodle
        for enlace in sec.find_all("a", href=True):
            href_crudo = enlace["href"]
            href = urljoin(url_curso, href_crudo)
            href_limpio = urlunparse(urlparse(href)._replace(fragment=""))

            if "/mod/folder/view.php" in href_limpio:
                if href_limpio in urls_vistas:
                    continue
                urls_vistas.add(href_limpio)
                try:
                    rc = sesion.get(href_limpio, timeout=20)
                    if "/login/" in rc.url:
                        continue
                    sopa_carpeta = BeautifulSoup(rc.text, "html.parser")
                    for fa in sopa_carpeta.select('a[href*="/pluginfile.php/"]'):
                        furl = urljoin(href_limpio, fa.get("href", ""))
                        if furl in urls_vistas:
                            continue
                        urls_vistas.add(furl)
                        elementos.append({
                            "url": furl,
                            "etiqueta": fa.get_text(" ", strip=True) or "archivo",
                            "seccion": nombre_sec,
                            "orden_seccion": idx_sec,
                            "fecha_sec": fecha_sec,
                            "tipo": "archivo",
                        })
                except Exception:
                    pass
                continue

            for marcador, patron_ruido, prefijo, respaldo, tipo in _TIPOS_ACTIVIDAD:
                if marcador in href_limpio:
                    if href_limpio not in urls_vistas:
                        urls_vistas.add(href_limpio)
                        etiqueta_cruda = re.sub(
                            rf"\s+({patron_ruido})$", "", enlace.get_text(" ", strip=True), flags=re.I
                        ).strip()
                        elementos.append({
                            "url": href_limpio,
                            "etiqueta": f"{prefijo}{etiqueta_cruda or respaldo}",
                            "seccion": nombre_sec,
                            "orden_seccion": idx_sec,
                            "fecha_sec": fecha_sec,
                            "tipo": tipo,
                        })
                    break

        if elementos:
            por_seccion.append((fecha_sec, elementos))

    # Si una sección no muestra fecha en el HTML, sondea 1-2 elementos en paralelo para tomar Last-Modified
    sin_fecha = [elems for fecha_sec, elems in por_seccion if fecha_sec is None]
    if sin_fecha:
        def _sondear_fecha(elems: list[dict]) -> datetime:
            for muestra in elems[:2]:
                _, fp, _, _ = resolver_metadatos_recurso(sesion, muestra["url"], muestra["etiqueta"])
                if fp:
                    return fp
            return datetime.now()

        for elems, fecha_sondeo in zip(sin_fecha, ejecutar_en_paralelo(_sondear_fecha, sin_fecha)):
            for el in elems:
                el["fecha_sec"] = fecha_sondeo

    crudos = [el for _, elems in por_seccion for el in elems]
    print(f"  ✓ Cargados {len(crudos)} recurso(s) (modo rápido).")
    return [
        {
            "nombre": limpiar_nombre(el["etiqueta"], 120),
            "url": el["url"],
            "seccion": el["seccion"],
            "orden_seccion": el["orden_seccion"],
            "orden_item": idx,
            "fecha": el["fecha_sec"],
            "tipo": el["tipo"],
            "resuelto": el["tipo"] in ("enlace", "tarea", "foro", "taller", "entrega"),
        }
        for idx, el in enumerate(crudos)
    ]


def resolver_enlace_externo(sesion: requests.Session, url_mod: str) -> str:
    r = sesion.get(agregar_parametro_url(url_mod, "redirect", "1"), allow_redirects=True, timeout=20)
    if "/mod/url/view.php" not in r.url and "/login/" not in r.url:
        return r.url
    sopa = BeautifulSoup(r.text, "html.parser")
    a = sopa.select_one(".urlworkaround a[href]") or sopa.select_one("#region-main a[href^='http']")
    return a["href"] if a and a.get("href") else url_mod


def guardar_enlace_en_md(dir_destino: Path, nombre: str, enlace: str) -> Path:
    etiqueta = re.sub(r"^\[ENLACE\]\s*", "", str(nombre or ""), flags=re.I).strip() or "enlace"
    entrada = f"{etiqueta}:{enlace}"
    with _CANDADO_DISCO:
        dir_destino.mkdir(parents=True, exist_ok=True)
        ruta_md = dir_destino / "links.md"
        existentes = ruta_md.read_text(encoding="utf-8").splitlines() if ruta_md.exists() else []
        if entrada not in existentes:
            with open(ruta_md, "a", encoding="utf-8") as f:
                f.write(entrada + "\n")
    return ruta_md


def _html_a_markdown(el) -> str:
    if el is None:
        return ""
    texto = str(el)
    texto = re.sub(r"<br\s*/?>", "\n", texto, flags=re.I)
    texto = re.sub(r"</p>|</div>|</li>|</tr>", "\n", texto, flags=re.I)
    texto = re.sub(r"<li[^>]*>", "- ", texto, flags=re.I)
    texto = re.sub(
        r"<h[1-6][^>]*>(.*?)</h[1-6]>",
        lambda m: f"\n## {re.sub(r'<[^>]+>', '', m.group(1)).strip()}\n",
        texto,
        flags=re.I | re.S,
    )
    texto = re.sub(
        r"<a[^>]*href=[\"']([^\"']+)[\"'][^>]*>(.*?)</a>",
        lambda m: f"[{re.sub(r'<[^>]+>', '', m.group(2)).strip() or m.group(1)}]({m.group(1)})",
        texto,
        flags=re.I | re.S,
    )
    texto = re.sub(r"<[^>]+>", "", texto)
    lineas = [ln.strip() for ln in html_lib.unescape(texto).splitlines()]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lineas)).strip()


def guardar_tarea(sesion: requests.Session, url_tarea: str, etiqueta: str, dir_destino: Path) -> Path:
    """Guarda una tarea en su propia subcarpeta con instrucciones.md, links.md, adjuntos e imágenes."""
    r = sesion.get(url_tarea, allow_redirects=True, timeout=25)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("La sesión expiró al leer la tarea.")

    sopa = BeautifulSoup(r.text, "html.parser")
    titulo_crudo = re.sub(r"^\[TAREA\]\s*", "", etiqueta, flags=re.I).strip() or "Tarea"
    h1 = sopa.select_one("#region-main h1, #region-main h2")
    titulo = titulo_crudo or (h1.get_text(" ", strip=True) if h1 else "Tarea")
    carpeta = dir_destino / limpiar_nombre(titulo, 90)
    carpeta.mkdir(parents=True, exist_ok=True)

    el_fechas = sopa.select_one('[data-region="activity-dates"], .activity-dates')
    el_intro = (
        sopa.select_one("#intro")
        or sopa.select_one(".activity-description")
        or sopa.select_one("#region-main .generalbox")
    )
    partes = [f"# {titulo}\n"]
    if el_fechas:
        partes.append("\n**Fechas:**\n" + el_fechas.get_text("\n", strip=True) + "\n")
    partes.append(f"\n**Origen:** {url_tarea}\n")
    if el_intro:
        partes.append("\n## Instrucciones\n\n" + _html_a_markdown(el_intro) + "\n")
    (carpeta / "instrucciones.md").write_text("\n".join(partes), encoding="utf-8")

    if el_intro:
        for a in el_intro.select("a[href]"):
            href_crudo = a["href"].strip()
            if not href_crudo or href_crudo.startswith("#") or href_crudo.lower().startswith(("mailto:", "javascript:", "tel:")):
                continue
            href = urljoin(url_tarea, href_crudo)
            if "/pluginfile.php/" in href:
                continue
            guardar_enlace_en_md(carpeta, a.get_text(" ", strip=True) or href, href)

    urls_archivos: list[tuple[str, str]] = []
    vistas: set[str] = set()
    alcance = sopa.select_one("#region-main") or sopa
    for a in alcance.select('a[href*="/pluginfile.php/"]'):
        furl = urljoin(url_tarea, a["href"])
        if furl not in vistas:
            vistas.add(furl)
            urls_archivos.append((furl, a.get_text(" ", strip=True) or "adjunto"))
    if el_intro:
        for idx_img, img in enumerate(el_intro.select('img[src*="/pluginfile.php/"]'), start=1):
            iurl = urljoin(url_tarea, img["src"])
            if iurl not in vistas:
                vistas.add(iurl)
                urls_archivos.append((iurl, img.get("alt") or f"imagen_{idx_img}"))

    for furl, flabel in urls_archivos:
        try:
            descargar_archivo(sesion, furl, carpeta / limpiar_nombre(flabel, 100))
        except Exception:
            pass

    return carpeta


def _guardar_carpeta_actividad(
    sesion: requests.Session,
    url_pagina: str,
    titulo_respaldo: str,
    dir_destino: Path,
    nombre_md: str,
    encabezado_seccion: str,
) -> tuple[Path, BeautifulSoup]:
    """Auxiliar compartido para guardar un taller o entrega como carpeta con Markdown, enlaces y archivos."""
    r = sesion.get(url_pagina, allow_redirects=True, timeout=25)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("La sesión expiró al leer la actividad.")

    sopa = BeautifulSoup(r.text, "html.parser")
    # Usa siempre el nombre de la opción elegida (en talleres Moodle el primer h2 suele ser 'Cerrado')
    h1 = sopa.select_one("#region-main h1, #region-main h2")
    titulo = titulo_respaldo.strip() or (h1.get_text(" ", strip=True) if h1 else "Actividad")
    carpeta = dir_destino / limpiar_nombre(titulo, 90)
    carpeta.mkdir(parents=True, exist_ok=True)

    el_fechas = sopa.select_one('[data-region="activity-dates"], .activity-dates')
    el_intro = (
        sopa.select_one("#intro")
        or sopa.select_one(".activity-description")
        or sopa.select_one(".submission-full .content")
        or sopa.select_one("#region-main .generalbox")
    )
    partes = [f"# {titulo}\n"]
    if el_fechas:
        partes.append("\n**Fechas:**\n" + el_fechas.get_text("\n", strip=True) + "\n")
    partes.append(f"\n**Origen:** {url_pagina}\n")
    if el_intro:
        partes.append(f"\n## {encabezado_seccion}\n\n" + _html_a_markdown(el_intro) + "\n")
    (carpeta / nombre_md).write_text("\n".join(partes), encoding="utf-8")

    if el_intro:
        for a in el_intro.select("a[href]"):
            href_crudo = a["href"].strip()
            if not href_crudo or href_crudo.startswith("#") or href_crudo.lower().startswith(("mailto:", "javascript:", "tel:")):
                continue
            href = urljoin(url_pagina, href_crudo)
            if "/pluginfile.php/" in href:
                continue
            guardar_enlace_en_md(carpeta, a.get_text(" ", strip=True) or href, href)

    urls_archivos: list[tuple[str, str]] = []
    vistas: set[str] = set()
    alcance = sopa.select_one("#region-main") or sopa
    for a in alcance.select('a[href*="/pluginfile.php/"]'):
        furl = urljoin(url_pagina, a["href"])
        if furl not in vistas:
            vistas.add(furl)
            urls_archivos.append((furl, a.get_text(" ", strip=True) or "adjunto"))
    if el_intro:
        for idx_img, img in enumerate(el_intro.select('img[src*="/pluginfile.php/"]'), start=1):
            iurl = urljoin(url_pagina, img["src"])
            if iurl not in vistas:
                vistas.add(iurl)
                urls_archivos.append((iurl, img.get("alt") or f"imagen_{idx_img}"))

    for furl, flabel in urls_archivos:
        try:
            descargar_archivo(sesion, furl, carpeta / limpiar_nombre(flabel, 100))
        except Exception:
            pass

    return carpeta, sopa


def guardar_entrega(sesion: requests.Session, url_entrega: str, etiqueta: str, dir_destino: Path) -> Path:
    """Guarda una entrega en su propia carpeta con entrega.md, links.md y archivos adjuntos."""
    titulo_crudo = re.sub(r"^\[ENTREGA\]\s*", "", etiqueta, flags=re.I).strip() or "Entrega"
    carpeta, _ = _guardar_carpeta_actividad(sesion, url_entrega, titulo_crudo, dir_destino, "entrega.md", "Contenido")
    return carpeta


def guardar_taller(sesion: requests.Session, url_taller: str, etiqueta: str, dir_destino: Path) -> Path:
    """Guarda un taller en una carpeta con instrucciones.md, adjuntos y sus entregas enlazadas."""
    titulo_crudo = re.sub(r"^\[TALLER\]\s*", "", etiqueta, flags=re.I).strip() or "Taller"
    carpeta, sopa = _guardar_carpeta_actividad(sesion, url_taller, titulo_crudo, dir_destino, "instrucciones.md", "Instrucciones")

    alcance = sopa.select_one("#region-main") or sopa
    entregas_vistas: set[str] = set()
    enlaces_entregas: list[tuple[str, str]] = []
    for a in alcance.select('a[href*="/mod/workshop/submission.php"]'):
        surl = urlunparse(urlparse(urljoin(url_taller, a["href"]))._replace(fragment=""))
        if surl not in entregas_vistas:
            entregas_vistas.add(surl)
            enlaces_entregas.append((surl, a.get_text(" ", strip=True) or f"Entrega_{len(entregas_vistas)}"))

    if enlaces_entregas:
        dir_entregas = carpeta / "entregas"
        for surl, slabel in enlaces_entregas:
            try:
                guardar_entrega(sesion, surl, slabel, dir_entregas)
            except Exception:
                pass
    return carpeta


def guardar_foro_md(sesion: requests.Session, url_foro: str, etiqueta: str, dir_destino: Path) -> Path:
    """Guarda un foro de Moodle y sus hilos de discusión en un único archivo Markdown (.md)."""
    r = sesion.get(url_foro, allow_redirects=True, timeout=25)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("La sesión expiró al leer el foro.")

    sopa = BeautifulSoup(r.text, "html.parser")
    titulo_crudo = re.sub(r"^\[FORO\]\s*", "", etiqueta, flags=re.I).strip() or "Foro"
    h1 = sopa.select_one("#region-main h1, #region-main h2")
    titulo = titulo_crudo or (h1.get_text(" ", strip=True) if h1 else "Foro")

    lineas_md = [f"# {titulo}", "", f"**Origen:** {url_foro}", ""]
    el_intro = sopa.select_one("#intro, .activity-description")
    if el_intro:
        intro_md = _html_a_markdown(el_intro)
        if intro_md:
            lineas_md.extend(["## Descripción", "", intro_md, ""])

    alcance = sopa.select_one("#region-main") or sopa
    disc_vistas: set[str] = set()
    discusiones: list[tuple[str, str]] = []
    for a in alcance.select('a[href*="/mod/forum/discuss.php"]'):
        durl = urlunparse(urlparse(urljoin(url_foro, a["href"]))._replace(fragment=""))
        qs = parse_qs(urlparse(durl).query)
        id_disc = qs.get("d", [""])[0]
        if not id_disc or "parent" in qs or id_disc in disc_vistas:
            continue
        dtitulo = a.get_text(" ", strip=True)
        if not dtitulo:
            continue
        disc_vistas.add(id_disc)
        discusiones.append((durl, dtitulo))

    if discusiones:
        nombre_carpeta_adj = f"{limpiar_nombre(titulo, 85)}_adjuntos"
        dir_adj = dir_destino / nombre_carpeta_adj
        adj_descargados: dict[str, str] = {}

        def _descargar_adjunto_foro(furl: str, etiqueta_respaldo: str) -> str:
            with _CANDADO_DISCO:
                if furl in adj_descargados:
                    return adj_descargados[furl]
            try:
                guardado = descargar_archivo(sesion, furl, dir_adj / limpiar_nombre(etiqueta_respaldo, 100))
                enlace_rel = f"{quote(nombre_carpeta_adj)}/{quote(guardado.name)}"
                with _CANDADO_DISCO:
                    adj_descargados[furl] = enlace_rel
                return enlace_rel
            except Exception:
                return furl

        def _leer_discusion(par: tuple[str, str]) -> list[str]:
            durl, dtitulo = par
            salida = [f"## {dtitulo}", "", f"**Hilo:** {durl}", ""]
            try:
                dr = sesion.get(durl, allow_redirects=True, timeout=25)
                if dr.status_code >= 400 or "/login/" in dr.url:
                    return salida
                dsopa = BeautifulSoup(dr.text, "html.parser")
                # Moodle 4 anida div.forumpost dentro de article.forum-post-container; tomamos solo una capa
                mensajes = (
                    dsopa.select("article.forum-post-container")
                    or dsopa.select("div.forumpost")
                    or [dsopa.select_one("#region-main") or dsopa]
                )
                claves_vistas: set[str] = set()
                for msg in mensajes:
                    id_msg = msg.get("data-post-id") or msg.get("id") or ""
                    if id_msg and id_msg in claves_vistas:
                        continue
                    el_asunto = msg.select_one(".subject, h3.h6, [data-region-content='forum-post-core-subject']")
                    el_autor = msg.select_one(".author a, .author, [data-region='header'] address a")
                    el_fecha = msg.select_one("time[datetime], time")
                    el_cuerpo = msg.select_one(".post-content-container, .posting, .content .fullpost")
                    if not id_msg:
                        firma = (
                            f"{el_asunto.get_text(' ', strip=True) if el_asunto else ''}|"
                            f"{el_fecha.get_text(' ', strip=True) if el_fecha else ''}|"
                            f"{el_cuerpo.get_text(' ', strip=True)[:80] if el_cuerpo else ''}"
                        )
                        if firma in claves_vistas:
                            continue
                        claves_vistas.add(firma)
                    else:
                        claves_vistas.add(id_msg)
                    if el_asunto and el_asunto.get_text(strip=True):
                        salida.append(f"### {el_asunto.get_text(' ', strip=True)}")
                    meta = []
                    if el_autor and el_autor.get_text(strip=True):
                        meta.append(el_autor.get_text(" ", strip=True))
                    if el_fecha and el_fecha.get_text(strip=True):
                        meta.append(el_fecha.get_text(" ", strip=True))
                    if meta:
                        salida.append(f"*{' — '.join(meta)}*\n")
                    entradas_adj: list[tuple[str, str, str, str]] = []
                    adj_vistos_msg: set[str] = set()
                    for fa in msg.select('a[href*="/pluginfile.php/"]'):
                        raw_href = fa["href"]
                        furl = urljoin(durl, raw_href)
                        if furl in adj_vistos_msg:
                            continue
                        adj_vistos_msg.add(furl)
                        ftxt = fa.get_text(" ", strip=True) or "adjunto"
                        local_o_remoto = _descargar_adjunto_foro(furl, ftxt)
                        entradas_adj.append((raw_href, furl, ftxt, local_o_remoto))
                    if el_cuerpo:
                        cuerpo_md = _html_a_markdown(el_cuerpo)
                        for raw_h, full_h, _, local_h in entradas_adj:
                            if full_h != local_h and raw_h != full_h:
                                cuerpo_md = cuerpo_md.replace(raw_h, local_h)
                            if full_h != local_h:
                                cuerpo_md = cuerpo_md.replace(full_h, local_h)
                        salida.append(cuerpo_md + "\n")
                    for _, _, ftxt, local_o_remoto in entradas_adj:
                        salida.append(f"- Adjunto: [{ftxt}]({local_o_remoto})")
                    salida.append("")
            except Exception as e:
                salida.append(f"> No se pudo leer el hilo: {e}\n")
            return salida

        for bloque in ejecutar_en_paralelo(_leer_discusion, discusiones):
            lineas_md.extend(bloque)
    else:
        lineas_md.append("*No se encontraron discusiones en este foro.*")

    dir_destino.mkdir(parents=True, exist_ok=True)
    ruta_md = dir_destino / f"{limpiar_nombre(titulo, 100)}.md"
    ruta_md.write_text("\n".join(lineas_md).rstrip() + "\n", encoding="utf-8")
    return ruta_md


def guardar_pagina_moodle_html(sesion: requests.Session, url_pagina: str, destino: Path) -> Path:
    r = sesion.get(url_pagina, allow_redirects=True, timeout=30)
    r.raise_for_status()
    if "/login/" in r.url:
        raise RuntimeError("La sesión expiró al descargar la página.")
    sopa = BeautifulSoup(r.text, "html.parser")
    contenido = (
        sopa.select_one("#region-main .generalbox.centerclearfix")
        or sopa.select_one("#region-main .generalbox")
        or sopa.select_one("#region-main .no-overflow")
        or sopa.select_one("[role='main']")
        or sopa.body
    )
    if destino.suffix.lower() != ".html":
        destino = destino.with_suffix(".html")
    titulo = html_lib.escape(destino.stem)
    html_interno = str(contenido) if contenido else r.text
    doc = (
        "<!DOCTYPE html>\n"
        f'<html lang="es"><head><meta charset="utf-8"><title>{titulo}</title>'
        "<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:860px;"
        "margin:2rem auto;padding:0 1rem;line-height:1.6;color:#222}"
        "img{max-width:100%;height:auto}table{border-collapse:collapse;width:100%}"
        "td,th{border:1px solid #ddd;padding:6px 10px}</style></head><body>"
        f"<h1>{titulo}</h1>\n{html_interno}\n</body></html>\n"
    )
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(doc, encoding="utf-8")
    return destino


def descargar_archivo(sesion: requests.Session, url_archivo: str, destino: Path) -> Path:
    """
    Descarga un archivo por bloques y crea su carpeta padre únicamente tras confirmar contenido
    válido, evitando dejar carpetas vacías si ocurre un error o el usuario retrocede.
    """
    if "/mod/page/view.php" in url_archivo:
        return guardar_pagina_moodle_html(sesion, url_archivo, destino)

    url_objetivo = url_archivo
    for _ in range(2):
        with sesion.get(url_objetivo, stream=True, allow_redirects=True, timeout=60) as r:
            r.raise_for_status()
            if "/login/" in r.url:
                raise RuntimeError("La sesión expiró al descargar el archivo.")

            tipo = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
            if tipo == "text/html" and "/pluginfile.php/" not in r.url:
                incrustada = extraer_url_pluginfile_incrustada(r.text, r.url)
                if incrustada and incrustada != url_objetivo:
                    url_objetivo = incrustada
                    continue
                raise RuntimeError("La URL devolvió una página HTML en lugar de un archivo.")

            resuelto = resolver_nombre_desde_respuesta(r, destino.name)
            if Path(resuelto).suffix:
                destino = destino.with_name(resuelto)

            bloques = r.iter_content(chunk_size=8192)
            primer_bloque = next(bloques, b"")

            # Detección por firma binaria si ni las cabeceras ni la URL traían extensión
            if not destino.suffix and primer_bloque:
                for firma, ext in (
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
                    if primer_bloque.startswith(firma):
                        destino = destino.with_suffix(ext)
                        break

            destino.parent.mkdir(parents=True, exist_ok=True)
            with open(destino, "wb") as f:
                if primer_bloque:
                    f.write(primer_bloque)
                for bloque in bloques:
                    if bloque:
                        f.write(bloque)
            return destino

    raise RuntimeError("No se pudo resolver una URL descargable.")


