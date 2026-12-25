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


