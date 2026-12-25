#!/usr/bin/env python3
"""
moodle-pick — CLI interactiva para explorar cursos de Moodle y descargar
selectivamente archivos, enlaces, páginas, tareas, talleres, entregas y foros.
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

_SELECTOR_DESCARGABLES = ", ".join(
    f'a[href*="{marcador}"]'
    for marcador in (*(esp[0] for esp in _TIPOS_ACTIVIDAD), "/mod/folder/view.php")
)

ATRAS = object()
SUBIR_TAB = object()


class IrACursos(Exception):
    # Señal para saltar directamente a la lista de cursos desde cualquier submenú
    """Señal lanzada desde cualquier submenú para volver directamente a la lista de cursos."""
    pass


# ── Utilidades de interfaz en consola ─────────────────────────────────────────

def _habilitar_colores_ansi() -> bool:
    """Habilita colores ANSI en Windows, macOS y Linux (respeta NO_COLOR, terminales dumb y salidas redirigidas)."""
    if os.environ.get("NO_COLOR") or os.environ.get("TERM", "").lower() == "dumb" or not sys.stdout.isatty():
        return False
    if sys.platform.startswith("win"):
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.GetStdHandle(-11)  # STD_OUTPUT_HANDLE
            modo = ctypes.c_uint32()
            if kernel32.GetConsoleMode(handle, ctypes.byref(modo)):
                return bool(kernel32.SetConsoleMode(handle, modo.value | 0x0004))
        except Exception:
            return False
    return True



_USAR_COLORES = _habilitar_colores_ansi()
_ROJO = "\033[31m" if _USAR_COLORES else ""
_VERDE = "\033[32m" if _USAR_COLORES else ""
_BLANCO_NEGRITA = "\033[1;37m" if _USAR_COLORES else ""
_RESET = "\033[0m" if _USAR_COLORES else ""


def c_rojo(texto: str) -> str:
    """Colorea un mensaje de error o advertencia en rojo ANSI cuando la terminal lo soporta."""
    return f"{_ROJO}{texto}{_RESET}" if _ROJO else texto


def c_verde(texto: str) -> str:
    """Colorea un mensaje de éxito en verde ANSI cuando la terminal lo soporta."""
    return f"{_VERDE}{texto}{_RESET}" if _VERDE else texto


def c_opcion(texto: str) -> str:
    """Resalta la barra de comandos y opciones en blanco negrita cuando hay soporte ANSI."""
    return f"{_BLANCO_NEGRITA}{texto}{_RESET}" if _BLANCO_NEGRITA else texto


def imprimir_encabezado(titulo: str) -> None:
    """Imprime el borde superior y el título de un panel minimalista en consola."""
    print(f"\n┌─ {titulo}")
    print("│")


def imprimir_pie(*opciones: str) -> None:
    # Cierra la caja y muestra las opciones repetidas una sola vez en blanco negrita fuera de ella
    """Cierra el panel actual e imprime los comandos globales una sola vez fuera de la caja."""
    print("└─────────────────────────────────────────")
    barra = " | ".join(op for op in opciones if op)
    if barra:
        print(c_opcion(f"  {barra}"))


def pedir_entrada(
    mensaje: str, permitir_atras: bool = False, permitir_cursos: bool = True
) -> str | object:
    """Lee texto del usuario interpretando atajos globales como salir, atras y cursos."""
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
    """Lee una contraseña oculta en consola permitiendo aún escribir 'salir'."""
    valor = getpass.getpass(mensaje)
    if valor.strip().lower() == "salir":
        print("\n  ¡Hasta luego!")
        raise SystemExit(0)
    return valor


# ── Limpieza de nombres, rutas y fechas ───────────────────────────────────────

def limpiar_nombre(nombre: str | None, max_largo: int = 100) -> str:
    # Normaliza acentos descompuestos (NFD de macOS) a NFC para mantener consistencia en todo sistema
    """Limpia un nombre de archivo para que sea seguro en Windows, macOS y Linux."""
    crudo = unicodedata.normalize("NFC", str(nombre or ""))
    limpio = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", crudo).strip().rstrip(".")
    if not limpio or not limpio.strip(" ."):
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
    """Divide y limpia una ruta relativa ingresada por el usuario bloqueando saltos con '..'."""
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
    """Repara textos con doble codificación Latin-1/UTF-8 frecuentes en Moodle."""
    try:
        return texto.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return texto


def interpretar_fecha_http(cabecera: str | None) -> datetime | None:
    """Convierte una cabecera HTTP Last-Modified en un datetime local sin zona horaria."""
    if not cabecera:
        return None
    try:
        dt = parsedate_to_datetime(cabecera)
        return dt.astimezone().replace(tzinfo=None) if dt.tzinfo else dt
    except Exception:
        return None


def formatear_fecha(dt: datetime | None, con_hora: bool = False) -> str:
    """Formatea un datetime como AAAA-MM-DD, devolviendo 'Sin fecha' si falta."""
    if not dt:
        return "Sin fecha"
    return dt.strftime("%Y-%m-%d %H:%M" if con_hora else "%Y-%m-%d")


def letra_seccion(indice: int) -> str:
    # 0 -> 'a', 25 -> 'z', 26 -> 'aa', etc.
    """Convierte un índice de sección desde cero en letras tipo Excel (a..z, aa..)."""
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
    """Convierte el número de hilos configurado tratando valores inválidos o negativos como 0."""
    if isinstance(valor, bool) or valor is None:
        return 0
    if isinstance(valor, int):
        return valor if valor >= 0 else 0
    if isinstance(valor, str) and valor.strip().isdigit():
        return int(valor.strip())
    return 0


def ejecutar_en_paralelo(fn, items: list, hilos: int | None = None) -> list:
    """Aplica una función en paralelo cuando HILOS > 1 preservando el orden de entrada."""
    cantidad = HILOS if hilos is None else interpretar_hilos(hilos)
    if cantidad <= 0 or len(items) <= 1:
        return [fn(item) for item in items]
    with ThreadPoolExecutor(max_workers=cantidad) as grupo:
        return list(grupo.map(fn, items))


def config_por_defecto() -> dict:
    """Devuelve la estructura JSON inicial para credenciales, valores por defecto y cursos."""
    return {
        "credenciales": {"usuario": None, "contrasena": None},
        "por_defecto": {"url_base": None, "carpeta_raiz": None, "hilos": 6},
        "cursos": {},
    }


def guardar_configuracion(ruta: Path, config: dict) -> None:
    """Guarda la configuración JSON en disco con formato UTF-8 legible."""
    ruta.write_text(json.dumps(config, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _limpiar_cadena_opcional(val) -> str | None:
    """Normaliza un texto opcional de configuración convirtiendo cadenas vacías en None."""
    if val is None or isinstance(val, (bool, list, dict)):
        return None
    texto = unicodedata.normalize("NFC", str(val).strip())
    return texto or None


def cargar_configuracion(ruta: Path) -> dict:
    """Carga moodle_config_es.json (creándolo con valores por defecto si falta o está dañado)."""
    config = config_por_defecto()
    if not ruta.exists():
        guardar_configuracion(ruta, config)
        return config

    try:
        crudo = json.loads(ruta.read_text(encoding="utf-8"))
        if not isinstance(crudo, dict):
            return config
    except Exception:
        print(c_rojo(f"  ! No se pudo leer '{ruta.name}' — usando valores por defecto."))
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
    """Aplica el número de hilos y la carpeta raíz configurados a las variables globales."""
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
    """Verifica si el programa se inició con la bandera -config."""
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
    """Verifica la URL base de Moodle (probando /moodle automáticamente) y extrae el logintoken."""
    url_limpia = str(url or "").strip().rstrip("/")
    analizada = urlparse(url_limpia)
    if analizada.scheme not in ("http", "https") or not analizada.netloc:
        print(c_rojo("  ! La URL debe comenzar con http:// o https://"))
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

    print(c_rojo(f"  ! {ultimo_error or 'URL de Moodle no válida.'}"))
    return None, ""


def crear_sesion(config: dict) -> tuple[requests.Session, str, str]:
    """Crea una requests.Session autenticada usando la configuración guardada o pidiendo datos."""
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

    imprimir_encabezado("moodle-pick")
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
            print(c_verde(f"  ✓ Conectado a Moodle: {URL_BASE}"))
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
            contrasena = contrasena_cfg
            primer_intento = False
        else:
            _, token_login = validar_url_moodle(sesion, URL_BASE)
            usuario = ""
            contrasena = None

        while not usuario:
            usuario = pedir_entrada("\n  > Usuario (código): ", permitir_cursos=False)
            if not usuario:
                print(c_rojo("  ! El usuario no puede estar vacío."))
        if contrasena is None:
            contrasena = pedir_contrasena("  > Contraseña (oculta): ")

        try:
            resp = sesion.post(
                url_login,
                data={"username": usuario, "password": contrasena, "logintoken": token_login},
                timeout=25,
                allow_redirects=True,
            )
        except Exception as e:
            print(c_rojo(f"  ✗ Error de conexión al iniciar sesión: {e}"))
            continue

        resp_minusc = resp.text.lower()
        if "/login/" in resp.url or "loginerrors" in resp_minusc or "invalidlogin" in resp_minusc:
            print(c_rojo("  ✗ Inicio de sesión fallido. Verifica usuario y contraseña."))
            continue

        try:
            pagina_cursos = sesion.get(f"{URL_BASE}/my/courses.php", timeout=25, allow_redirects=True)
        except Exception as e:
            print(c_rojo(f"  ✗ Error al verificar la sesión: {e}"))
            continue

        pc_minusc = pagina_cursos.text.lower()
        if "/login/" in pagina_cursos.url or "logout.php?sesskey=" not in pc_minusc or "notloggedin" in pc_minusc:
            print(c_rojo("  ✗ Inicio de sesión fallido. Verifica usuario y contraseña."))
            continue

        coincidencia = (
            re.search(r'"sesskey":"([^"]+)"', pagina_cursos.text)
            or re.search(r'M\.cfg\.sesskey\s*=\s*["\']([^"\']+)["\']', pagina_cursos.text)
            or re.search(r'name="sesskey"\s+value="([^"]+)"', pagina_cursos.text)
        )
        sesskey = coincidencia.group(1) if coincidencia else ""
        if not sesskey:
            print(c_rojo("  ✗ No se pudo verificar la clave de sesión de Moodle."))
            continue

        print(c_verde("  ✓ Inicio de sesión exitoso."))
        return sesion, sesskey, pagina_cursos.text


def _extraer_enlaces_cursos(contenedor) -> list[dict]:
    """Extrae cursos únicos (id, nombre, url) a partir de un fragmento HTML."""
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
    """Obtiene todos los cursos matriculados mediante la API AJAX de Moodle o HTML de respaldo."""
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
    """Devuelve los cursos del semestre actual o todos los cursos si no existe ese bloque."""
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
    """Obtiene los cursos que no aparecen en la lista del semestre actual para la vista 'mas'."""
    print("\n  ↻ Cargando el resto de los cursos...")
    ids_actuales = {c["id"] for c in cursos}
    todos = obtener_todos_los_cursos(sesion, sesskey, html_precargado=html_cursos)
    resto = [c for c in todos if c["id"] not in ids_actuales]
    return resto if resto else todos


# ── Detección y descarga de recursos ──────────────────────────────────────────

def agregar_parametro_url(url: str, clave: str, valor: str) -> str:
    """Agrega o reemplaza un parámetro en la query de una URL sin dañar los demás."""
    analizada = urlparse(url)
    qs = parse_qs(analizada.query, keep_blank_values=True)
    qs[clave] = [valor]
    return urlunparse(analizada._replace(query=urlencode(qs, doseq=True)))


def extraer_url_pluginfile_incrustada(texto_html: str, url_base: str) -> str | None:
    # Moodle suele envolver PDFs y documentos dentro de una página HTML con <object> o <iframe>
    """Busca un enlace directo /pluginfile.php/ dentro de una página HTML envolvente."""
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


def _tiene_extension_real(nombre: str) -> bool:
    """Devuelve True solo si el nombre termina en una extensión real (p. ej. .pdf, .py) y no en un número como '1.2 Tema'."""
    return bool(re.search(r"\.[A-Za-z0-9]{1,10}$", nombre))


def resolver_nombre_desde_respuesta(resp: requests.Response, nombre_respaldo: str) -> str:
    """Determina el mejor nombre de archivo desde Content-Disposition, la URL final y el tipo MIME."""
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

    if not nombre_archivo or not _tiene_extension_real(nombre_archivo):
        nombre_ruta = unquote(Path(urlparse(resp.url).path).name, encoding="utf-8", errors="replace")
        es_pluginfile = "/pluginfile.php/" in resp.url and nombre_ruta.lower() != "pluginfile.php"
        if nombre_ruta and _tiene_extension_real(nombre_ruta) and (es_pluginfile or not nombre_ruta.lower().endswith(".php")):
            nombre_archivo = limpiar_nombre(corregir_codificacion(nombre_ruta), 120)

    if not nombre_archivo:
        nombre_archivo = respaldo

    if not _tiene_extension_real(nombre_archivo):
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
    """Deduce la fecha de una sección a partir de patrones en español o inglés en su título o HTML."""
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
    """Extrae el título limpio de una sección eliminando textos ocultos de accesibilidad."""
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
            raise SystemExit(c_rojo("  ✗ La sesión expiró. Vuelve a ejecutar el programa."))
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
    print(c_verde(f"  ✓ Cargados {len(crudos)} recurso(s) (modo rápido)."))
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
    """Sigue una actividad /mod/url/ de Moodle para descubrir la URL externa real."""
    r = sesion.get(agregar_parametro_url(url_mod, "redirect", "1"), allow_redirects=True, timeout=20)
    if "/mod/url/view.php" not in r.url and "/login/" not in r.url:
        return r.url
    sopa = BeautifulSoup(r.text, "html.parser")
    a = sopa.select_one(".urlworkaround a[href]") or sopa.select_one("#region-main a[href^='http']")
    return a["href"] if a and a.get("href") else url_mod


def guardar_enlace_en_md(dir_destino: Path, nombre: str, enlace: str) -> Path:
    """Agrega una entrada única 'nombre: url' en links.md de forma segura entre hilos."""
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
    """Convierte fragmentos HTML de Moodle (títulos, listas, enlaces, saltos) en Markdown limpio."""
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
    lineas = [ln.replace("\xa0", " ").strip() for ln in html_lib.unescape(texto).splitlines()]
    return re.sub(r"\n{3,}", "\n\n", "\n".join(lineas)).strip()


def guardar_tarea(sesion: requests.Session, url_tarea: str, etiqueta: str, dir_destino: Path) -> Path:
    """Guarda una tarea en su propia subcarpeta con instrucciones.md, links.md, adjuntos e imágenes."""
    titulo_crudo = re.sub(r"^\[TAREA\]\s*", "", etiqueta, flags=re.I).strip() or "Tarea"
    carpeta, _ = _guardar_carpeta_actividad(sesion, url_tarea, titulo_crudo, dir_destino, "instrucciones.md", "Instrucciones")
    return carpeta


def _guardar_carpeta_actividad(
    sesion: requests.Session,
    url_pagina: str,
    titulo_respaldo: str,
    dir_destino: Path,
    nombre_md: str,
    encabezado_seccion: str,
) -> tuple[Path, BeautifulSoup]:
    """Auxiliar compartido para guardar una tarea, taller o entrega como carpeta con Markdown, enlaces y archivos."""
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
            descargar_archivo(sesion, furl, carpeta / limpiar_nombre(flabel, 100), evitar_sobrescribir=True)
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
                guardado = descargar_archivo(
                    sesion,
                    furl,
                    dir_adj / limpiar_nombre(etiqueta_respaldo, 100),
                    evitar_sobrescribir=True,
                )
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
                    entradas_adj: list[tuple[str, str, str, str, bool]] = []
                    adj_vistos_msg: set[str] = set()
                    for fa in msg.select('a[href*="/pluginfile.php/"]'):
                        raw_href = fa["href"]
                        furl = urljoin(durl, raw_href)
                        if furl in adj_vistos_msg:
                            continue
                        adj_vistos_msg.add(furl)
                        ftxt = fa.get_text(" ", strip=True) or "adjunto"
                        local_o_remoto = _descargar_adjunto_foro(furl, ftxt)
                        entradas_adj.append((raw_href, furl, ftxt, local_o_remoto, False))
                    if el_cuerpo:
                        for idx_img, img in enumerate(el_cuerpo.select('img[src*="/pluginfile.php/"]'), start=1):
                            raw_src = img["src"]
                            iurl = urljoin(durl, raw_src)
                            if iurl in adj_vistos_msg:
                                continue
                            adj_vistos_msg.add(iurl)
                            alt_txt = (img.get("alt") or "").strip() or f"imagen_{idx_img}"
                            local_o_remoto = _descargar_adjunto_foro(iurl, alt_txt)
                            entradas_adj.append((raw_src, iurl, alt_txt, local_o_remoto, True))
                        cuerpo_md = _html_a_markdown(el_cuerpo)
                        for raw_h, full_h, _, local_h, _ in entradas_adj:
                            if full_h != local_h and raw_h != full_h:
                                cuerpo_md = cuerpo_md.replace(raw_h, local_h)
                            if full_h != local_h:
                                cuerpo_md = cuerpo_md.replace(full_h, local_h)
                        salida.append(cuerpo_md + "\n")
                    for _, _, ftxt, local_o_remoto, es_img in entradas_adj:
                        if es_img:
                            salida.append(f"![{ftxt}]({local_o_remoto})")
                        else:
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
    """Guarda una página de Moodle (/mod/page/) como un archivo HTML autónomo con estilos."""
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
    if not destino.name.lower().endswith(".html"):
        destino = destino.with_name(destino.name + ".html")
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


def _reservar_ruta_unica(destino: Path) -> Path:
    """Devuelve una ruta sin colisiones (p. ej. notas_2.pdf) cuando dos adjuntos distintos comparten nombre."""
    if not destino.exists():
        return destino
    base = destino.stem if _tiene_extension_real(destino.name) else destino.name
    sufijo = destino.suffix if _tiene_extension_real(destino.name) else ""
    contador = 2
    while True:
        candidato = destino.with_name(f"{base}_{contador}{sufijo}")
        if not candidato.exists():
            return candidato
        contador += 1


def descargar_archivo(
    sesion: requests.Session,
    url_archivo: str,
    destino: Path,
    evitar_sobrescribir: bool = False,
) -> Path:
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
            if _tiene_extension_real(resuelto):
                destino = destino.with_name(resuelto)

            bloques = r.iter_content(chunk_size=8192)
            primer_bloque = next(bloques, b"")

            # Detección por firma binaria si ni las cabeceras ni la URL traían extensión
            if not _tiene_extension_real(destino.name) and primer_bloque:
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
                        destino = destino.with_name(destino.name + ext)
                        break

            with _CANDADO_DISCO:
                destino.parent.mkdir(parents=True, exist_ok=True)
                if evitar_sobrescribir:
                    destino = _reservar_ruta_unica(destino)
                # Reserva el archivo bajo candado para que otros hilos no tomen el mismo nombre
                destino.open("wb").close()

            try:
                with open(destino, "wb") as f:
                    if primer_bloque:
                        f.write(primer_bloque)
                    for bloque in bloques:
                        if bloque:
                            f.write(bloque)
            except BaseException:
                destino.unlink(missing_ok=True)
                raise
            return destino

    raise RuntimeError("No se pudo resolver una URL descargable.")


# ── Navegación de cursos, pestañas, archivos y carpetas ───────────────────────

def seleccionar_curso(
    cursos: list[dict],
    mostrando_mas: bool = False,
    raices_guardadas: dict[str, str] | None = None,
    permitir_atras: bool = False,
    prefijo_titulo: str = "Cursos",
) -> dict | str | object:
    """Muestra la lista de cursos (semestre actual o 'mas') y devuelve la elección del usuario."""
    subtitulo = "Todos / Otros semestres" if mostrando_mas else "Semestre actual"
    imprimir_encabezado(f"{prefijo_titulo} — {subtitulo}")
    for i, c in enumerate(cursos, start=1):
        guardada = raices_guardadas.get(c["nombre"]) if raices_guardadas else None
        sufijo = f"  → {guardada}" if guardada else ""
        print(f"│  [{i}] {c['nombre']}{sufijo}")

    op_alternar = "cursos = semestre actual" if mostrando_mas else "mas = otros cursos"
    op_atras = "atras = menú" if permitir_atras else ""
    imprimir_pie(op_alternar, op_atras, "salir = terminar")

    while True:
        opcion = pedir_entrada(
            f"  > Curso (1-{len(cursos)}): ",
            permitir_atras=permitir_atras,
            permitir_cursos=False,
        )
        if permitir_atras and opcion is ATRAS:
            return ATRAS
        minusc = opcion.lower()
        if not mostrando_mas and minusc in ("mas", "más"):
            return "mas"
        if mostrando_mas and minusc == "cursos":
            return "cursos"
        if opcion.isdigit() and 1 <= int(opcion) <= len(cursos):
            return cursos[int(opcion) - 1]
        print(c_rojo(f"  ! Escribe un número entre 1 y {len(cursos)}."))


def mostrar_archivos_agrupados(archivos: list[dict]) -> tuple[list[dict], dict[str, list[int]]]:
    """Muestra los recursos ordenados de antiguo a reciente, agrupados por fecha y sección."""
    grupos: dict[str, list[dict]] = defaultdict(list)
    for a in archivos:
        grupos[formatear_fecha(a.get("fecha"), con_hora=False)].append(a)

    indexados: list[dict] = []
    mapa_secciones: dict[str, list[int]] = {}
    contador_sec = 0

    imprimir_encabezado("Archivos del curso (más antiguo → más reciente)")
    for fecha in sorted(grupos.keys()):
        print(f"│\n│  ▸ {fecha}")
        ultima_seccion: str | None = None
        clave_actual = "a"
        for a in sorted(
            grupos[fecha],
            key=lambda x: (x.get("orden_seccion", 0), x.get("orden_item", 0)),
        ):
            if a["seccion"] != ultima_seccion:
                clave_actual = letra_seccion(contador_sec)
                contador_sec += 1
                mapa_secciones[clave_actual] = []
                print(f"│    [{clave_actual}] {a['seccion']}")
                ultima_seccion = a["seccion"]
            indexados.append(a)
            mapa_secciones[clave_actual].append(len(indexados))
            print(f"│      {len(indexados):>2}. {a['nombre']}")
    return indexados, mapa_secciones


def interpretar_seleccion(
    texto: str, max_idx: int, mapa_secciones: dict[str, list[int]]
) -> tuple[list[int], list[str]]:
    """Interpreta números, rangos (1-3, 3..) y letras de sección (a, a-c, b..) en índices desde 1."""
    if max_idx <= 0:
        return [], ["no hay archivos disponibles"]

    elegidos: list[int] = []
    vistos: set[int] = set()
    errores: list[str] = []
    claves = list(mapa_secciones.keys())
    pos = {k: i for i, k in enumerate(claves)}

    def _agregar(n: int) -> None:
        if n not in vistos:
            elegidos.append(n)
            vistos.add(n)

    for parte in texto.strip().split():
        minusc = parte.lower()

        # Rango abierto hacia el final: '5..' o 'b..'
        if minusc.endswith("..") and len(minusc) > 2:
            token = minusc[:-2].strip()
            if token.isdigit():
                inicio = int(token)
                if 1 <= inicio <= max_idx:
                    for n in range(inicio, max_idx + 1):
                        _agregar(n)
                else:
                    errores.append(f"'{parte}' fuera de rango (1-{max_idx})")
            elif token in pos:
                for k in claves[pos[token] :]:
                    for n in mapa_secciones[k]:
                        _agregar(n)
            else:
                errores.append(f"'{parte}' rango abierto inválido")
            continue

        if minusc in mapa_secciones:
            for n in mapa_secciones[minusc]:
                _agregar(n)
            continue

        if "-" in parte:
            izq, der = [x.strip().lower() for x in parte.split("-", 1)]
            if izq.isdigit() and der.isdigit():
                inicio, fin = sorted((int(izq), int(der)))
                if inicio < 1 or fin > max_idx:
                    errores.append(f"'{parte}' fuera de rango (1-{max_idx})")
                else:
                    for n in range(inicio, fin + 1):
                        _agregar(n)
            elif izq.isalpha() and der.isalpha():
                if izq in pos and der in pos:
                    s_ini, s_fin = sorted((pos[izq], pos[der]))
                    for k in claves[s_ini : s_fin + 1]:
                        for n in mapa_secciones[k]:
                            _agregar(n)
                else:
                    rango = f"{claves[0]}-{claves[-1]}" if claves else "ninguno"
                    errores.append(f"'{parte}' fuera de rango ({rango})")
            else:
                errores.append(f"'{parte}' rango inválido")
            continue

        if parte.isdigit():
            n = int(parte)
            if 1 <= n <= max_idx:
                _agregar(n)
            else:
                errores.append(f"'{parte}' fuera de rango (1-{max_idx})")
        else:
            errores.append(f"'{parte}' no reconocido")

    return elegidos, errores


def pedir_seleccion_archivos(
    max_idx: int,
    mapa_secciones: dict[str, list[int]],
    en_vista_previa: bool = False,
    permitir_atras: bool = True,
    permitir_cd_up: bool = False,
) -> list[int] | tuple[str, list[int]] | object:
    """Pide al usuario elegir archivos, consultar extensiones (e -<sel>) o navegar hacia atrás/arriba."""
    op_ext = "" if en_vista_previa else "e -<sel> = extensiones"
    # Deja 'cd ..' para subir de pestaña y reserva 'atras' solo para salir de la vista de extensiones
    op_atras = "atras = todos" if (en_vista_previa and permitir_atras) else ""
    op_cd = "cd .. = pestaña padre" if (permitir_cd_up and not en_vista_previa) else ""
    imprimir_pie(
        "Enter = todo",
        "1 2, 1-3, 3.. = archivos",
        "a, a-c, b.. = secciones",
        op_ext,
    )
    barra_nav = " | ".join(x for x in (op_cd, op_atras, "cursos = cursos", "salir = terminar") if x)
    print(c_opcion(f"  {barra_nav}"))

    while True:
        crudo = pedir_entrada("  > Elegir: ", permitir_atras=(en_vista_previa and permitir_atras))
        if en_vista_previa and permitir_atras and crudo is ATRAS:
            return ATRAS
        if permitir_cd_up and not en_vista_previa and re.fullmatch(r"cd\s*\.\.[\\/]*", crudo.lower()):
            return SUBIR_TAB
        if crudo == "":
            return list(range(1, max_idx + 1))

        m_ext = re.match(r"^e\s+-(.*)$", crudo, flags=re.I)
        if m_ext:
            if en_vista_previa:
                print(c_rojo("  ! Las extensiones ya se muestran en esta vista."))
                continue
            expr = m_ext.group(1).strip()
            if not expr:
                print(c_rojo("  ! Indica elementos después de 'e -' (ej. e -1, e -1-3, e -a, e -3..)."))
                continue
            elegidos, errores = interpretar_seleccion(expr, max_idx, mapa_secciones)
            for err in errores:
                print(c_rojo(f"  ! Ignorado: {err}"))
            if elegidos:
                return ("ext", elegidos)
            print(c_rojo("  ! Ningún elemento válido tras 'e -'."))
            continue

        elegidos, errores = interpretar_seleccion(crudo, max_idx, mapa_secciones)
        for err in errores:
            print(c_rojo(f"  ! Ignorado: {err}"))
        if elegidos:
            return elegidos
        print(c_rojo("  ! Selección inválida."))


def seleccionar_carpeta_destino(
    dir_inicio: Path,
    titulo: str = "Carpeta de destino",
    etiqueta_enter: str = "Enter = guardar aquí",
    etiqueta_atras: str = "atras = archivos",
    permitir_cursos: bool = True,
    permitir_borrar: bool = False,
) -> Path | None | object:
    """Navegador de carpetas estilo cd / mkdir / cd .. sin crear carpetas antes de descargar."""
    actual = (validar_ruta_carpeta(str(dir_inicio)) or Path.cwd()).resolve()

    while True:
        subcarpetas: list[Path] = []
        sin_permiso = False
        if actual.exists():
            try:
                subcarpetas = sorted(
                    [p for p in actual.iterdir() if p.is_dir()],
                    key=lambda p: p.name.lower(),
                )
            except PermissionError:
                sin_permiso = True

        imprimir_encabezado(titulo)
        estado = "" if actual.exists() else "  (nueva — se crea al descargar)"
        print(f"│  Actual: {actual}{estado}")
        print("│")
        if sin_permiso:
            print("│  (sin permisos para leer subcarpetas aquí)")
        elif subcarpetas:
            for i, d in enumerate(subcarpetas, start=1):
                print(f"│  [{i}] {d.name}/")
        else:
            print("│  (no hay subcarpetas aquí)")

        imprimir_pie(
            etiqueta_enter,
            "<nombre> = nueva/abrir carpeta",
            "cd .. = carpeta padre",
        )
        nav_partes = [etiqueta_atras]
        if permitir_borrar:
            nav_partes.append("none = borrar")
        if permitir_cursos:
            nav_partes.append("cursos = cursos")
        nav_partes.append("salir = terminar")
        print(c_opcion(f"  {' | '.join(nav_partes)}"))

        prompt = f"  > Carpeta (1-{len(subcarpetas)}): " if subcarpetas else "  > Carpeta: "
        crudo = pedir_entrada(prompt, permitir_atras=True, permitir_cursos=permitir_cursos)
        if crudo is ATRAS:
            return ATRAS
        if permitir_borrar and crudo.lower() == "none":
            return None
        if re.fullmatch(r"cd\s*\.\.[\\/]*", crudo.lower()):
            if actual.parent == actual:
                print(c_rojo("  ! Ya estás en la raíz del sistema."))
            else:
                actual = actual.parent
            continue
        if crudo == "":
            return actual
        if crudo.isdigit():
            idx = int(crudo)
            if 1 <= idx <= len(subcarpetas):
                actual = subcarpetas[idx - 1]
                continue
            print(c_rojo(f"  ! No existe la subcarpeta [{idx}]."))
            continue

        rel = limpiar_ruta_relativa(crudo)
        if str(rel) == ".":
            print(c_rojo("  ! Escribe un nombre de carpeta válido."))
            continue
        objetivo = actual / rel
        if objetivo.exists() and objetivo.is_file():
            print(c_rojo(f"  ! '{objetivo.name}' es un archivo. Elige otro nombre."))
            continue
        actual = objetivo


def extraer_filas_pestanas_curso(texto_html: str, url_curso: str) -> list[list[dict]]:
    """
    Detecta barras de pestañas 'onetopic' de Moodle ignorando el panel de mensajería
    ('Contactos', 'Peticiones'), menús emergentes y la barra superior.
    """
    sopa = BeautifulSoup(texto_html, "html.parser")
    id_curso = parse_qs(urlparse(url_curso).query).get("id", [""])[0]
    if not id_curso:
        return []

    alcance = sopa.select_one("#region-main, main, .course-content") or sopa
    filas: list[list[dict]] = []
    firmas_vistas: set[tuple[str, ...]] = set()
    clases_excluidas = {"message-drawer", "popover-region", "navbar"}

    for lista_tabs in alcance.select("ul.nav-tabs, div.onetopic-tabs ul, [role='tablist']"):
        if lista_tabs.find_parent(attrs={"data-region": "message-drawer"}) or lista_tabs.find_parent(
            class_=lambda c: c and bool(clases_excluidas & set(c if isinstance(c, list) else c.split()))
        ):
            continue

        elementos: list[dict] = []
        secciones_vistas: set[str] = set()
        for a in lista_tabs.find_all("a", href=True):
            href_crudo = a["href"].strip()
            if href_crudo.startswith("#"):
                continue
            href = urljoin(url_curso, href_crudo)
            analizada = urlparse(href)
            if "/course/view.php" not in analizada.path:
                continue
            qs = parse_qs(analizada.query)
            if qs.get("id", [""])[0] != id_curso or "section" not in qs:
                continue
            num_sec = qs["section"][0]
            titulo = re.sub(r"\s+", " ", a.get_text(" ", strip=True)).strip()
            if not titulo or num_sec in secciones_vistas:
                continue
            secciones_vistas.add(num_sec)

            clases = " ".join(a.get("class", [])).lower()
            clases_padre = " ".join(a.parent.get("class", [])).lower() if a.parent else ""
            es_activa = (
                "active" in clases
                or "active" in clases_padre
                or a.get("aria-selected") == "true"
                or a.get("aria-current") in ("true", "page")
            )
            href_limpio = urlunparse(analizada._replace(fragment=""))
            elementos.append({"titulo": titulo, "url": href_limpio, "activa": es_activa})

        if len(elementos) >= 2:
            firma = tuple(el["url"] for el in elementos)
            if firma not in firmas_vistas:
                firmas_vistas.add(firma)
                filas.append(elementos)

    return filas


def pagina_tiene_descargables(texto_html: str) -> bool:
    """Comprueba si una página de curso o pestaña de Moodle contiene recursos descargables."""
    sopa = BeautifulSoup(texto_html, "html.parser")
    alcance = sopa.select_one("#region-main, main, .course-content") or sopa
    return bool(alcance.select_one(_SELECTOR_DESCARGABLES))


def seleccionar_pestana_curso(
    sesion: requests.Session,
    curso: dict,
    pila_inicial: list[tuple[str, str, int]] | None = None,
    cache_paginas: dict[str, str] | None = None,
    cache_visibles: dict[tuple[str, int], list[dict]] | None = None,
) -> tuple[str, list[tuple[str, str, int]] | None] | object:
    """Navega pestañas anidadas de Moodle como carpetas, ocultando pestañas vacías y bloqueando Enter en padres."""
    if cache_paginas is None:
        cache_paginas = {}
    if cache_visibles is None:
        cache_visibles = {}

    def obtener_html(url: str) -> str:
        if url not in cache_paginas:
            try:
                r = sesion.get(url, timeout=25)
            except requests.RequestException as e:
                print(c_rojo(f"  ✗ Error de conexión al cargar la sección: {e}"))
                return ""
            if "/login/" in r.url:
                raise SystemExit(c_rojo("  ✗ La sesión expiró. Vuelve a ejecutar el programa."))
            cache_paginas[url] = r.text
        return cache_paginas[url]

    def obtener_pestanas_visibles(url_actual: str, nivel: int) -> list[dict]:
        clave = (url_actual, nivel)
        if clave in cache_visibles:
            return cache_visibles[clave]
        if nivel >= 6:
            return []
        filas = extraer_filas_pestanas_curso(obtener_html(url_actual), url_actual)
        fila_cruda = filas[nivel] if nivel < len(filas) else []
        if not fila_cruda:
            cache_visibles[clave] = []
            return []

        def _tiene_contenido(tab: dict) -> bool:
            html_tab = obtener_html(tab["url"])
            sub_filas = extraer_filas_pestanas_curso(html_tab, tab["url"])
            if len(sub_filas) > nivel + 1:
                return bool(obtener_pestanas_visibles(tab["url"], nivel + 1))
            return pagina_tiene_descargables(html_tab)

        banderas = ejecutar_en_paralelo(_tiene_contenido, fila_cruda, hilos=None if nivel == 0 else 0)
        cache_visibles[clave] = [tab for tab, util in zip(fila_cruda, banderas) if util]
        return cache_visibles[clave]

    if not extraer_filas_pestanas_curso(obtener_html(curso["url"]), curso["url"]):
        return curso["url"], None
    if not pila_inicial and not obtener_pestanas_visibles(curso["url"], 0):
        return curso["url"], None

    pila: list[tuple[str, str, int]] = (
        list(pila_inicial) if pila_inicial else [(curso["nombre"], curso["url"], 0)]
    )

    while True:
        _, url_actual, nivel = pila[-1]
        fila_activa = obtener_pestanas_visibles(url_actual, nivel)
        # Al llegar a una sección hoja, entra directo a mostrar sus archivos sin pedir Enter
        if not fila_activa:
            return url_actual, pila

        ruta_visible = " / ".join(nombre for nombre, _, _ in pila)
        imprimir_encabezado("Secciones del curso")
        print(f"│  Actual: {ruta_visible}")
        print("│")
        for i, tab in enumerate(fila_activa, start=1):
            marca = " *" if tab["activa"] else ""
            print(f"│  [{i}] {tab['titulo']}/{marca}")
        imprimir_pie("cd .. = pestaña padre", "cursos = cursos", "salir = terminar")
        prompt = f"  > Sección (1-{len(fila_activa)}): "

        crudo = pedir_entrada(prompt)
        if re.fullmatch(r"cd\s*\.\.[\\/]*", crudo.lower()):
            if len(pila) > 1:
                pila.pop()
            else:
                print(c_rojo("  ! Ya estás en el nivel superior del curso."))
            continue
        if crudo.isdigit() and 1 <= int(crudo) <= len(fila_activa):
            elegida = fila_activa[int(crudo) - 1]
            pila.append((elegida["titulo"], elegida["url"], nivel + 1))
            continue
        print(c_rojo("  ! Entrada inválida."))


def abrir_carpeta(ruta: Path) -> None:
    """Abre una carpeta local en el explorador del sistema en Windows, macOS, Linux y WSL."""
    if not ruta.exists():
        print(c_rojo(f"  ! La carpeta no existe (no se guardaron archivos): {ruta}"))
        return
    try:
        if sys.platform.startswith("win") and hasattr(os, "startfile"):
            os.startfile(str(ruta))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(ruta)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        else:
            # Soporta escritorios Linux (xdg-open / gio) y WSL sobre Windows (wslview / explorer.exe)
            abridor = (
                shutil.which("xdg-open")
                or shutil.which("wslview")
                or (["gio", "open"] if shutil.which("gio") else None)
            )
            if abridor is None and shutil.which("explorer.exe") and shutil.which("wslpath"):
                ruta_win = subprocess.check_output(["wslpath", "-w", str(ruta)], text=True).strip()
                subprocess.Popen(["explorer.exe", ruta_win], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            elif abridor is None:
                print(c_rojo(f"  ! No se detectó un gestor de archivos gráfico en este sistema. Ruta: {ruta}"))
                return
            else:
                cmd = [*abridor, str(ruta)] if isinstance(abridor, list) else [abridor, str(ruta)]
                subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        print(c_verde(f"  ✓ Carpeta abierta: {ruta}"))
    except Exception as e:
        print(c_rojo(f"  ✗ No se pudo abrir la carpeta: {e}"))


# ── Menú interactivo de -config ───────────────────────────────────────────────

def configurar_raiz_curso(
    config: dict,
    cursos: list[dict],
    sesion: requests.Session,
    sesskey: str,
    html_cursos: str | None,
    cursos_extra: list[dict] | None,
) -> list[dict] | None:
    """Permite asignar o borrar la carpeta raíz por defecto de un curso usando el navegador local."""
    mostrando_mas = False
    while True:
        lista_visible = cursos_extra if (mostrando_mas and cursos_extra) else cursos
        elegido = seleccionar_curso(
            lista_visible,
            mostrando_mas=mostrando_mas,
            raices_guardadas=config["cursos"],
            permitir_atras=True,
            prefijo_titulo="Raíz del curso",
        )
        if elegido is ATRAS:
            return cursos_extra
        if elegido == "mas":
            if cursos_extra is None:
                cursos_extra = cargar_cursos_extra(cursos, sesion, sesskey, html_cursos)
            if not cursos_extra:
                print(c_rojo("  ! No se encontraron cursos adicionales."))
                continue
            mostrando_mas = True
            continue
        if elegido == "cursos":
            mostrando_mas = False
            continue

        curso_sel = elegido
        raiz_guardada = config["cursos"].get(curso_sel["nombre"])
        dir_inicio = validar_ruta_carpeta(raiz_guardada) or DIR_TRABAJO
        elegida = seleccionar_carpeta_destino(
            dir_inicio,
            titulo=f"Raíz del curso — {curso_sel['nombre']}",
            etiqueta_enter="Enter = elegir esta carpeta",
            etiqueta_atras="atras = cursos",
            permitir_cursos=False,
            permitir_borrar=True,
        )
        if elegida is ATRAS:
            continue
        if elegida is None:
            config["cursos"].pop(curso_sel["nombre"], None)
            guardar_configuracion(RUTA_CONFIG, config)
            print(c_verde(f"  ✓ Raíz eliminada para '{curso_sel['nombre']}'."))
            continue
        config["cursos"][curso_sel["nombre"]] = str(elegida)
        guardar_configuracion(RUTA_CONFIG, config)
        print(c_verde(f"  ✓ Carpeta raíz guardada para '{curso_sel['nombre']}': {elegida}"))


def _enmascarar_secreto(valor: str | None) -> str:
    """Oculta una contraseña guardada con viñetas antes de mostrarla en el menú de configuración."""
    return "*" * min(len(valor), 8) if valor else "(sin configurar)"


def _menu_editar_credenciales(config: dict) -> bool:
    """Edita credenciales en el JSON. Devuelve True si cambió usuario o contraseña."""
    cambio = False
    while True:
        usuario_vis = config["credenciales"]["usuario"] or "(sin configurar)"
        contra_vis = _enmascarar_secreto(config["credenciales"]["contrasena"])
        imprimir_encabezado("Configuración — Credenciales")
        print(f"│  [1] Usuario:    {usuario_vis}")
        print(f"│  [2] Contraseña: {contra_vis}")
        imprimir_pie("atras = menú", "salir = terminar")

        opcion = pedir_entrada("  > Opción (1-2): ", permitir_atras=True, permitir_cursos=False)
        if opcion is ATRAS:
            return cambio
        if opcion == "1":
            print(c_opcion("  none = borrar | Enter = mantener | atras = menú | salir = terminar"))
            val = pedir_entrada("  > Nuevo usuario: ", permitir_atras=True, permitir_cursos=False)
            if val is ATRAS or val == "":
                continue
            config["credenciales"]["usuario"] = None if val.lower() == "none" else val
            guardar_configuracion(RUTA_CONFIG, config)
            cambio = True
            print(c_verde("  ✓ Usuario actualizado."))
            continue
        if opcion == "2":
            print(c_opcion("  none = borrar | Enter = mantener | salir = terminar"))
            val = pedir_contrasena("  > Nueva contraseña (oculta): ")
            if val == "":
                continue
            config["credenciales"]["contrasena"] = None if val.strip().lower() == "none" else val
            guardar_configuracion(RUTA_CONFIG, config)
            cambio = True
            print(c_verde("  ✓ Contraseña actualizada."))
            continue
        print(c_rojo("  ! Escribe 1 o 2."))


def _menu_editar_defaults(config: dict) -> bool:
    """Edita los valores por defecto en el JSON. Devuelve True si cambió url_base."""
    cambio_url = False
    while True:
        dflt = config["por_defecto"]
        url_vis = dflt.get("url_base") or "(sin configurar)"
        raiz_vis = dflt.get("carpeta_raiz") or "(directorio actual)"
        hilos_vis = interpretar_hilos(dflt.get("hilos"))
        imprimir_encabezado("Configuración — Valores por defecto")
        print(f"│  [1] url_base:     {url_vis}")
        print(f"│  [2] carpeta_raiz: {raiz_vis}")
        print(f"│  [3] hilos:        {hilos_vis}")
        imprimir_pie("atras = menú", "salir = terminar")

        opcion = pedir_entrada("  > Opción (1-3): ", permitir_atras=True, permitir_cursos=False)
        if opcion is ATRAS:
            return cambio_url
        if opcion == "1":
            print(c_opcion("  none = borrar | Enter = mantener | atras = menú | salir = terminar"))
            val = pedir_entrada("  > Nueva url_base: ", permitir_atras=True, permitir_cursos=False)
            if val is ATRAS or val == "":
                continue
            if val.lower() == "none":
                dflt["url_base"] = None
            else:
                limpia = val.strip().rstrip("/")
                analizada = urlparse(limpia)
                if analizada.scheme not in ("http", "https") or not analizada.netloc:
                    print(c_rojo("  ! La URL debe comenzar con http:// o https://"))
                    continue
                dflt["url_base"] = limpia
            guardar_configuracion(RUTA_CONFIG, config)
            cambio_url = True
            print(c_verde("  ✓ url_base actualizada."))
            continue
        if opcion == "2":
            print(c_opcion("  none = directorio actual | Enter = mantener | atras = menú | salir = terminar"))
            val = pedir_entrada("  > Nueva carpeta_raiz: ", permitir_atras=True, permitir_cursos=False)
            if val is ATRAS or val == "":
                continue
            if val.lower() == "none":
                dflt["carpeta_raiz"] = None
            else:
                resuelta = validar_ruta_carpeta(val)
                if resuelta is None:
                    print(c_rojo(f"  ! Ruta inválida (o apunta a un archivo): '{val}'"))
                    continue
                dflt["carpeta_raiz"] = str(resuelta)
            guardar_configuracion(RUTA_CONFIG, config)
            aplicar_config_ejecucion(config)
            print(c_verde("  ✓ carpeta_raiz actualizada."))
            continue
        if opcion == "3":
            print(c_opcion("  0 = secuencial | none = 0 | Enter = mantener | atras = menú | salir = terminar"))
            val = pedir_entrada("  > Nuevos hilos (>= 0): ", permitir_atras=True, permitir_cursos=False)
            if val is ATRAS or val == "":
                continue
            if val.lower() == "none":
                dflt["hilos"] = 0
            elif val.isdigit():
                dflt["hilos"] = int(val)
            else:
                print(c_rojo("  ! Escribe un entero mayor o igual a 0 (0, 1, 6, ...)."))
                continue
            guardar_configuracion(RUTA_CONFIG, config)
            aplicar_config_ejecucion(config)
            print(c_verde(f"  ✓ hilos actualizado a {dflt['hilos']}."))
            continue
        print(c_rojo("  ! Escribe 1, 2 o 3."))


def menu_configuracion(config: dict) -> None:
    """Ejecuta el menú interactivo -config para editar credenciales, valores por defecto y raíces."""
    sesion: requests.Session | None = None
    sesskey = ""
    html_cursos: str | None = None
    cursos: list[dict] = []
    cursos_extra: list[dict] | None = None

    def _reiniciar_sesion() -> None:
        nonlocal sesion, sesskey, html_cursos, cursos_extra
        cursos.clear()
        cursos_extra = None
        html_cursos = None
        sesskey = ""
        if sesion is not None:
            sesion.cookies.clear()
            sesion.close()
            sesion = None

    try:
        while True:
            imprimir_encabezado("Configuración")
            print(f"│  Archivo: {RUTA_CONFIG}")
            print("│")
            print("│  [1] Editar credenciales")
            print("│  [2] Editar valores por defecto")
            print("│  [3] Editar carpeta raíz de cursos")
            imprimir_pie("salir = terminar")

            opcion = pedir_entrada("  > Opción (1-3): ", permitir_atras=False, permitir_cursos=False)
            if opcion == "1":
                if _menu_editar_credenciales(config):
                    _reiniciar_sesion()
                continue
            if opcion == "2":
                if _menu_editar_defaults(config):
                    _reiniciar_sesion()
                continue
            if opcion == "3":
                if sesion is None or not cursos:
                    _reiniciar_sesion()
                    sesion, sesskey, html_cursos = crear_sesion(config)
                    cursos = obtener_cursos_actuales(sesion, sesskey, html_precargado=html_cursos)
                    if not cursos:
                        print(c_rojo("  ✗ No se encontraron cursos."))
                        continue
                cursos_extra = configurar_raiz_curso(
                    config, cursos, sesion, sesskey, html_cursos, cursos_extra
                )
                continue
            print(c_rojo("  ! Escribe 1, 2 o 3."))
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrumpido. ¡Hasta luego!")
    finally:
        _reiniciar_sesion()


def menu_siguiente_paso(dir_destino: Path) -> object:
    """Muestra las acciones tras descargar (abrir carpeta destino, volver o ir a cursos)."""
    imprimir_encabezado("Siguiente paso")
    print("│  [1] Ir a la carpeta")
    imprimir_pie("atras = archivos", "cursos = cursos", "salir = terminar")

    while True:
        opcion = pedir_entrada("  > Opción: ", permitir_atras=True)
        if opcion is ATRAS:
            return ATRAS
        if opcion == "1":
            abrir_carpeta(dir_destino)
            continue
        print(c_rojo("  ! Escribe 1."))


# ── Flujo principal de descarga ───────────────────────────────────────────────

def _autoseleccionar_ultimos(archivos: list[dict], modo: str, cantidad: int) -> list[dict]:
    """Selecciona los últimos N archivos o últimas N secciones para los atajos CLI -last -f/-s."""
    ordenados = sorted(
        archivos,
        key=lambda x: (
            formatear_fecha(x.get("fecha"), con_hora=False),
            x.get("orden_seccion", 0),
            x.get("orden_item", 0),
        ),
    )
    if modo == "f":
        return ordenados[-cantidad:]

    secs_vistas: list[tuple[int, str]] = []
    for it in ordenados:
        sk = (it.get("orden_seccion", 0), it["seccion"])
        if sk not in secs_vistas:
            secs_vistas.append(sk)
    mantener = set(secs_vistas[-cantidad:])
    return [it for it in ordenados if (it.get("orden_seccion", 0), it["seccion"]) in mantener]


def _clave_reserva_ruta(ruta: Path) -> str:
    # Windows (NTFS) y macOS (APFS por defecto) ignoran mayúsculas/minúsculas, pero PosixPath en
    # macOS sí las distingue en Python; normalizamos para que dos hilos no pisen el mismo archivo.
    """Normaliza una ruta resuelta para evitar colisiones de descarga entre hilos en cualquier SO."""
    texto = unicodedata.normalize("NFC", str(ruta))
    if sys.platform.startswith("win") or sys.platform == "darwin":
        return texto.casefold()
    return texto


def _descargar_elementos_elegidos(
    sesion: requests.Session,
    indexados: list[dict],
    elegidos: list[int],
    dir_destino: Path,
) -> tuple[int, int, int]:
    """Descarga o exporta los elementos elegidos en paralelo y devuelve (ok, omitidos, fallidos)."""
    rutas_reservadas: set[str] = set()

    def _procesar_uno(n: int) -> tuple[str, str]:
        item = indexados[n - 1]
        tipo = item.get("tipo", "archivo")
        url_orig = item["url"]
        nombre = item["nombre"]

        if tipo == "enlace":
            try:
                url_real = resolver_enlace_externo(sesion, url_orig)
                ruta_md = guardar_enlace_en_md(dir_destino, nombre, url_real)
                return "ok", f"[ENLACE] {nombre} → {ruta_md.name}"
            except Exception as e:
                return "fail", f"[ENLACE] {nombre}: {e}"

        if tipo == "tarea":
            try:
                carpeta = guardar_tarea(sesion, url_orig, nombre, dir_destino)
                return "ok", f"[TAREA] {carpeta.name}/"
            except Exception as e:
                return "fail", f"[TAREA] {nombre}: {e}"

        if tipo == "foro":
            try:
                ruta_md = guardar_foro_md(sesion, url_orig, nombre, dir_destino)
                return "ok", f"[FORO] {ruta_md.name}"
            except Exception as e:
                return "fail", f"[FORO] {nombre}: {e}"

        if tipo == "taller":
            try:
                carpeta = guardar_taller(sesion, url_orig, nombre, dir_destino)
                return "ok", f"[TALLER] {carpeta.name}/"
            except Exception as e:
                return "fail", f"[TALLER] {nombre}: {e}"

        if tipo == "entrega":
            try:
                carpeta = guardar_entrega(sesion, url_orig, nombre, dir_destino)
                return "ok", f"[ENTREGA] {carpeta.name}/"
            except Exception as e:
                return "fail", f"[ENTREGA] {nombre}: {e}"

        url_descarga = url_orig
        if not item.get("resuelto", True):
            nombre, fecha, url_descarga, es_real = resolver_metadatos_recurso(sesion, url_orig, nombre)
            if not es_real:
                return "skip", f"{item['nombre']} (no es un archivo descargable)"
            item["nombre"] = nombre
            if fecha:
                item["fecha"] = fecha
            item["url"] = url_descarga
            item["resuelto"] = True

        objetivo = dir_destino / nombre
        clave_ruta = _clave_reserva_ruta(objetivo)
        with _CANDADO_DISCO:
            if objetivo.exists() or clave_ruta in rutas_reservadas:
                return "skip", f"{nombre} (ya existe)"
            rutas_reservadas.add(clave_ruta)

        try:
            guardado = descargar_archivo(sesion, url_descarga, objetivo)
            kb = guardado.stat().st_size / 1024.0
            return "ok", f"{guardado.name} ({kb:.1f} KB)"
        except Exception as e:
            with _CANDADO_DISCO:
                rutas_reservadas.discard(clave_ruta)
            return "fail", f"{nombre}: {e}"

    ok = omitidos = fallos = 0
    for estado, msg in ejecutar_en_paralelo(_procesar_uno, elegidos):
        if estado == "ok":
            print(c_verde(f"  ✓ OK      {msg}"))
            ok += 1
        elif estado == "skip":
            print(f"  - OMITIDO {msg}")
            omitidos += 1
        else:
            print(c_rojo(f"  ✗ FALLO   {msg}"))
            fallos += 1
    return ok, omitidos, fallos


def principal() -> None:
    """Punto de entrada: lee banderas CLI, inicia sesión, gestiona cursos/pestañas/descargas y limpia caché."""
    config = cargar_configuracion(RUTA_CONFIG)
    if tiene_bandera_config(sys.argv[1:]):
        menu_configuracion(config)
        return

    modo_cli, cant_cli = analizar_argumentos_cli(sys.argv[1:])
    sesion: requests.Session | None = None
    html_cursos: str | None = None
    cursos: list[dict] = []
    cursos_extra: list[dict] | None = None
    cache_paginas_tabs: dict[str, str] = {}
    cache_visibles_tabs: dict[tuple[str, int], list[dict]] = {}
    cache_archivos_pagina: dict[str, list[dict]] = {}

    try:
        sesion, sesskey, html_cursos = crear_sesion(config)
        if modo_cli:
            etiq = "archivo(s)" if modo_cli == "f" else "sección(es)"
            print(f"  → Modo CLI activo: autoseleccionando últimos {cant_cli} {etiq}.")

        cursos = obtener_cursos_actuales(sesion, sesskey, html_precargado=html_cursos)
        if not cursos:
            print(c_rojo("  ✗ No se encontraron cursos."))
            return

        mostrando_mas = False
        while True:
            lista_visible = cursos_extra if (mostrando_mas and cursos_extra) else cursos
            elegido = seleccionar_curso(lista_visible, mostrando_mas=mostrando_mas)
            if elegido == "mas":
                if cursos_extra is None:
                    cursos_extra = cargar_cursos_extra(cursos, sesion, sesskey, html_cursos)
                if not cursos_extra:
                    print(c_rojo("  ! No se encontraron cursos adicionales."))
                    continue
                mostrando_mas = True
                continue
            if elegido == "cursos":
                mostrando_mas = False
                continue

            curso = elegido
            pila_tabs: list[tuple[str, str, int]] | None = None
            cache_paginas_tabs.clear()
            cache_visibles_tabs.clear()
            cache_archivos_pagina.clear()

            try:
                while True:
                    res_tab = seleccionar_pestana_curso(
                        sesion,
                        curso,
                        pila_inicial=pila_tabs,
                        cache_paginas=cache_paginas_tabs,
                        cache_visibles=cache_visibles_tabs,
                    )
                    if res_tab is ATRAS:
                        break
                    url_objetivo, pila_tabs = res_tab

                    if url_objetivo not in cache_archivos_pagina:
                        print(f"\n  ↻ Escaneando '{curso['nombre']}'...")
                        cache_archivos_pagina[url_objetivo] = obtener_archivos_curso(
                            sesion,
                            url_objetivo,
                            html_precargado=cache_paginas_tabs.get(url_objetivo),
                        )
                    else:
                        print(c_verde("\n  ✓ Usando lista en caché."))

                    todos_archivos = cache_archivos_pagina[url_objetivo]
                    if not todos_archivos:
                        print(c_rojo("  ! No se encontraron archivos descargables en esta página."))
                        if pila_tabs is None:
                            break
                        if len(pila_tabs) > 1:
                            pila_tabs.pop()
                        continue

                    vista_previa: list[dict] | None = None
                    volver_a_cursos = False

                    while True:
                        en_vista = vista_previa is not None
                        mostrados = vista_previa if en_vista else todos_archivos

                        if modo_cli and not en_vista:
                            indexados = _autoseleccionar_ultimos(mostrados, modo_cli, cant_cli)
                            elegidos = list(range(1, len(indexados) + 1))
                            imprimir_encabezado(f"Autoseleccionados {len(indexados)} elemento(s)")
                            for i, it in enumerate(indexados, start=1):
                                print(f"│  {i:>2}. {it['nombre']}  ({it['seccion']})")
                            imprimir_pie()
                        else:
                            indexados, mapa_secciones = mostrar_archivos_agrupados(mostrados)
                            sel = pedir_seleccion_archivos(
                                len(indexados),
                                mapa_secciones,
                                en_vista_previa=en_vista,
                                permitir_atras=en_vista,
                                permitir_cd_up=(pila_tabs is not None),
                            )

                            if sel is SUBIR_TAB:
                                if pila_tabs and len(pila_tabs) > 1:
                                    pila_tabs.pop()
                                break

                            if sel is ATRAS:
                                if en_vista:
                                    vista_previa = None
                                    continue
                                if pila_tabs is None:
                                    volver_a_cursos = True
                                elif len(pila_tabs) > 1:
                                    pila_tabs.pop()
                                break

                            if isinstance(sel, tuple) and sel[0] == "ext":
                                elegidos_ext = sel[1]
                                print(f"\n  ↻ Resolviendo extensiones de {len(elegidos_ext)} elemento(s)...")
                                por_resolver = [
                                    indexados[n - 1]
                                    for n in elegidos_ext
                                    if not indexados[n - 1].get("resuelto", False)
                                ]
                                if por_resolver:
                                    def _resolver_uno(it: dict):
                                        return (it, *resolver_metadatos_recurso(sesion, it["url"], it["nombre"]))

                                    for it, fn, dt, url, ok in ejecutar_en_paralelo(_resolver_uno, por_resolver):
                                        if not ok:
                                            print(f"  - OMITIDO {it['nombre']} (no es un archivo descargable)")
                                            it["_invalido"] = True
                                            continue
                                        it["nombre"] = fn
                                        if dt:
                                            it["fecha"] = dt
                                        it["url"] = url
                                        it["resuelto"] = True

                                subconjunto = [
                                    indexados[n - 1]
                                    for n in elegidos_ext
                                    if not indexados[n - 1].get("_invalido", False)
                                ]
                                if not subconjunto:
                                    print(c_rojo("  ! Ninguno de los elementos elegidos es descargable."))
                                    continue
                                vista_previa = subconjunto
                                continue

                            elegidos = sel

                        raiz_curso_cruda = config.get("cursos", {}).get(curso["nombre"])
                        inicio_nav = validar_ruta_carpeta(raiz_curso_cruda) or DIR_TRABAJO
                        dir_destino = seleccionar_carpeta_destino(inicio_nav)
                        if dir_destino is ATRAS:
                            if modo_cli:
                                if pila_tabs is None:
                                    volver_a_cursos = True
                                elif len(pila_tabs) > 1:
                                    pila_tabs.pop()
                                break
                            continue

                        print(f"\n  ↻ Procesando {len(elegidos)} elemento(s) → '{dir_destino}'\n")
                        ok_c, omit_c, fall_c = _descargar_elementos_elegidos(sesion, indexados, elegidos, dir_destino)
                        print(f"\n  Resumen: {ok_c} descargado(s), {omit_c} omitido(s), {fall_c} fallido(s).")

                        if menu_siguiente_paso(dir_destino) is ATRAS:
                            vista_previa = None
                            if modo_cli:
                                if pila_tabs is None:
                                    volver_a_cursos = True
                                elif len(pila_tabs) > 1:
                                    pila_tabs.pop()
                                break
                            continue

                    if volver_a_cursos:
                        break
            except IrACursos:
                continue
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrumpido. ¡Hasta luego!")
    finally:
        # Limpia toda la caché en memoria y las cookies de sesión al cerrar o detener el programa
        cache_paginas_tabs.clear()
        cache_visibles_tabs.clear()
        cache_archivos_pagina.clear()
        cursos.clear()
        if cursos_extra is not None:
            cursos_extra.clear()
        html_cursos = None
        if sesion is not None:
            sesion.cookies.clear()
            sesion.close()


if __name__ == "__main__":
    principal()
