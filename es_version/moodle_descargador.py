import getpass
import re
import sys
from collections import defaultdict
from datetime import datetime
from email.utils import parsedate_to_datetime
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlencode, urljoin, urlparse, urlunparse

import requests
from bs4 import BeautifulSoup

# Asegura que los símbolos Unicode se muestren bien en terminales de Windows
try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

RUTA_CONFIG = Path(__file__).resolve().parent / "moodle_config_es.md"
URL_BASE: str | None = None
DIR_TRABAJO = Path.cwd().resolve()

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

# Se mantienen meses en español e inglés porque dependen del idioma de la plataforma Moodle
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

# Centinela / señal de navegación
ATRAS = object()


class IrACursos(Exception):
    """Se lanza cuando el usuario escribe 'cursos' para volver directo a la lista de cursos."""


# ── Utilidades de interfaz ────────────────────────────────────────────────────

def imprimir_encabezado(titulo: str) -> None:
    print(f"\n┌─ {titulo}")
    print("│")


def imprimir_pie() -> None:
    print("└─────────────────────────────────────────")


def pedir_entrada(
    mensaje: str, permitir_atras: bool = False, permitir_cursos: bool = True
) -> str | object:
    """Lee entrada: 'salir' termina, 'cursos' vuelve a cursos, 'atras' devuelve ATRAS."""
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
    """Lee una contraseña oculta; escribir 'salir' termina el programa."""
    valor = getpass.getpass(mensaje)
    if valor.strip().lower() == "salir":
        print("\n  ¡Hasta luego!")
        raise SystemExit(0)
    return valor


# ── Utilidades de nombres y fechas ────────────────────────────────────────────

def limpiar_nombre(nombre: str, max_largo: int = 100) -> str:
    nombre = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", nombre).strip(" .")
    return nombre[:max_largo] or "sin_titulo"


def limpiar_ruta_relativa(texto: str) -> Path:
    partes = [p for p in re.split(r"[\\/]+", texto.strip()) if p and p not in (".", "..")]
    if not partes:
        return Path(".")
    return Path(*[limpiar_nombre(p, 80) for p in partes])


def corregir_codificacion(texto: str) -> str:
    """Corrige bytes UTF-8 decodificados como latin-1 en cabeceras HTTP (ej. 'SESIÃ“N' -> 'SESIÓN')."""
    try:
        return texto.encode("latin-1").decode("utf-8")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return texto


def formatear_fecha(dt: datetime | None, con_hora: bool = False) -> str:
    if not dt:
        return "Sin fecha"
    return dt.strftime("%Y-%m-%d %H:%M" if con_hora else "%Y-%m-%d")


def letra_seccion(indice: int) -> str:
    """Convierte 0 -> 'a', 1 -> 'b', ..., 25 -> 'z', 26 -> 'aa', ..."""
    caracteres = []
    n = indice
    while True:
        caracteres.append(chr(ord("a") + (n % 26)))
        n = n // 26 - 1
        if n < 0:
            break
    return "".join(reversed(caracteres))


# ── Configuración, autenticación y cursos ─────────────────────────────────────

def cargar_configuracion(ruta: Path) -> dict[str, str | None]:
    """Lee URL_BASE, USUARIO y CONTRASENA desde moodle_config_es.md (crea valores por defecto si falta)."""
    valores: dict[str, str | None] = {
        "URL_BASE": None,
        "USUARIO": None,
        "CONTRASENA": None,
    }
    if not ruta.exists():
        ruta.write_text("URL_BASE = None\nUSUARIO = None\nCONTRASENA = None\n", encoding="utf-8")
        return valores

    for linea in ruta.read_text(encoding="utf-8").splitlines():
        limpia = linea.strip()
        if not limpia or limpia.startswith("#") or "=" not in limpia:
            continue
        clave, valor = limpia.split("=", 1)
        clave = clave.strip().upper()
        valor = valor.strip().strip('"').strip("'").strip()
        if clave in valores:
            valores[clave] = None if valor == "" or valor.lower() == "none" else valor
    return valores


def validar_url_moodle(sesion: requests.Session, url: str) -> tuple[str | None, str]:
    """
    Comprueba que la URL corresponda a un Moodle accesible probando /login/index.php.
    Devuelve (url_base_normalizada, login_token) o (None, "") si no es válida.
    """
    url_limpia = url.strip().rstrip("/")
    analizada = urlparse(url_limpia)
    if analizada.scheme not in ("http", "https") or not analizada.netloc:
        print("  ! La URL debe comenzar con http:// o https://")
        return None, ""

    for sufijo in ("/login/index.php", "/my/courses.php", "/my"):
        if url_limpia.lower().endswith(sufijo):
            url_limpia = url_limpia[: -len(sufijo)].rstrip("/")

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
            texto_minusc = pagina.text.lower()
            es_moodle = (
                "logintoken" in texto_minusc
                or "moodle" in texto_minusc
                or 'name="username"' in texto_minusc
            )
            if not es_moodle:
                ultimo_error = f"No parece una página de inicio de sesión de Moodle: {pagina.url}"
                continue

            url_final = urlparse(pagina.url)
            ruta_final = re.sub(r"/login/index\.php.*$", "", url_final.path, flags=re.I).rstrip("/")
            base_resuelta = f"{url_final.scheme}://{url_final.netloc}{ruta_final}"

            sopa = BeautifulSoup(pagina.text, "html.parser")
            campo_token = sopa.find("input", {"name": "logintoken"})
            token_login = campo_token["value"] if campo_token else ""
            return base_resuelta, token_login
        except Exception as e:
            ultimo_error = f"No se pudo conectar a '{url_login}': {e}"

    print(f"  ! {ultimo_error or 'URL de Moodle no válida.'}")
    return None, ""


def crear_sesion() -> tuple[requests.Session, str]:
    global URL_BASE
    sesion = requests.Session()
    sesion.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
        )
    })

    imprimir_encabezado("Descargador de Moodle")
    print("│  Escribe 'salir' en cualquier paso para terminar.")
    print(f"│  Configuración: {RUTA_CONFIG}")
    imprimir_pie()

    config = cargar_configuracion(RUTA_CONFIG)

    # 1) Verificar URL_BASE
    url_candidata = config["URL_BASE"]
    token_login = ""
    while True:
        if not url_candidata:
            url_candidata = pedir_entrada("\n  URL_BASE de Moodle (o 'salir'): ")
        url_valida, token_login = validar_url_moodle(sesion, url_candidata)
        if url_valida:
            URL_BASE = url_valida
            print(f"  ✓ Conectado a Moodle: {URL_BASE}")
            break
        url_candidata = None

    url_login = f"{URL_BASE}/login/index.php"
    usuario_cfg = config["USUARIO"]
    contrasena_cfg = config["CONTRASENA"]
    primer_intento = True

    # 2) Verificar USUARIO y CONTRASENA (repite si falla, permite 'salir')
    while True:
        if primer_intento:
            usuario = usuario_cfg if usuario_cfg is not None else pedir_entrada("\n  Usuario (código): ")
            contrasena = (
                contrasena_cfg if contrasena_cfg is not None else pedir_contrasena("  Contraseña (oculta): ")
            )
            primer_intento = False
        else:
            _, token_login = validar_url_moodle(sesion, URL_BASE)
            usuario = pedir_entrada("\n  Usuario (código, o 'salir'): ")
            contrasena = pedir_contrasena("  Contraseña (oculta, o 'salir'): ")

        datos = {
            "username": usuario,
            "password": contrasena,
            "logintoken": token_login,
        }
        try:
            resp = sesion.post(url_login, data=datos, timeout=25, allow_redirects=True)
        except Exception as e:
            print(f"  ✗ Error de conexión al iniciar sesión: {e}. Intenta de nuevo (o 'salir').")
            continue

        resp_minusc = resp.text.lower()
        if "/login/" in resp.url or "loginerrors" in resp_minusc or "invalidlogin" in resp_minusc:
            print("  ✗ Inicio de sesión fallido. Verifica usuario/contraseña (o 'salir').")
            continue

        try:
            pagina_cursos = sesion.get(f"{URL_BASE}/my/courses.php", timeout=25, allow_redirects=True)
        except Exception as e:
            print(f"  ✗ Error al verificar la sesión: {e}. Intenta de nuevo (o 'salir').")
            continue

        pc_minusc = pagina_cursos.text.lower()
        sesion_activa = (
            "/login/" not in pagina_cursos.url
            and "logout.php?sesskey=" in pc_minusc
            and "notloggedin" not in pc_minusc
        )
        if not sesion_activa:
            print("  ✗ Inicio de sesión fallido. Verifica usuario/contraseña (o 'salir').")
            continue

        coincidencia = (
            re.search(r'"sesskey":"([^"]+)"', pagina_cursos.text)
            or re.search(r'M\.cfg\.sesskey\s*=\s*["\']([^"\']+)["\']', pagina_cursos.text)
            or re.search(r'name="sesskey"\s+value="([^"]+)"', pagina_cursos.text)
        )
        sesskey = coincidencia.group(1) if coincidencia else ""
        if not sesskey:
            print("  ✗ No se pudo verificar la clave de sesión. Intenta de nuevo (o 'salir').")
            continue

        print("  ✓ Inicio de sesión exitoso.")
        return sesion, sesskey


def _extraer_enlaces_cursos(contenedor) -> list[dict]:
    vistos: set[int] = set()
    cursos: list[dict] = []
    for enlace in contenedor.select('a[href*="/course/view.php?id="]'):
        href = enlace.get("href", "")
        qs = parse_qs(urlparse(href).query)
        if "id" not in qs or not qs["id"][0].isdigit():
            continue
        id_curso = int(qs["id"][0])
        nombre = enlace.get_text(" ", strip=True)
        if id_curso in vistos or not nombre:
            continue
        vistos.add(id_curso)
        cursos.append({"id": id_curso, "nombre": nombre, "url": urljoin(URL_BASE, href)})
    return cursos


def obtener_cursos_actuales(sesion: requests.Session, sesskey: str) -> list[dict]:
    """
    Si existe una pestaña 'Semestre actual', carga solo esos cursos.
    De lo contrario, carga TODOS los cursos matriculados (funciona en cualquier Moodle).
    """
    resp = sesion.get(f"{URL_BASE}/my/courses.php", timeout=25)
    sopa = BeautifulSoup(resp.text, "html.parser")

    contenedor = None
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
                break

    if contenedor:
        cursos = _extraer_enlaces_cursos(contenedor)
        if cursos:
            return cursos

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
            ar = sesion.post(url_ajax, json=carga, timeout=25)
            datos = ar.json()
            if isinstance(datos, list) and not datos[0].get("error"):
                todos = datos[0].get("data", {}).get("courses", [])
                if todos:
                    return [
                        {
                            "id": c["id"],
                            "nombre": c.get("fullname", c.get("shortname", "Sin nombre")),
                            "url": c.get("viewurl") or f"{URL_BASE}/course/view.php?id={c['id']}",
                        }
                        for c in todos
                    ]
        except Exception:
            pass

    return _extraer_enlaces_cursos(sopa)


# ── Detección y descarga de recursos ──────────────────────────────────────────

def agregar_parametro_url(url: str, clave: str, valor: str) -> str:
    analizada = urlparse(url)
    qs = parse_qs(analizada.query, keep_blank_values=True)
    qs[clave] = [valor]
    return urlunparse(analizada._replace(query=urlencode(qs, doseq=True)))


def extraer_url_pluginfile_incrustada(texto_html: str, url_base: str) -> str | None:
    sopa = BeautifulSoup(texto_html, "html.parser")
    selectores = [
        ('object[data*="/pluginfile.php/"]', "data"),
        ('iframe[src*="/pluginfile.php/"]', "src"),
        ('embed[src*="/pluginfile.php/"]', "src"),
        ('source[src*="/pluginfile.php/"]', "src"),
        ('a[href*="/pluginfile.php/"]', "href"),
    ]
    for css, attr in selectores:
        el = sopa.select_one(css)
        if el and el.get(attr):
            return urljoin(url_base, el.get(attr))

    m = re.search(r'(https?://[^"\'<>\s\\]+/pluginfile\.php/[^"\'<>\s\\]+)', texto_html)
    if m:
        return m.group(1)
    m_rel = re.search(r'(/moodle/pluginfile\.php/[^"\'<>\s\\]+)', texto_html)
    if m_rel:
        return urljoin(url_base, m_rel.group(1))
    return None


def resolver_nombre_desde_respuesta(resp: requests.Response, nombre_respaldo: str) -> str:
    respaldo = limpiar_nombre(corregir_codificacion(nombre_respaldo), 120)
    nombre_archivo = None

    cd = resp.headers.get("Content-Disposition", "")
    m_utf = re.search(r"filename\*\s*=\s*UTF-8''([^;]+)", cd, re.I)
    m_std = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m_utf:
        crudo = unquote(m_utf.group(1), encoding="utf-8", errors="replace")
        nombre_archivo = limpiar_nombre(crudo, 120)
    elif m_std:
        crudo = corregir_codificacion(unquote(m_std.group(1).strip(), encoding="utf-8", errors="replace"))
        nombre_archivo = limpiar_nombre(crudo, 120)

    if not nombre_archivo or not Path(nombre_archivo).suffix:
        nombre_ruta = unquote(Path(urlparse(resp.url).path).name, encoding="utf-8", errors="replace")
        if nombre_ruta and "." in nombre_ruta and not nombre_ruta.lower().endswith(".php"):
            nombre_archivo = limpiar_nombre(corregir_codificacion(nombre_ruta), 120)

    if not nombre_archivo:
        nombre_archivo = respaldo

    if not Path(nombre_archivo).suffix:
        tipo = resp.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
        ext = MIME_A_EXTENSION.get(tipo, "")
        if ext:
            nombre_archivo += ext

    return nombre_archivo


def resolver_metadatos_recurso(
    sesion: requests.Session, url: str, nombre_respaldo: str
) -> tuple[str, datetime | None, str, bool]:
    """Desenvuelve páginas HTML de Moodle y devuelve (nombre, fecha, url_final, es_archivo_real)."""
    if "/mod/page/view.php" in url:
        nombre = limpiar_nombre(nombre_respaldo, 115)
        if not nombre.lower().endswith(".html"):
            nombre += ".html"
        return nombre, None, url, True

    url_candidata = agregar_parametro_url(url, "redirect", "1") if "/mod/resource/view.php" in url else url

    for _ in range(2):
        try:
            with sesion.get(url_candidata, stream=True, allow_redirects=True, timeout=20) as r:
                tipo = r.headers.get("Content-Type", "").split(";", 1)[0].strip().lower()
                if tipo == "text/html" and "/pluginfile.php/" not in r.url:
                    incrustada = extraer_url_pluginfile_incrustada(r.text, r.url)
                    if incrustada and incrustada != url_candidata:
                        url_candidata = incrustada
                        continue
                    return limpiar_nombre(nombre_respaldo, 120), None, r.url, False

                nombre = resolver_nombre_desde_respuesta(r, nombre_respaldo)
                lm = r.headers.get("Last-Modified")
                fecha = (
                    parsedate_to_datetime(lm).astimezone().replace(tzinfo=None) if lm else None
                )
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
    """Extrae el título limpio de la sección sin textos de accesibilidad en español o inglés."""
    el_titulo = sec.select_one(
        ".sectionname a, .sectionname, h3.sectionname, [data-for='section_title'] a, "
        "[data-for='section_title'], h2, h3"
    )
    if not el_titulo:
        return "General"

    crudo = el_titulo.get_text(" ", strip=True)
    crudo = re.sub(r"^\s*(Seleccionar sección|Select section)\s+", "", crudo, flags=re.I)
    crudo = re.split(r"\s+(?:Colapsar|Expandir|Collapse|Expand)\b", crudo, maxsplit=1, flags=re.I)[0]
    crudo = re.sub(r"\s+", " ", crudo).strip()
    return crudo or "General"


def obtener_archivos_curso(
    sesion: requests.Session,
    url_curso: str,
    ultimas_n_secciones: int | None = None,
    resolver_metadatos: bool = True,
) -> list[dict]:
    resp = sesion.get(url_curso, timeout=25)
    if "/login/" in resp.url:
        raise SystemExit("  ✗ La sesión expiró. Vuelve a ejecutar el programa.")

    sopa = BeautifulSoup(resp.text, "html.parser")
    secciones = sopa.select("li.section, div.course-section, [data-for='section']") or [sopa]

    por_seccion: list[tuple[str, datetime | None, list[dict]]] = []
    urls_vistas: set[str] = set()

    for idx_sec, sec in enumerate(secciones):
        nombre_sec = extraer_titulo_seccion_limpio(sec)
        fecha_sec = extraer_fecha_seccion(sec, nombre_sec)
        elementos: list[dict] = []

        for enlace in sec.select('a[href*="/mod/resource/view.php"], a[href*="/pluginfile.php/"]'):
            href = urljoin(url_curso, enlace.get("href", ""))
            if href in urls_vistas:
                continue
            urls_vistas.add(href)
            etiqueta = re.sub(
                r"\s+(Archivo|File)$", "", enlace.get_text(" ", strip=True), flags=re.I
            ).strip()
            elementos.append({
                "url": href,
                "etiqueta": etiqueta or "archivo",
                "seccion": nombre_sec,
                "orden_seccion": idx_sec,
                "fecha_sec": fecha_sec,
            })

        # Páginas de Moodle (/mod/page/view.php) — se guardan como .html independiente
        for enlace in sec.select('a[href*="/mod/page/view.php"]'):
            href = urljoin(url_curso, enlace.get("href", ""))
            href_limpio = urlunparse(urlparse(href)._replace(fragment=""))
            if href_limpio in urls_vistas:
                continue
            urls_vistas.add(href_limpio)
            etiqueta = re.sub(
                r"\s+(Página|Pagina|Page)$", "", enlace.get_text(" ", strip=True), flags=re.I
            ).strip()
            elementos.append({
                "url": href_limpio,
                "etiqueta": etiqueta or "pagina",
                "seccion": nombre_sec,
                "orden_seccion": idx_sec,
                "fecha_sec": fecha_sec,
            })

        for enlace in sec.select('a[href*="/mod/folder/view.php"]'):
            url_carpeta = urljoin(url_curso, enlace.get("href", ""))
            if url_carpeta in urls_vistas:
                continue
            urls_vistas.add(url_carpeta)
            try:
                rc = sesion.get(url_carpeta, timeout=20)
                sopa_carpeta = BeautifulSoup(rc.text, "html.parser")
                for fa in sopa_carpeta.select('a[href*="/pluginfile.php/"]'):
                    furl = urljoin(url_carpeta, fa.get("href", ""))
                    if furl in urls_vistas:
                        continue
                    urls_vistas.add(furl)
                    etiqueta_f = fa.get_text(" ", strip=True) or "archivo"
                    elementos.append({
                        "url": furl,
                        "etiqueta": etiqueta_f,
                        "seccion": nombre_sec,
                        "orden_seccion": idx_sec,
                        "fecha_sec": fecha_sec,
                    })
            except Exception:
                pass

        if elementos:
            por_seccion.append((nombre_sec, fecha_sec, elementos))

    if ultimas_n_secciones is not None and por_seccion:
        secciones_objetivo = por_seccion[-ultimas_n_secciones:]
    else:
        secciones_objetivo = por_seccion

    if not resolver_metadatos:
        for _, fecha_sec, elementos in secciones_objetivo:
            if fecha_sec is None and elementos:
                fecha_probada = None
                for prueba in elementos[:2]:
                    _, fp, _, _ = resolver_metadatos_recurso(
                        sesion, prueba["url"], prueba["etiqueta"]
                    )
                    if fp:
                        fecha_probada = fp
                        break
                fecha_respaldo = fecha_probada or datetime.now()
                for el in elementos:
                    el["fecha_sec"] = fecha_respaldo

        crudos = [el for _, _, elems in secciones_objetivo for el in elems]
        print(f"  ✓ Cargados {len(crudos)} recurso(s) (modo rápido).")
        return [
            {
                "nombre": limpiar_nombre(el["etiqueta"], 120),
                "url": el["url"],
                "seccion": el["seccion"],
                "orden_seccion": el["orden_seccion"],
                "fecha": el["fecha_sec"],
                "resuelto": False,
            }
            for el in crudos
        ]

    crudos = [el for _, _, elems in secciones_objetivo for el in elems]
    print(f"  ↻ Inspeccionando {len(crudos)} recurso(s)...")
    archivos: list[dict] = []
    urls_finales_vistas: set[str] = set()
    respaldo_por_seccion: dict[str, datetime] = {}

    for el in crudos:
        nombre, fecha, url_final, es_real = resolver_metadatos_recurso(
            sesion, el["url"], el["etiqueta"]
        )
        if not es_real or url_final in urls_finales_vistas:
            continue
        urls_finales_vistas.add(url_final)
        if fecha:
            respaldo_por_seccion.setdefault(el["seccion"], fecha)
        fecha_resuelta = (
            fecha
            or el["fecha_sec"]
            or respaldo_por_seccion.get(el["seccion"])
            or datetime.now()
        )
        archivos.append({
            "nombre": nombre,
            "url": url_final,
            "seccion": el["seccion"],
            "orden_seccion": el["orden_seccion"],
            "fecha": fecha_resuelta,
            "resuelto": True,
        })
    return archivos


def guardar_pagina_moodle_html(sesion: requests.Session, url_pagina: str, destino: Path) -> Path:
    """Descarga una Página de Moodle (/mod/page/view.php) como archivo HTML UTF-8 limpio."""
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
    titulo = destino.stem
    html_interno = str(contenido) if contenido else r.text
    doc = (
        "<!DOCTYPE html>\n"
        '<html lang="es"><head><meta charset="utf-8">'
        f"<title>{titulo}</title>"
        "<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:860px;"
        "margin:2rem auto;padding:0 1rem;line-height:1.6;color:#222}"
        "img{max-width:100%;height:auto}table{border-collapse:collapse;width:100%}"
        "td,th{border:1px solid #ddd;padding:6px 10px}</style></head><body>"
        f"<h1>{titulo}</h1>\n{html_interno}\n</body></html>\n"
    )
    if destino.suffix.lower() != ".html":
        destino = destino.with_suffix(".html")
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(doc, encoding="utf-8")
    return destino


def descargar_archivo(sesion: requests.Session, url_archivo: str, destino: Path) -> Path:
    """
    Descarga un archivo y crea su carpeta padre SOLO tras confirmar que la respuesta
    es válida (evita carpetas vacías ante errores o 'atras').
    """
    if "/mod/page/view.php" in url_archivo:
        return guardar_pagina_moodle_html(sesion, url_archivo, destino)

    url_objetivo = url_archivo

    for _ in range(2):
        with sesion.get(url_objetivo, stream=True, allow_redirects=True, timeout=60) as r:
            r.raise_for_status()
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

            iterador = r.iter_content(chunk_size=8192)
            primer_bloque = next(iterador, b"")

            if not destino.suffix and primer_bloque:
                if primer_bloque.startswith(b"%PDF"):
                    destino = destino.with_suffix(".pdf")
                elif primer_bloque.startswith(b"\x89PNG"):
                    destino = destino.with_suffix(".png")
                elif primer_bloque.startswith(b"\xff\xd8\xff"):
                    destino = destino.with_suffix(".jpg")
                elif primer_bloque.startswith(b"GIF8"):
                    destino = destino.with_suffix(".gif")
                elif primer_bloque.startswith(b"PK\x03\x04"):
                    destino = destino.with_suffix(".zip")

            destino.parent.mkdir(parents=True, exist_ok=True)
            with open(destino, "wb") as f:
                if primer_bloque:
                    f.write(primer_bloque)
                for bloque in iterador:
                    if bloque:
                        f.write(bloque)
            return destino

    raise RuntimeError("No se pudo resolver una URL descargable.")


# ── Menús interactivos ────────────────────────────────────────────────────────

def seleccionar_curso(cursos: list[dict]) -> dict:
    imprimir_encabezado("Cursos disponibles")
    for i, c in enumerate(cursos, start=1):
        print(f"│  [{i}] {c['nombre']}")
    imprimir_pie()

    while True:
        opcion = pedir_entrada(f"  > Curso (1-{len(cursos)}, salir): ", permitir_cursos=False)
        if isinstance(opcion, str) and opcion.isdigit():
            idx = int(opcion)
            if 1 <= idx <= len(cursos):
                return cursos[idx - 1]
        print(f"  ! Escribe un número entre 1 y {len(cursos)}, o 'salir'.")


def seleccionar_modo_carga() -> tuple[int | None, bool, bool] | object:
    """Devuelve (ultimas_n_secciones_o_None, resolver_metadatos, autodescargar_todo) o ATRAS."""
    imprimir_encabezado("Modo de carga")
    print("│  [a] Todos los archivos — rápido (extensiones al descargar)")
    print("│  [b] Todos los archivos — completo (extensiones desde el inicio)")
    print("│  [c] Descargar TODO de la última sección")
    print("│  [d] Descargar TODO el curso")
    print("│  [1-20] Últimas N secciones — rápido")
    imprimir_pie()

    while True:
        opcion = pedir_entrada("  > Modo (a-d, 1-20, atras, cursos, salir): ", permitir_atras=True)
        if opcion is ATRAS:
            return ATRAS
        minusc = opcion.lower()
        if minusc == "a":
            return None, False, False
        if minusc == "b":
            return None, True, False
        if minusc == "c":
            return 1, True, True
        if minusc == "d":
            return None, True, True
        if minusc.isdigit() and 1 <= int(minusc) <= 20:
            return int(minusc), False, False
        print("  ! Escribe a, b, c, d, un número 1-20, 'atras', 'cursos' o 'salir'.")


def mostrar_archivos_agrupados(archivos: list[dict]) -> tuple[list[dict], dict[str, list[int]]]:
    grupos: dict[str, list[dict]] = defaultdict(list)
    for a in archivos:
        grupos[formatear_fecha(a["fecha"], con_hora=False)].append(a)

    fechas_ordenadas = sorted(grupos.keys())
    indexados: list[dict] = []
    mapa_secciones: dict[str, list[int]] = {}
    contador_sec = 0

    imprimir_encabezado("Archivos del curso (más antiguo → más reciente)")
    for fecha in fechas_ordenadas:
        print(f"│\n│  ▸ {fecha}")
        ultima_seccion: str | None = None
        clave_actual: str | None = None
        for a in sorted(
            grupos[fecha],
            key=lambda x: (x.get("orden_seccion", 0), x["nombre"].lower()),
        ):
            if a["seccion"] != ultima_seccion:
                clave_actual = letra_seccion(contador_sec)
                contador_sec += 1
                mapa_secciones[clave_actual] = []
                print(f"│    [{clave_actual}] {a['seccion']}")
                ultima_seccion = a["seccion"]
            indexados.append(a)
            idx = len(indexados)
            mapa_secciones[clave_actual].append(idx)
            print(f"│      {idx:>2}. {a['nombre']}")
    imprimir_pie()
    return indexados, mapa_secciones


def interpretar_seleccion(
    texto: str, max_idx: int, mapa_secciones: dict[str, list[int]]
) -> tuple[list[int], list[str]]:
    elegidos: list[int] = []
    vistos: set[int] = set()
    errores: list[str] = []
    claves = list(mapa_secciones.keys())
    pos = {k: i for i, k in enumerate(claves)}

    for parte in texto.strip().split():
        minusc = parte.lower()
        if minusc in mapa_secciones:
            for n in mapa_secciones[minusc]:
                if n not in vistos:
                    elegidos.append(n)
                    vistos.add(n)
            continue
        if "-" in parte:
            limites = parte.split("-", 1)
            izq, der = limites[0].strip().lower(), limites[1].strip().lower()
            if len(limites) == 2 and izq.isdigit() and der.isdigit():
                inicio, fin = sorted((int(izq), int(der)))
                if inicio < 1 or fin > max_idx:
                    errores.append(f"'{parte}' fuera de rango (1-{max_idx})")
                for n in range(max(1, inicio), min(max_idx, fin) + 1):
                    if n not in vistos:
                        elegidos.append(n)
                        vistos.add(n)
            elif len(limites) == 2 and izq.isalpha() and der.isalpha():
                if izq in pos and der in pos:
                    s_ini, s_fin = sorted((pos[izq], pos[der]))
                    for k in claves[s_ini : s_fin + 1]:
                        for n in mapa_secciones[k]:
                            if n not in vistos:
                                elegidos.append(n)
                                vistos.add(n)
                else:
                    rango = f"{claves[0]}-{claves[-1]}" if claves else "ninguno"
                    errores.append(f"'{parte}' fuera de rango ({rango})")
            else:
                errores.append(f"'{parte}' rango inválido")
        elif parte.isdigit():
            n = int(parte)
            if 1 <= n <= max_idx:
                if n not in vistos:
                    elegidos.append(n)
                    vistos.add(n)
            else:
                errores.append(f"'{parte}' fuera de rango (1-{max_idx})")
        else:
            errores.append(f"'{parte}' no reconocido")

    return elegidos, errores


def pedir_seleccion_archivos(
    max_idx: int, mapa_secciones: dict[str, list[int]]
) -> list[int] | object:
    while True:
        crudo = pedir_entrada(
            "  > Elegir (1 2, 1-3, a, a-c), Enter = TODO, atras, cursos, salir: ",
            permitir_atras=True,
        )
        if crudo is ATRAS:
            return ATRAS
        if crudo == "":
            return list(range(1, max_idx + 1))
        elegidos, errores = interpretar_seleccion(crudo, max_idx, mapa_secciones)
        for err in errores:
            print(f"  ! Ignorado: {err}")
        if elegidos:
            return elegidos
        print("  ! Selección inválida. Usa números, rangos, letras de sección, Enter, 'atras', 'cursos' o 'salir'.")


def seleccionar_carpeta_destino(dir_inicio: Path) -> Path | object:
    """
    Navegador interactivo estilo cd / mkdir / cd ..
    Inicia en la carpeta donde se ejecutó el programa y permite 'cd ..' / 'cd..'
    hasta la raíz del sistema. NO crea carpetas hasta que se descarguen archivos.
    """
    actual = dir_inicio.resolve()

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

        imprimir_encabezado("Carpeta de destino")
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
        print("│")
        print("│  índice = abrir carpeta  | nombre = crear/entrar")
        print("│  cd ..  = carpeta padre  | Enter  = guardar aquí")
        print("│  atras  = archivos       | cursos = cursos | salir = terminar")
        imprimir_pie()

        crudo = pedir_entrada("  > Destino: ", permitir_atras=True)
        if crudo is ATRAS:
            return ATRAS
        if crudo.lower() in ("cd ..", "cd.."):
            padre = actual.parent
            if padre == actual:
                print("  ! Ya estás en la raíz del sistema.")
            else:
                actual = padre
            continue
        if crudo == "":
            return actual
        if crudo.isdigit():
            idx = int(crudo)
            if 1 <= idx <= len(subcarpetas):
                actual = subcarpetas[idx - 1]
                continue
            print(f"  ! Escribe 1-{len(subcarpetas)}, un nombre, 'cd ..', Enter, 'atras' o 'salir'.")
            continue

        rel = limpiar_ruta_relativa(crudo)
        if str(rel) == ".":
            print("  ! Escribe un nombre de carpeta válido.")
            continue
        objetivo = actual / rel
        if objetivo.exists() and objetivo.is_file():
            print(f"  ! '{objetivo.name}' es un archivo. Elige otro nombre.")
            continue
        actual = objetivo


def extraer_filas_pestanas_curso(texto_html: str, url_curso: str) -> list[list[dict]]:
    """
    Detecta filas de pestañas de Moodle formato 'onetopic' (pestañas, subpestañas, etc.).
    Se limita al contenido principal del curso para ignorar pestañas del panel de
    mensajería ('Contactos', 'Peticiones', etc.).
    """
    sopa = BeautifulSoup(texto_html, "html.parser")
    qs_curso = parse_qs(urlparse(url_curso).query)
    id_curso = qs_curso.get("id", [""])[0]
    if not id_curso:
        return []

    alcance = sopa.select_one("#region-main, main, .course-content") or sopa
    filas: list[list[dict]] = []
    firmas_vistas: set[tuple[str, ...]] = set()

    for lista_tabs in alcance.select("ul.nav-tabs, div.onetopic-tabs ul, [role='tablist']"):
        if lista_tabs.find_parent(attrs={"data-region": "message-drawer"}) or lista_tabs.find_parent(
            class_=lambda c: c and bool(
                {"message-drawer", "popover-region", "navbar"} & set(c if isinstance(c, list) else c.split())
            )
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
            href_limpio = urlunparse(analizada._replace(fragment=""))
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
            elementos.append({"titulo": titulo, "url": href_limpio, "activa": es_activa})

        if len(elementos) >= 2:
            firma = tuple(el["url"] for el in elementos)
            if firma not in firmas_vistas:
                firmas_vistas.add(firma)
                filas.append(elementos)

    return filas


def pagina_tiene_descargables(texto_html: str) -> bool:
    """Devuelve True si el HTML contiene al menos un recurso o Página descargable."""
    sopa = BeautifulSoup(texto_html, "html.parser")
    alcance = sopa.select_one("#region-main, main, .course-content") or sopa
    return bool(
        alcance.select_one(
            'a[href*="/mod/resource/view.php"], '
            'a[href*="/pluginfile.php/"], '
            'a[href*="/mod/folder/view.php"], '
            'a[href*="/mod/page/view.php"]'
        )
    )


def seleccionar_pestana_curso(
    sesion: requests.Session,
    curso: dict,
    pila_inicial: list[tuple[str, str, int]] | None = None,
    cache_paginas: dict[str, str] | None = None,
    cache_visibles: dict[tuple[str, int], list[dict]] | None = None,
) -> tuple[str, list[tuple[str, str, int]] | None] | object:
    """
    Si un curso usa pestañas anidadas (formato onetopic), permite navegarlas
    como carpetas (índice / cd .. / Enter / atras / salir).
    - Oculta pestañas hoja vacías (sin subpestañas ni archivos descargables).
    - Impide usar Enter cuando la pestaña actual aún tiene subpestañas.
    Devuelve (url_elegida, pila) en cursos con pestañas, (curso['url'], None)
    en cursos normales, o ATRAS para volver a la selección de cursos.
    """
    if cache_paginas is None:
        cache_paginas = {}
    if cache_visibles is None:
        cache_visibles = {}

    def obtener_html(url: str) -> str:
        if url not in cache_paginas:
            r = sesion.get(url, timeout=25)
            if "/login/" in r.url:
                raise SystemExit("  ✗ La sesión expiró. Vuelve a ejecutar el programa.")
            cache_paginas[url] = r.text
        return cache_paginas[url]

    def obtener_pestanas_visibles(url_actual: str, nivel: int) -> list[dict]:
        clave = (url_actual, nivel)
        if clave in cache_visibles:
            return cache_visibles[clave]
        html = obtener_html(url_actual)
        filas = extraer_filas_pestanas_curso(html, url_actual)
        fila_cruda = filas[nivel] if nivel < len(filas) else []
        visibles: list[dict] = []
        for tab in fila_cruda:
            html_tab = obtener_html(tab["url"])
            sub_filas = extraer_filas_pestanas_curso(html_tab, tab["url"])
            if len(sub_filas) > nivel + 1 or pagina_tiene_descargables(html_tab):
                visibles.append(tab)
        cache_visibles[clave] = visibles
        return visibles

    html_raiz = obtener_html(curso["url"])
    filas_raiz = extraer_filas_pestanas_curso(html_raiz, curso["url"])
    if not filas_raiz:
        return curso["url"], None

    pila: list[tuple[str, str, int]] = (
        list(pila_inicial) if pila_inicial else [(curso["nombre"], curso["url"], 0)]
    )

    while True:
        _, url_actual, nivel = pila[-1]
        fila_activa = obtener_pestanas_visibles(url_actual, nivel)
        ruta_visible = " / ".join(nombre for nombre, _, _ in pila)

        imprimir_encabezado("Secciones del curso (pestañas)")
        print(f"│  Actual: {ruta_visible}")
        print("│")
        if fila_activa:
            for i, tab in enumerate(fila_activa, start=1):
                marca = " *" if tab["activa"] else ""
                print(f"│  [{i}] {tab['titulo']}/{marca}")
            print("│")
            print("│  índice = abrir pestaña   | cd .. = pestaña padre")
            print("│  cursos = cursos          | salir = terminar")
        else:
            print("│  (no hay subpestañas aquí)")
            print("│")
            print("│  Enter  = cargar archivos | cd .. = pestaña padre")
            print("│  cursos = cursos          | salir = terminar")
        imprimir_pie()

        crudo = pedir_entrada("  > Sección: ")
        if crudo.lower() in ("cd ..", "cd.."):
            if len(pila) > 1:
                pila.pop()
            else:
                print("  ! Ya estás en el nivel superior del curso.")
            continue
        if crudo == "":
            if fila_activa:
                print("  ! Esta sección tiene subpestañas. Abre una primero para cargar sus archivos.")
                continue
            return url_actual, pila
        if crudo.isdigit():
            idx = int(crudo)
            if 1 <= idx <= len(fila_activa):
                elegida = fila_activa[idx - 1]
                pila.append((elegida["titulo"], elegida["url"], nivel + 1))
                continue
            print(f"  ! Escribe 1-{len(fila_activa)}, 'cd ..', 'cursos' o 'salir'.")
            continue
        print("  ! Entrada inválida. Escribe un número, 'cd ..', 'cursos' o 'salir'.")


def menu_siguiente_paso() -> str | object:
    imprimir_encabezado("Siguiente paso")
    print("│  [1] Elegir otro modo de carga")
    print("│  [2] Elegir otro curso")
    imprimir_pie()

    while True:
        opcion = pedir_entrada("  > Opción (1-2, atras, cursos, salir): ", permitir_atras=True)
        if opcion is ATRAS:
            return ATRAS
        if opcion in ("1", "2"):
            return opcion
        print("  ! Escribe 1, 2, 'atras' o 'salir'.")


# ── Bucle principal ───────────────────────────────────────────────────────────

def principal() -> None:
    try:
        sesion, sesskey = crear_sesion()
        cursos = obtener_cursos_actuales(sesion, sesskey)
        if not cursos:
            print("  ✗ No se encontraron cursos.")
            return

        while True:
            curso = seleccionar_curso(cursos)
            pila_tabs: list[tuple[str, str, int]] | None = None
            cache_paginas_tabs: dict[str, str] = {}
            cache_visibles_tabs: dict[tuple[str, int], list[dict]] = {}
            cache_modos: dict[tuple[str, int | None, bool], list[dict]] = {}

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
                    url_curso_objetivo, pila_tabs = res_tab

                    ultimo_modo: tuple[int | None, bool, bool] | None = None
                    reutilizar_modo = False
                    volver_a_cursos = False

                    while True:
                        if reutilizar_modo and ultimo_modo is not None:
                            ultimas_n, resolver_meta, _ = ultimo_modo
                            autodescargar = False
                            reutilizar_modo = False
                        else:
                            modo = seleccionar_modo_carga()
                            if modo is ATRAS:
                                if pila_tabs is None:
                                    volver_a_cursos = True
                                break
                            ultimo_modo = modo
                            ultimas_n, resolver_meta, autodescargar = modo

                        clave_modo = (url_curso_objetivo, ultimas_n, resolver_meta)
                        if clave_modo not in cache_modos:
                            print(f"\n  ↻ Escaneando '{curso['nombre']}'...")
                            cache_modos[clave_modo] = obtener_archivos_curso(
                                sesion,
                                url_curso_objetivo,
                                ultimas_n_secciones=ultimas_n,
                                resolver_metadatos=resolver_meta,
                            )
                        else:
                            print("\n  ✓ Usando lista en caché.")

                        mostrados = cache_modos[clave_modo]
                        if not mostrados:
                            print("  ! No se encontraron archivos descargables.")
                            continue

                        if autodescargar:
                            if ultimas_n == 1:
                                titulo_sec = mostrados[-1]["seccion"]
                                imprimir_encabezado(f"Última sección: {titulo_sec} ({len(mostrados)} archivo(s))")
                                indexados = sorted(mostrados, key=lambda x: x["nombre"].lower())
                                for idx, a in enumerate(indexados, start=1):
                                    print(f"│  {idx:>2}. {a['nombre']}")
                                imprimir_pie()
                            else:
                                indexados, _ = mostrar_archivos_agrupados(mostrados)
                            elegidos = list(range(1, len(indexados) + 1))
                        else:
                            indexados, mapa_secciones = mostrar_archivos_agrupados(mostrados)
                            elegidos = pedir_seleccion_archivos(len(indexados), mapa_secciones)
                            if elegidos is ATRAS:
                                continue

                        dir_destino = seleccionar_carpeta_destino(DIR_TRABAJO)
                        if dir_destino is ATRAS:
                            if not autodescargar:
                                reutilizar_modo = True
                            continue

                        print(f"\n  ↻ Procesando {len(elegidos)} archivo(s) → '{dir_destino}'\n")
                        ok = 0
                        omitidos = 0
                        fallos = 0

                        for n in elegidos:
                            item = indexados[n - 1]
                            url_orig = item["url"]
                            nombre = item["nombre"]
                            url_descarga = url_orig

                            if not item.get("resuelto", True):
                                nombre, _, url_descarga, es_real = resolver_metadatos_recurso(
                                    sesion, url_orig, nombre
                                )
                                if not es_real:
                                    print(f"  - OMITIDO {item['nombre']} (no es un archivo descargable)")
                                    omitidos += 1
                                    continue

                            objetivo = dir_destino / nombre
                            if objetivo.exists():
                                print(f"  - OMITIDO {nombre} (ya existe)")
                                omitidos += 1
                                continue

                            try:
                                guardado = descargar_archivo(sesion, url_descarga, objetivo)
                                kb = guardado.stat().st_size / 1024.0
                                print(f"  ✓ OK      {guardado.name} ({kb:.1f} KB)")
                                ok += 1
                            except Exception as e:
                                print(f"  ✗ FALLO   {nombre}: {e}")
                                fallos += 1

                        print(f"\n  Resumen: {ok} descargado(s), {omitidos} omitido(s), {fallos} fallido(s).")

                        accion = menu_siguiente_paso()
                        if accion is ATRAS:
                            reutilizar_modo = True
                        elif accion == "1":
                            continue
                        elif accion == "2":
                            volver_a_cursos = True
                            break

                    if volver_a_cursos:
                        break
            except IrACursos:
                continue
    except (KeyboardInterrupt, EOFError):
        print("\n\n  Interrumpido. ¡Hasta luego!")


if __name__ == "__main__":
    principal()
