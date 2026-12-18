import time
import urllib.parse
import webbrowser
import xml.etree.ElementTree as ET
import pyperclip
import requests
import trafilatura
import uiautomation as auto
from bs4 import BeautifulSoup
import acciones

# Lista de sitios con múltiples formas en que el micrófono suele transcribirlos
SITIOS_CONOCIDOS = [
    {
        "claves": ["las ultimas noticias", "ultimas noticias", "lun"],
        "nombre": "Las Últimas Noticias",
        "url": "https://www.lun.com",
        "rss": "https://news.google.com/rss?hl=es-419&gl=CL&ceid=CL:es-419"
    },
    {
        "claves": ["biobio", "bio bio", "bio-bio", "radio biobio", "radio bio bio"],
        "nombre": "BioBioChile",
        "url": "https://www.biobiochile.cl",
        "rss": "https://news.google.com/rss/search?q=site:biobiochile.cl&hl=es-419&gl=CL&ceid=CL:es-419"
    },
    {
        "claves": ["emol", "el mercurio"],
        "nombre": "Emol",
        "url": "https://www.emol.com",
        "rss": "https://news.google.com/rss/search?q=site:emol.com&hl=es-419&gl=CL&ceid=CL:es-419"
    },
    {
        "claves": ["la tercera", "tercera"],
        "nombre": "La Tercera",
        "url": "https://www.latercera.com",
        "rss": "https://news.google.com/rss/search?q=site:latercera.com&hl=es-419&gl=CL&ceid=CL:es-419"
    },
    {
        "claves": ["cooperativa", "radio cooperativa"],
        "nombre": "Cooperativa",
        "url": "https://www.cooperativa.cl",
        "rss": "https://news.google.com/rss/search?q=site:cooperativa.cl&hl=es-419&gl=CL&ceid=CL:es-419"
    }
]

sitio_actual = None
ultimas_noticias_lista = []

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "es-CL,es;q=0.9"
}

def detectar_sitio(texto):
    """Busca si el comando menciona alguno de los diarios conocidos."""
    for info in SITIOS_CONOCIDOS:
        for clave in info["claves"]:
            if clave in texto:
                return info
    return None

def abrir_sitio_o_busqueda(consulta):
    """Abre el diario directamente o busca en Google si no es un sitio conocido."""
    global sitio_actual
    acciones.detener_voz()

    sitio = detectar_sitio(consulta)
    if sitio:
        sitio_actual = sitio
        webbrowser.open(sitio["url"])
        acciones.hablar(f"Abriendo {sitio['nombre']}. Di: leer las noticias, o qué hay en pantalla.")
        return

    termino = consulta
    prefijos = [
        "abre el navegador y pon", "abrir navegador y poner",
        "entra a", "entrar a", "abre la pagina", "abrir pagina",
        "abre", "abrir", "buscar en internet", "busca en internet",
        "buscar en google", "navegador", "pon"
    ]
    for p in prefijos:
        termino = termino.replace(p, " ")
    termino = " ".join(termino.split())

    if termino:
        url_busqueda = f"https://www.google.com/search?q={urllib.parse.quote(termino)}"
        sitio_actual = {"nombre": f"Búsqueda en Google de {termino}", "url": url_busqueda, "rss": None}
        webbrowser.open(url_busqueda)
        acciones.hablar(f"Buscando {termino} en Google.")
    else:
        sitio_actual = {"nombre": "Google", "url": "https://www.google.com", "rss": None}
        webbrowser.open("https://www.google.com")
        acciones.hablar("Navegador abierto en Google.")

def _extraer_desde_rss(url_rss):
    """Obtiene titulares, enlaces y resúmenes limpios desde RSS."""
    titulares = []
    resp = requests.get(url_rss, headers=HEADERS, timeout=8)
    resp.raise_for_status()
    raiz = ET.fromstring(resp.content)
    for item in raiz.findall(".//item")[:8]:
        titulo = (item.findtext("title") or "").strip()
        enlace = (item.findtext("link") or "").strip()
        desc_html = (item.findtext("description") or "").strip()
        resumen = " ".join(BeautifulSoup(desc_html, "html.parser").get_text().split()) if desc_html else ""
        if titulo:
            titulares.append((titulo, enlace, resumen))
    return titulares

def _extraer_desde_html(url_base):
    """Extrae titulares h1/h2/h3 directamente del HTML usando bytes UTF-8 reales."""
    titulares = []
    resp = requests.get(url_base, headers=HEADERS, timeout=8)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.content, "html.parser")

    vistos = set()
    for etiqueta in soup.find_all(["h1", "h2", "h3"]):
        texto = " ".join(etiqueta.get_text().split())
        if len(texto) > 25 and texto not in vistos:
            vistos.add(texto)
            enlace_tag = etiqueta.find("a") or etiqueta.find_parent("a")
            href = enlace_tag.get("href", "") if enlace_tag else ""
            if href.startswith("/"):
                href = url_base.rstrip("/") + href
            titulares.append((texto, href, ""))
        if len(titulares) >= 8:
            break
    return titulares

def leer_noticias_actuales():
    """Lee en voz alta los titulares del diario actual (HTML o respaldo RSS)."""
    global ultimas_noticias_lista

    if not sitio_actual:
        abrir_sitio_o_busqueda("bio bio")

    nombre = sitio_actual["nombre"]
    acciones.hablar(f"Buscando titulares en {nombre}...")
    titulares = []

    es_lun = "lun.com" in sitio_actual.get("url", "")

    if not es_lun:
        try:
            titulares = _extraer_desde_html(sitio_actual["url"])
        except Exception as e:
            print(f"Aviso HTML: {e}")

    if len(titulares) < 3 and sitio_actual.get("rss"):
        try:
            titulares = _extraer_desde_rss(sitio_actual["rss"])
        except Exception as e:
            print(f"Aviso RSS: {e}")

    if not titulares:
        acciones.hablar(f"No pude obtener los titulares de {nombre} en este momento. Verifica tu conexión a internet.")
        return

    ultimas_noticias_lista = titulares
    partes = [f"Noticia {i}: {item[0]}" for i, item in enumerate(titulares, start=1)]
    nota_lun = " Como Las Últimas Noticias publica imágenes, te leo los titulares destacados de Chile. " if es_lun else " "
    mensaje = f"Titulares disponibles.{nota_lun}" + ". ".join(partes) + ". Di: leer noticia número uno, o pausa."
    acciones.hablar(mensaje, esperar=False)

def describir_pantalla_web():
    """Explica qué hay en el navegador cuando el usuario pregunta 'qué hay en pantalla'."""
    if sitio_actual and sitio_actual.get("rss"):
        leer_noticias_actuales()
    elif sitio_actual:
        acciones.hablar(f"Tienes abierto el navegador en {sitio_actual['nombre']}.")
    else:
        acciones.leer_ventana_activa()

def _extraer_cuerpo_limpio_url(url):
    """Intenta extraer únicamente el cuerpo periodístico limpio desde la URL en UTF-8."""
    if "news.google.com" in url:
        return ""

    try:
        resp = requests.get(url, headers=HEADERS, timeout=8, allow_redirects=True)
        resp.raise_for_status()
        html_bytes = resp.content

        texto = trafilatura.extract(
            html_bytes,
            include_comments=False,
            include_tables=False,
            no_fallback=False
        )
        if texto and len(texto.strip()) > 180:
            return " ".join(texto.split())

        soup = BeautifulSoup(html_bytes, "html.parser")
        for basura in soup(["nav", "header", "footer", "aside", "script", "style", "form"]):
            basura.decompose()

        contenedor = soup.find("article") or soup.find("main") or soup
        parrafos = []
        for p in contenedor.find_all("p"):
            linea = " ".join(p.get_text().split())
            if len(linea) > 80 and any(linea.endswith(c) for c in [".", '"', "”", "!", "?"]):
                parrafos.append(linea)

        return " ".join(parrafos[:10])
    except Exception as e:
        print(f"Aviso extracción URL: {e}")
        return ""

def _leer_texto_pestana_abierta(titulo_noticia):
    """Respaldo: toma el texto real renderizado en el navegador y recorta desde el titular."""
    portapapeles_previo = ""
    try:
        portapapeles_previo = pyperclip.paste()
    except Exception:
        pass

    try:
        time.sleep(3.5)
        pyperclip.copy("")
        auto.SendKeys('{Ctrl}a')
        time.sleep(0.25)
        auto.SendKeys('{Ctrl}c')
        time.sleep(0.35)
        auto.SendKeys('{Right}')

        texto_pagina = pyperclip.paste() or ""
        if not texto_pagina.strip():
            return ""

        titulo_base = titulo_noticia.split(" - ")[0].strip()
        clave_busqueda = titulo_base[:35].lower()

        lineas_crudas = [l.strip() for l in texto_pagina.splitlines() if l.strip()]
        parrafos_utiles = []
        encontro_inicio = False

        for linea in lineas_crudas:
            if not encontro_inicio:
                if clave_busqueda and clave_busqueda in linea.lower():
                    encontro_inicio = True
                continue

            if len(linea) > 75 and any(c in linea for c in [".", ",", ";"]):
                parrafos_utiles.append(linea)
            if len(parrafos_utiles) >= 10:
                break

        if not parrafos_utiles:
            for linea in lineas_crudas:
                if len(linea) > 110 and "." in linea:
                    parrafos_utiles.append(linea)
                if len(parrafos_utiles) >= 8:
                    break

        return " ".join(parrafos_utiles)
    except Exception as e:
        print(f"Aviso lectura de pestaña: {e}")
        return ""
    finally:
        try:
            pyperclip.copy(portapapeles_previo)
        except Exception:
            pass

def leer_detalle_noticia(indice):
    """Abre la noticia en el navegador y lee el desarrollo limpio del artículo."""
    acciones.detener_voz()

    if not ultimas_noticias_lista:
        acciones.hablar("Primero pídeme leer las noticias para tener la lista de titulares.")
        return

    if not (1 <= indice <= len(ultimas_noticias_lista)):
        acciones.hablar(f"Solo tengo {len(ultimas_noticias_lista)} noticias en la lista. Elige un número entre 1 y {len(ultimas_noticias_lista)}.")
        return

    item = ultimas_noticias_lista[indice - 1]
    titulo = item[0]
    url = item[1] if len(item) > 1 else ""
    resumen_rss = item[2] if len(item) > 2 else ""

    if not url or not url.startswith("http"):
        acciones.hablar(f"Noticia {indice}: {titulo}. {resumen_rss}".strip(), esperar=False)
        return

    acciones.hablar(f"Abriendo noticia {indice}, cargando el artículo...")
    webbrowser.open(url)

    cuerpo = _extraer_cuerpo_limpio_url(url)

    if len(cuerpo) < 180:
        cuerpo = _leer_texto_pestana_abierta(titulo)

    if cuerpo:
        acciones.hablar(f"{titulo}. {cuerpo[:2500]}", esperar=False)
    elif resumen_rss and resumen_rss.lower() != titulo.lower():
        acciones.hablar(f"{titulo}. {resumen_rss}", esperar=False)
    else:
        acciones.hablar(f"Abrí la noticia {titulo}, pero esta página no contiene párrafos de texto legibles.", esperar=False)