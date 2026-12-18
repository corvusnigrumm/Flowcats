# -*- coding: utf-8 -*-
"""
automatizacion_santamaria.py
====================
Extrae UN articulo reciente por categoria de https://www.eltiempo.com/ y 
https://www.portafolio.co/ y los exporta a libros Excel separados:
    - El Tiempo.xlsx
    - Portafolio.xlsx

Caracteristicas:
    - Titulo corto inteligente (max 2 palabras con sentido coherente)
    - Casilla de verificacion que resalta la fila en verde (solo admite ✔)
    - Diseño en fuente Century Gothic con encabezados de fondo negro.
    - Filtro de noticias exclusivas para suscriptores (solo El Tiempo)
    - Categorias agrupadas para Portafolio (5 grupos)
    - Columna de resumen corto al final

Dependencias:
    pip install requests openpyxl lxml

Uso:
    python automatizacion_santamaria.py
"""

import sys
import io
import re
import os
import json
import threading
import time
import urllib.parse
import unicodedata
from datetime import datetime, timezone, timedelta
from email.utils import parsedate_to_datetime
import shutil
from copy import copy
from concurrent.futures import ThreadPoolExecutor, as_completed

# Zona horaria oficial de Colombia (UTC-5)
COLOMBIA_TZ = timezone(timedelta(hours=-5))

from typing import Dict, TypedDict

import requests  # type: ignore
import openpyxl  # type: ignore
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side  # type: ignore
from openpyxl.formatting.rule import FormulaRule  # type: ignore
from openpyxl.utils import get_column_letter  # type: ignore
from openpyxl.worksheet.datavalidation import DataValidation  # type: ignore

try:
    from lxml import etree as ET  # type: ignore
except ImportError:
    import xml.etree.ElementTree as ET

try:
    from bs4 import BeautifulSoup
except ImportError:
    BeautifulSoup = None

# ─────────────────────────────────────────────
# FEEDS RSS Y CONFIGURACION DE SITIOS
# ─────────────────────────────────────────────

class SiteConfig(TypedDict):
    output_file: str
    url_base: str
    feeds: Dict[str, str]
    # feeds_grouped es alternativo: Dict[str, list[str]] para categorias agrupadas

# Definición de los dos diarios a extraer
SITES: Dict[str, SiteConfig] = {
    "El Tiempo": {
        "output_file": "El Tiempo.xlsx",
        "url_base": "eltiempo.com",
        "feeds": {
            "Bogota":   "https://www.eltiempo.com/rss/bogota.xml",
            "Colombia": "https://www.eltiempo.com/rss/colombia.xml",
            "Mundo":    "https://www.eltiempo.com/rss/mundo.xml",
            "Economia": "https://www.eltiempo.com/rss/economia.xml",
            "Deportes": "https://www.eltiempo.com/rss/deportes.xml",
            "Politica": "https://www.eltiempo.com/rss/politica.xml",
            "Cultura":  "https://www.eltiempo.com/rss/cultura.xml",
            "Vida":     "https://www.eltiempo.com/rss/vida.xml",
            "Justicia": "https://www.eltiempo.com/rss/justicia.xml",
            "Salud":    "https://www.eltiempo.com/rss/salud.xml",
        }
    },
}

TREND_KEYWORDS = {
    "crisis", "reforma", "elecciones", "inflacion", "dolar", "subsidio", "impuestos",
    "pension", "salario", "empleo", "desempleo", "salud", "seguridad", "justicia",
    "guerra", "arancel", "precio", "precios", "petroleo", "tecnologia",
    "inteligencia artificial", "ia", "seleccion", "futbol", "escandalo", "historico",
    "record", "viral", "denuncia",
}

SEO_KEYWORDS = {
    "como", "que", "por que", "claves", "guia", "paso a paso", "explicamos",
    "esto significa", "fechas", "requisitos", "quienes", "cuando", "precio",
    "precios", "ranking",
}

CATEGORY_POTENTIAL = {
    "Colombia": 12,
    "Politica": 12,
    "Economia": 11,
    "Salud": 11,
    "Bogota": 9,
    "Mundo": 8,
    "Justicia": 8,
    "Vida": 7,
    "Deportes": 7,
    "Cultura": 5,
}

# Portafolio usa feeds agrupados: cada categoria muestra una sola etiqueta 
# pero recoge articulos de multiples feeds RSS.
PORTAFOLIO_CONFIG = {
    "output_file": "Portafolio.xlsx",
    "url_base": "portafolio.co",
    "feeds_grouped": {
        "Economía, indicadores": [
            "https://www.portafolio.co/rss/economia.xml",
            "https://www.portafolio.co/rss/indicadores-economicos.xml",
        ],
        "Tendencias": [
            "https://www.portafolio.co/rss/tendencias.xml",
        ],
        "Internacional, emprendimiento, tecno": [
            "https://www.portafolio.co/rss/internacional.xml",
            "https://www.portafolio.co/rss/negocios/emprendimiento.xml",
            "https://www.portafolio.co/rss/innovacion.xml",
        ],
        "Energía, sostenibilidad": [
            "https://www.portafolio.co/rss/energia.xml",
            "https://www.portafolio.co/rss/sostenibilidad.xml",
        ],
        "Negocios, mis finanzas": [
            "https://www.portafolio.co/rss/negocios.xml",
            "https://www.portafolio.co/rss/mis-finanzas.xml",
        ],
    }
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html, application/xhtml+xml, application/rss+xml, application/xml, text/xml, */*",
    "Accept-Language": "es-CO,es;q=0.9,en;q=0.8",
}

GEMINI_API_URL = "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent"
GEMINI_TIMEOUT = 25

# Color de texto por categorias (se comparten algunas, otras usan general)
CATEGORY_COLORS = {
    # El Tiempo
    "Opinion":    "4E342E",
    "Politica":   "B71C1C",
    "Economia":   "0D47A1",
    "Deportes":   "1B5E20",
    "Mundo":      "4A148C",
    "Bogota":     "E65100",
    "Colombia":   "006064",
    "Cultura":    "00695C",
    "Vida":       "33691E",
    "Justicia":   "37474F",
    "Salud":      "880E4F",
    # Portafolio (categorias agrupadas)
    "Economía, indicadores":              "0D47A1",
    "Tendencias":                          "00838F",
    "Internacional, emprendimiento, tecno": "4A148C",
    "Energía, sostenibilidad":             "D84315",
    "Negocios, mis finanzas":              "1565C0",
    # General
    "General":    "424242",
}

PREFIX_NOISE = [
    r"^en vivo\s*[:\-\—\–]",
    r"^en directo\s*[:\-\—\–]",
    r"^video\s*[:\-\—\–]",
    r"^fotos\s*[:\-\—\–]",
    r"^en fotos\s*[:\-\—\–]",
    r"^galería\s*[:\-\—\–]",
    r"^atención\s*[:\-\—\–]",
    r"^urgente\s*[:\-\—\–]",
    r"^análisis\s*[:\-\—\–]",
    r"^opinión\s*[:\-\—\–]",
    r"^ojo\s*[:\-\—\–]",
    r"^minuto a minuto\s*[:\-\—\–]",
    r"^lo último\s*[:\-\—\–]",
]

HANGING_WORDS = {
    "de", "del", "en", "para", "con", "por", "y", "e", "o", "u", "a", "al",
    "tras", "el", "la", "los", "las", "un", "una", "unos", "unas", "su", "sus",
    "sin", "sobre", "entre", "hacia", "hasta", "desde", "ante", "bajo", "contra",
    "que", "se", "es", "como", "mas", "más", "pero", "sino", "este", "esta",
    "estos", "estas", "ese", "esa", "esos", "esas", "us", "usd", "durante",
    "según", "segun", "incluyendo", "solo", "sólo", "cada", "aunque", "porque",
    "cuando", "donde", "mientras", "tan", "muy"
}

STOP_WORDS = {
    "de", "del", "en", "para", "con", "por", "y", "e", "o", "u", "a", "al",
    "tras", "el", "la", "los", "las", "un", "una", "unos", "unas", "su", "sus",
    "sin", "sobre", "entre", "hacia", "hasta", "desde", "ante", "bajo", "contra",
    "que", "se", "es", "como", "mas", "más", "pero", "sino", "este", "esta",
    "estos", "estas", "ese", "esa", "esos", "esas", "durante", "según", "segun",
    "solo", "sólo", "cada", "aunque", "porque", "cuando", "donde", "mientras", "tan", "muy"
}

# ─────────────────────────────────────────────
# UTILIDADES Y PROCESAMIENTO
# ─────────────────────────────────────────────

def clean_and_format_title(raw_title: str, max_words: int = 5) -> str:
    """
    Formatea el titular periodístico para Flowcards cuando no hay IA:
    - Conserva las palabras clave y conectores indispensables para mantener la coherencia y sentido (máx max_words palabras).
    - Evita cortar palabras a la mitad o dejar frases incomprensibles.
    """
    if not raw_title or not str(raw_title).strip():
        return "Sin título"
    
    text = str(raw_title).strip()
    
    # 1. Quitar prefijos periodísticos comunes
    for pattern in PREFIX_NOISE:
        text = re.sub(pattern, "", text, flags=re.IGNORECASE).strip()
        
    # 2. Quitar citas/autorías al final
    text = re.sub(r':\s*[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+){1,3}\s*$', '', text)
    text = re.sub(r',\s*según\s+.*$', '', text, flags=re.IGNORECASE)
    
    # 3. Limpiar signos extraños
    text = re.sub(r'[^\w\sÁÉÍÓÚáéíóúñÑüÜ.,;:\-]', ' ', text)
    
    words = [w.strip() for w in text.split() if w.strip()]
    if not words:
        return "Sin título"
        
    selected = words[:max_words]
    # Quitar conectores que queden colgando al final si la frase se recorta
    while selected and selected[-1].lower() in HANGING_WORDS and len(selected) > 2:
        selected.pop()
        
    res = " ".join(selected)
    if res:
        res = res[0].upper() + res[1:]
    return res

def shorten_title_smart(title: str, max_words: int = 10) -> str:
    """Función de compatibilidad que llama a clean_and_format_title."""
    return clean_and_format_title(title, max_words=max_words)

def parse_pubdate(pubdate_str: str):
    """Parsea fechas de feeds o metadatos y las normaliza rigurosamente
    a la zona horaria oficial de Colombia (UTC-5, formato YYYY-MM-DD y 12 horas)."""
    if not pubdate_str:
        dt = datetime.now(COLOMBIA_TZ)
        hora_12 = dt.strftime("%I:%M %p").lstrip("0")
        return dt.strftime("%Y-%m-%d"), hora_12, dt.timestamp()
    
    clean_str = str(pubdate_str).strip()

    # Si viene con 'Actualizado: ...', tomar solo la fecha de publicación inicial
    if "actualizado" in clean_str.lower():
        clean_str = re.split(r'actualizado', clean_str, flags=re.IGNORECASE)[0].strip()

    # Extraer si viene pegado a texto (ej: ISO dentro de una frase)
    m_iso = re.search(r'(\d{4}-\d{2}-\d{2}[T\s]\d{2}:\d{2}(?::\d{2})?(?:[Zz]|[\+\-]\d{2}:?\d{2})?)', clean_str)
    if m_iso:
        clean_str = m_iso.group(1)

    dt = None

    # 1. Intentar formato ISO 8601 (el más común en El Tiempo y Portafolio)
    try:
        iso_str = clean_str.replace("Z", "+00:00")
        iso_str = re.sub(r'([\+\-]\d{2})(\d{2})$', r'\1:\2', iso_str)
        dt = datetime.fromisoformat(iso_str)
    except Exception:
        pass

    # 2. Intentar formato RFC 2822 (formato estándar de feeds RSS clásicos)
    if dt is None:
        try:
            dt = parsedate_to_datetime(clean_str)
        except Exception:
            pass

    # 3. Formato fecha punto dd.mm.yyyy HH:MM (texto HTML en El Tiempo y Portafolio)
    if dt is None:
        m_co = re.search(r'(\d{1,2})[\./\-](\d{1,2})[\./\-](\d{4})\s+(\d{1,2}):(\d{2})(?::(\d{2}))?', clean_str)
        if m_co:
            day, month, year, hour, minute = int(m_co.group(1)), int(m_co.group(2)), int(m_co.group(3)), int(m_co.group(4)), int(m_co.group(5))
            second = int(m_co.group(6)) if m_co.group(6) else 0
            dt = datetime(year, month, day, hour, minute, second, tzinfo=COLOMBIA_TZ)

    # 4. Formatos alternativos comunes en medios
    if dt is None:
        for fmt in (
            "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S",
            "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
            "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M",
            "%Y-%m-%d"
        ):
            try:
                dt = datetime.strptime(clean_str, fmt)
                break
            except Exception:
                pass

    if dt is None:
        print(f"   [!] Advertencia: No se pudo parsear fecha '{pubdate_str}', usando hora oficial actual.")
        dt = datetime.now(COLOMBIA_TZ)

    # Convertir rigurosamente a zona horaria de Colombia (UTC-5)
    if dt.tzinfo is not None:
        dt_col = dt.astimezone(COLOMBIA_TZ)
    else:
        # Fechas ingenuas (sin tz) de diarios colombianos pertenecen a COLOMBIA_TZ
        dt_col = dt.replace(tzinfo=COLOMBIA_TZ)

    hora_12 = dt_col.strftime("%I:%M %p").lstrip("0")
    return dt_col.strftime("%Y-%m-%d"), hora_12, dt_col.timestamp()


def analyze_seo_potential(article: dict) -> dict:
    """Asigna un puntaje heuristico de potencial SEO/tendencia para El Tiempo."""
    titulo_raw = str(article.get("titulo_raw", "") or "")
    resumen = str(article.get("resumen", "") or "")
    categoria = str(article.get("categoria", "") or "")
    combined_text = f"{titulo_raw} {resumen}".lower()

    score = 35
    reasons = []

    age_hours = max(0.0, (datetime.now(COLOMBIA_TZ).timestamp() - float(article.get("timestamp", 0))) / 3600)
    if age_hours <= 6:
        score += 16
        reasons.append("muy reciente")
    elif age_hours <= 12:
        score += 12
        reasons.append("reciente")
    elif age_hours <= 24:
        score += 8
        reasons.append("aun fresca")
    elif age_hours <= 48:
        score += 4

    category_bonus = CATEGORY_POTENTIAL.get(categoria, 4)
    score += category_bonus
    if category_bonus >= 10:
        reasons.append(f"tema masivo de {categoria.lower()}")
    elif category_bonus >= 7:
        reasons.append(f"categoria activa: {categoria.lower()}")

    trend_hits = sorted({kw for kw in TREND_KEYWORDS if kw in combined_text})
    if trend_hits:
        score += min(18, len(trend_hits) * 5)
        reasons.append("tema con traccion de actualidad")

    seo_hits = sorted({kw for kw in SEO_KEYWORDS if kw in combined_text})
    if seo_hits:
        score += min(14, len(seo_hits) * 4)
        reasons.append("angulo util para busqueda")

    if re.search(r"\b\d+\b", titulo_raw):
        score += 7
        reasons.append("titulo con dato concreto")

    title_words = len([w for w in re.split(r"\s+", titulo_raw.strip()) if w])
    if 7 <= title_words <= 15:
        score += 7
        reasons.append("titulo con longitud competitiva")
    elif 5 <= title_words <= 18:
        score += 4

    title_chars = len(titulo_raw)
    if 45 <= title_chars <= 110:
        score += 6
    elif 30 <= title_chars <= 130:
        score += 3

    summary_len = len(resumen)
    if 90 <= summary_len <= 260:
        score += 5
    elif summary_len >= 45:
        score += 2

    if categoria == "Opinion":
        score -= 8

    score = max(0, min(100, score))

    if score >= 78:
        level = "Muy alto"
    elif score >= 63:
        level = "Alto"
    elif score >= 48:
        level = "Medio"
    else:
        level = "Bajo"

    seo_reason = ", ".join(reasons[:3]) if reasons else "senal limitada para tendencia o SEO"
    return {
        "seo_score": score,
        "seo_level": level,
        "seo_reason": seo_reason,
    }


def load_dotenv_simple():
    """Carga variables desde el archivo .env si existe."""
    env_paths = [".env", os.path.join(os.path.dirname(__file__), ".env")]
    if getattr(sys, "frozen", False):
        # En el .exe, __file__ apunta a la carpeta temporal de PyInstaller: buscar el .env junto al
        # ejecutable y en la carpeta del proyecto (dist/..). La clave nunca se empaqueta en el .exe.
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        env_paths += [os.path.join(exe_dir, ".env"), os.path.join(os.path.dirname(exe_dir), ".env")]
    for p in env_paths:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    for line in f:
                        line = line.strip()
                        if line and not line.startswith("#") and "=" in line:
                            k, v = line.split("=", 1)
                            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))
            except Exception:
                pass

load_dotenv_simple()

GROQ_API_URL = "https://api.groq.com/openai/v1/chat/completions"
# Modelo principal de Groq para titulares y ranking de Temas del Día. Se puede cambiar sin tocar
# código con la variable GROQ_MODEL (en .env o en Render). Si falla, se prueban los de respaldo.
GROQ_MODEL = (os.environ.get("GROQ_MODEL") or "qwen/qwen3.8-27b").strip()
GROQ_FALLBACK_MODELS = [GROQ_MODEL] + [
    m for m in ("openai/gpt-oss-120b", "openai/gpt-oss-20b") if m != GROQ_MODEL
]
GROQ_TIMEOUT = 25

def get_groq_api_key() -> str:
    load_dotenv_simple()
    return (
        os.environ.get("GROQ_API_KEY")
        or os.environ.get("GROQ_KEY")
        or ""
    ).strip()

def analyze_with_groq(article: dict) -> dict | None:
    api_key = get_groq_api_key()
    if not api_key:
        return None

    raw_title = article.get("titulo_raw", "")
    category = article.get("categoria", "")
    summary = article.get("resumen", "")

    # Bug 2 fix: prompt reescrito para titular con sentido real, no solo keywords
    prompt = (
        f"Eres un editor periodístico senior de El Tiempo / Portafolio.\n"
        f"Tu tarea es generar un TITULAR PERIODÍSTICO para Flowcard de MÁXIMO 5 PALABRAS.\n\n"
        f"DATOS DE LA NOTICIA:\n"
        f"- Categoría: {category}\n"
        f"- Titular original: {raw_title}\n"
        f"- Resumen: {summary}\n\n"
        f"REGLAS OBLIGATORIAS PARA EL TITULAR FLOWCARD:\n"
        f"1. MÁXIMO 5 PALABRAS en total (incluyendo conectores si son necesarios para el sentido).\n"
        f"2. El titular debe tener SENTIDO COMPLETO: incluye las keywords más importantes de la noticia.\n"
        f"3. Debe ser un titular PERIODÍSTICO de alto impacto, no solo una lista de palabras.\n"
        f"4. Ejemplos excelentes: 'Dólar baja a mínimos', 'Reforma pensional en la Corte',\n"
        f"   'Bogotá acelera visas turistas', 'Ballenas en Buenaventura', 'Petro anuncia cambios'.\n"
        f"5. Ejemplos MALOS (evitar): 'Dólar Mínimos' (sin sentido), 'Reforma Pensional Corte' (telegráfico).\n"
        f"6. Evalúa el potencial SEO y tendencia (0-100).\n\n"
        f'Responde ÚNICAMENTE en formato JSON estructurado:\n'
        f'{{\n'
        f'  "titulo_flowcard": "Titular con sentido",\n'
        f'  "seo_score": 88,\n'
        f'  "seo_level": "Muy alto",\n'
        f'  "seo_reason": "Motivo del impacto periodístico",\n'
        f'  "keyword_objetivo": "término clave",\n'
        f'  "trend_type": "Nacional / Economía / Tendencia"\n'
        f'}}'
    )

    try:
        from groq import Groq
        client = Groq(api_key=api_key)
        
        for m in GROQ_FALLBACK_MODELS:
            try:
                chat_completion = client.chat.completions.create(
                    model=m,
                    messages=[
                        {"role": "system", "content": "Eres un editor periodístico experto en titulares de alto impacto. Generas titulares breves (máx 5 palabras) con sentido completo y respondes únicamente en formato JSON."},
                        {"role": "user", "content": prompt}
                    ],
                    temperature=0.3,
                    max_completion_tokens=512,
                    response_format={"type": "json_object"}
                )
                content_resp = chat_completion.choices[0].message.content
                if content_resp:
                    data_json = json.loads(content_resp)
                    score = int(data_json.get("seo_score", 80))
                    score = max(0, min(100, score))
                    raw_tf = str(data_json.get("titulo_flowcard", "")).strip()

                    # Bug 1 fix: NO aplicar clean_and_format_title() sobre el resultado de la IA.
                    # Solo limpiar caracteres extraños y aplicar title case sin recortar palabras.
                    titulo_flow = re.sub(r'[^\w\sÁÉÍÓÚáéíóúñÑüÜ.,;:\-]', '', raw_tf).strip()
                    titulo_flow = " ".join(titulo_flow.split())  # normalizar espacios
                    if titulo_flow:
                        titulo_flow = titulo_flow[0].upper() + titulo_flow[1:]  # capitalizar primera letra

                    # Fallback si la IA devuelve algo vacío o sin sentido (<2 palabras)
                    if not titulo_flow or len(titulo_flow.split()) < 2:
                        titulo_flow = clean_and_format_title(raw_title, max_words=5)

                    # Regla de negocio: un titular Flowcard NUNCA supera 5 palabras
                    if len(titulo_flow.split()) > 5:
                        titulo_flow = clean_and_format_title(raw_title, max_words=5)
                    
                    return {
                        "seo_score": score,
                        "seo_level": str(data_json.get("seo_level", "Alto")).strip(),
                        "seo_reason": str(data_json.get("seo_reason", ""))[:140] or "Análisis SEO con IA",
                        "keyword_objetivo": str(data_json.get("keyword_objetivo", ""))[:60],
                        "trend_type": str(data_json.get("trend_type", ""))[:40],
                        "titulo_flowcard": titulo_flow,
                        "analysis_source": f"Groq ({m})",
                    }
            except Exception:
                continue
    except Exception:
        pass

    return None

def shorten_to_25_chars(title: str) -> str:
    """Asegura de forma estricta que el titular tenga MÁXIMO 25 caracteres y no termine en palabras colgantes o puntuación suelta."""
    if not title:
        return "Sin título"
    # % y $ se conservan: "Subsidios caen 91%" pierde el sentido sin el símbolo
    clean = re.sub(r'[^\w\sÁÉÍÓÚáéíóúñÑüÜ.,;:%$\-]', '', str(title).strip()).strip()
    clean = clean.rstrip(".,;: -")
    if len(clean) <= 25:
        words = clean.split()
        while words and words[-1].lower() in HANGING_WORDS and len(words) > 1:
            words.pop()
        return " ".join(words) if words else clean

    words = clean.split()
    result = []
    current_len = 0
    for w in words:
        projected = current_len + len(w) + (1 if result else 0)
        if projected > 25:
            break
        result.append(w)
        current_len = projected
    # Eliminar conectores que hayan quedado truncados al final
    while result and result[-1].lower() in HANGING_WORDS and len(result) > 1:
        result.pop()
    if not result:
        return clean[:25].rstrip(" .,;:-")
    return " ".join(result).rstrip(".,;:-")

def generate_temas_del_dia_headline(article: dict) -> str:
    """Genera un titular para 'Temas del Día' de MÁXIMO 25 caracteres totales con IA Groq.
    Bug 3 fix: prompt mejorado para garantizar coherencia periodística (verbo+sujeto, keywords, sin cortes).
    """
    api_key = get_groq_api_key()
    raw_title = article.get("titulo_raw", "")
    summary = article.get("resumen", "")
    category = article.get("categoria", "")
    
    if api_key:
        prompt = (
            f"Eres un editor de portadas periodísticas de El Tiempo / Portafolio.\n"
            f"Crea un TITULAR BREVE DE PORTADA para 'Temas del Día'.\n\n"
            f"REGLAS CRÍTICAS INVIOLABLES:\n"
            f"1. LONGITUD: ENTRE 15 Y 24 CARACTERES TOTALES (contando espacios y letras). NUNCA superar 25 caracteres.\n"
            f"2. SENTIDO COMPLETO: Debe tener sujeto + verbo o ser una frase periodística coherente y natural.\n"
            f"3. KEYWORDS: Incluye la palabra clave principal de la noticia (economía, política, seguridad, etc.).\n"
            f"4. NUNCA termines en preposiciones como 'de', 'en', 'a', 'por', 'con', 'para'.\n"
            f"5. EJEMPLOS PERFECTOS (fíjate en el conteo de caracteres):\n"
            f"   - 'Dólar baja a mínimos' (20 caracteres)\n"
            f"   - 'Petro anuncia reformas' (22 caracteres)\n"
            f"   - 'Alerta roja en Bogotá' (22 caracteres)\n"
            f"   - 'Tasas de interés caen' (22 caracteres)\n"
            f"   - 'Crisis política crece' (22 caracteres)\n"
            f"   - 'Corte frena reforma' (19 caracteres)\n\n"
            f"NOTICIA:\n"
            f"- Categoría: {category}\n"
            f"- Título original: {raw_title}\n"
            f"- Resumen: {summary[:250]}\n\n"
            f'Responde ÚNICAMENTE en formato JSON: {{"titular_25": "Titular Breve"}}'
        )
        try:
            from groq import Groq
            client = Groq(api_key=api_key)
            for m in GROQ_FALLBACK_MODELS:
                try:
                    resp = client.chat.completions.create(
                        model=m,
                        messages=[
                            {"role": "system", "content": "Eres un editor de portadas periodísticas. Creas titulares concisos de entre 15 y 24 caracteres con sentido completo y alto impacto."},
                            {"role": "user", "content": prompt}
                        ],
                        temperature=0.2,
                        max_completion_tokens=128,
                        response_format={"type": "json_object"}
                    )
                    content = resp.choices[0].message.content
                    if content:
                        parsed = json.loads(content)
                        t25 = str(parsed.get("titular_25", "")).strip()
                        t25 = t25.rstrip(".,;: -\"'")
                        # Validación: entre 8 y 25 caracteres y al menos 2 palabras
                        if t25 and len(t25.split()) >= 2:
                            return shorten_to_25_chars(t25)
                except Exception:
                    continue
        except Exception:
            pass

    # Fallback heurístico si no hay IA
    return shorten_to_25_chars(raw_title)

def resolve_dirs():
    """Resuelve base_dir y dist_dir según el modo de ejecución (script o .exe PyInstaller).
    Centraliza la lógica que antes se repetía en varios puntos del programa."""
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(os.path.abspath(sys.executable))
        dist_dir = base_dir
    else:
        try:
            base_dir = os.path.dirname(os.path.abspath(__file__))
        except NameError:
            base_dir = os.getcwd()
        dist_dir = os.path.join(base_dir, "dist")
    os.makedirs(dist_dir, exist_ok=True)
    return base_dir, dist_dir


MAX_FETCH_WORKERS = 6


# ─────────────────────────────────────────────
# TEMAS DEL DÍA — ranking comparativo de las notas del día
# ─────────────────────────────────────────────
# A diferencia de Flowcards (una nota por sección), Temas del Día reúne TODAS
# las notas publicadas hoy en el medio, las compara entre sí y decide cuál va
# de primera, de segunda... hasta la octava, con los datos de Marfeel de cada puesto.

TEMAS_TOTAL = 8              # Siempre se entregan 8 temas por medio
TEMAS_SHORTLIST = 14         # Mínimo de candidatas: si hoy hay menos, se completa con días anteriores
TEMAS_MAX_CANDIDATES = 70    # Tope de notas que entran al análisis comparativo
TEMAS_MAX_PER_SECTION = 2    # Variedad de secciones en el modo heurístico
TEMAS_FIRST_ROW = 3          # La plantilla deja filas 1-2 para título y encabezados
TEMAS_RESERVA = 4            # Puestos suplentes que se piden a la IA por si se descarta un tema repetido
TEMAS_LISTADO_MAX_CHARS = 12000  # Tope del listado que va a la IA (~3.800 tokens) por el límite por minuto de Groq

# Nombre legible de cada feed de Portafolio: el ranking compara entre secciones reales,
# no entre los grupos de Flowcards.
PORTAFOLIO_SECTION_NAMES = {
    "economia": "Economía",
    "indicadores-economicos": "Indicadores",
    "tendencias": "Tendencias",
    "internacional": "Internacional",
    "emprendimiento": "Emprendimiento",
    "innovacion": "Innovación",
    "energia": "Energía",
    "sostenibilidad": "Sostenibilidad",
    "negocios": "Negocios",
    "mis-finanzas": "Mis finanzas",
}


def _temas_feeds_for(medio: str) -> tuple[list[tuple[str, str]], str]:
    """Devuelve ([(sección, url_feed)], url_base) de un medio para Temas del Día."""
    if medio == "Portafolio":
        feeds = []
        for urls in PORTAFOLIO_CONFIG["feeds_grouped"].values():
            for u in urls:
                slug = u.rstrip("/").split("/")[-1].replace(".xml", "")
                feeds.append((PORTAFOLIO_SECTION_NAMES.get(slug, slug.replace("-", " ").title()), u))
        return feeds, str(PORTAFOLIO_CONFIG["url_base"])
    config = SITES["El Tiempo"]
    return list(config["feeds"].items()), config["url_base"]


_STORY_ID_RE = re.compile(r"-(\d{5,})(?:\.html?)?$")


def _story_key(url: str) -> str:
    """Clave de una nota sin esquema, www, parámetros ni barra final (misma nota en varios feeds).
    El Tiempo y Portafolio terminan la URL en un id numérico: si lo hay, la clave es ese id, así la
    misma nota publicada bajo dos rutas de sección distintas cuenta una sola vez."""
    parts = urllib.parse.urlsplit(url)
    host = parts.netloc.lower().replace("www.", "")
    path = parts.path.rstrip("/").lower()
    m = _STORY_ID_RE.search(path)
    return f"{host}#{m.group(1)}" if m else host + path


def _story_id(url: str) -> tuple[str, int] | None:
    """(medio, id numérico) de la nota, o None si la URL no termina en id."""
    parts = urllib.parse.urlsplit(url)
    m = _STORY_ID_RE.search(parts.path.rstrip("/").lower())
    return (parts.netloc.lower().replace("www.", ""), int(m.group(1))) if m else None


def _slug_title(url: str) -> str:
    """Titular aproximado de una nota a partir de su URL (el slug repite el titular)."""
    slug = urllib.parse.urlsplit(url).path.rstrip("/").split("/")[-1]
    return _STORY_ID_RE.sub("", slug.lower()).replace("-", " ")


# Cuántos ids atrás se considera "reciente" para no repetir el mismo hecho con otra URL (~4 días:
# El Tiempo publica ~260 notas al día y Portafolio ~65).
HISTORY_EVENT_WINDOW = {"eltiempo.com": 1000, "portafolio.co": 260}
# Notas que se intercambian con la web o el navegador (las más recientes de cada medio).
HISTORY_SHARE_LIMIT = 3000


def recent_history(urls, limit: int = HISTORY_SHARE_LIMIT) -> list:
    """Las URLs más recientes del historial de cada medio (por id de nota), para enviarlas a la web o
    al navegador sin que la lista crezca sin fin."""
    by_host: dict = {}
    for u in {u for u in urls or () if isinstance(u, str) and u.startswith("http")}:
        host, sid = _story_id(u) or (urllib.parse.urlsplit(u).netloc.lower().replace("www.", ""), 0)
        by_host.setdefault(host, []).append((sid, u))
    out = []
    for items in by_host.values():
        items.sort(reverse=True)
        out += [u for _, u in items[:limit]]
    return sorted(out)


def _norm_title(title: str) -> str:
    """Titular sin tildes, signos ni espacios repetidos, para comparar titulares idénticos."""
    plain = unicodedata.normalize("NFKD", str(title or "")).encode("ascii", "ignore").decode()
    return " ".join(re.findall(r"[a-z0-9]+", plain.lower()))


def _title_tokens(title: str) -> set:
    return {w for w in _norm_title(title).split() if len(w) > 3 and w not in STOP_WORDS}


def _similar_titles(a: str, b: str) -> bool:
    """True si dos titulares parecen contar el mismo hecho (comparten la mayoría de palabras clave)."""
    ta, tb = _title_tokens(a), _title_tokens(b)
    if len(ta) < 3 or len(tb) < 3:
        return False
    return len(ta & tb) / min(len(ta), len(tb)) >= 0.6


class SeenNotes:
    """Notas ya usadas (historial), descartadas o reservadas por una sección de Flowcards.
    Compara por clave de nota (id numérico de la URL, sin esquema, www, parámetros ni barra final) y por
    titular parecido, así la misma nota con otra URL o en otra sección no entra dos veces. Es seguro entre
    hilos: El Tiempo busca sus secciones en paralelo y cada una RESERVA su nota antes de inspeccionarla."""

    def __init__(self, urls=()):
        self._lock = threading.Lock()
        self.urls: set = set()      # se guardan en historial_urls.json
        self._keys: set = set()
        self._titles: dict = {}     # clave -> titular de las notas reservadas en esta corrida
        self._hist: list = []       # (medio, id, titular del slug) de Flowcards de corridas anteriores
        for u in urls:
            self._add_history(u)

    def _add_history(self, url: str) -> None:
        if url in self.urls:
            return
        self.urls.add(url)
        self._keys.add(_story_key(url))
        info = _story_id(url)
        if info:
            self._hist.append((info[0], info[1], _slug_title(url)))

    def merge(self, urls) -> int:
        """Suma notas usadas en otra parte (la web o el .exe). Devuelve cuántas eran nuevas."""
        with self._lock:
            before = len(self.urls)
            for u in urls or ():
                if isinstance(u, str) and u.startswith("http"):
                    self._add_history(u)
            return len(self.urls) - before

    def _recent_same_event(self, url: str, title: str) -> str | None:
        """Titular del historial reciente (últimos días, por id de nota) que cuenta el mismo hecho."""
        info = _story_id(url)
        if not info:
            return None
        window = HISTORY_EVENT_WINDOW.get(info[0])
        if not window:
            return None
        for host, sid, other in self._hist:
            if host == info[0] and abs(info[1] - sid) <= window and _similar_titles(title, other):
                return other
        return None

    def __contains__(self, url: str) -> bool:
        with self._lock:
            return _story_key(url) in self._keys

    def mark(self, url: str) -> None:
        """Descartada (opinión, video, exclusiva...): no se vuelve a considerar."""
        with self._lock:
            self.urls.add(url)
            self._keys.add(_story_key(url))

    def claim(self, url: str, title: str) -> str | None:
        """Reserva la nota para una sección. Devuelve None si quedó reservada, o el motivo si no."""
        key, norm = _story_key(url), _norm_title(title)
        with self._lock:
            if key in self._keys:
                return "misma nota"
            for other in self._titles.values():
                if norm and (norm == _norm_title(other) or _similar_titles(title, other)):
                    return f"mismo hecho que «{other[:50]}»"
            # Otra URL del mismo hecho ya salió en una Flowcard de los últimos días (actualizaciones,
            # "minuto a minuto", la misma noticia reescrita): tampoco se repite.
            previo = self._recent_same_event(url, title)
            if previo:
                self.urls.add(url)
                self._keys.add(key)
                return f"ya salió en una Flowcard reciente: «{previo[:50]}»"
            self.urls.add(url)
            self._keys.add(key)
            self._titles[key] = title
            return None

    def reject(self, url: str) -> None:
        """La nota reservada no sirvió (p. ej. exclusiva): sigue descartada, pero su titular deja de
        bloquear otras notas."""
        with self._lock:
            self._titles.pop(_story_key(url), None)

    def release(self, url: str) -> None:
        """Libera una nota reservada que al final no se usó (candidatas perdedoras de Portafolio)."""
        key = _story_key(url)
        with self._lock:
            self._keys.discard(key)
            self._titles.pop(key, None)
            self.urls.discard(url)


def _same_topic(a: str, b: str) -> bool:
    """True si dos etiquetas de tema de la IA nombran el mismo asunto ("reforma tributaria" y
    "tributaria" lo son; "precio del dólar" y "precio del petróleo" no)."""
    ta, tb = _topic_tokens(a), _topic_tokens(b)
    if not ta or not tb:
        return False
    return ta <= tb or tb <= ta


def _topic_tokens(text: str) -> set:
    """Como _title_tokens, pero conserva siglas de 3 letras (JEP, IVA, PIB) que suelen nombrar el tema."""
    return {w for w in _norm_title(text).split() if len(w) >= 3 and w not in STOP_WORDS}


def _title_covers_topic(tema: str, titulo: str) -> bool:
    """True si el titular nombra el tema de otro puesto: todas sus palabras clave si son 2,
    o todas menos una si son más (la IA a veces etiqueta igual asunto con otro nombre)."""
    tt = _topic_tokens(tema)
    if len(tt) < 2:
        return False
    return len(tt & _topic_tokens(titulo)) >= max(2, len(tt) - 1)


def _to_int(value, default: int) -> int:
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


def _plain_text(text: str, limit: int) -> str:
    clean = re.sub(r"<[^>]+>", " ", str(text or ""))
    clean = re.sub(r"\s+", " ", clean).strip()
    return clean[:limit]


MARFEEL_WEB_URL_DEFAULT = "https://flowcats.onrender.com"


def marfeel_web_link() -> tuple[str, str]:
    """(URL de la versión web, clave de vinculación) para enviarle el token de Marfeel desde el .exe.
    Se configuran en .env con FLOWCATS_WEB_URL y MARFEEL_LINK_KEY."""
    load_dotenv_simple()
    url = (os.environ.get("FLOWCATS_WEB_URL") or MARFEEL_WEB_URL_DEFAULT).strip()
    return url, os.environ.get("MARFEEL_LINK_KEY", "").strip()


def _on_render() -> bool:
    return bool(os.environ.get("RENDER"))


def pull_history_from_web() -> list:
    """Notas que ya salieron en Flowcards desde la web (solo en el PC). Si la web no responde, nada."""
    if _on_render():
        return []
    url, _ = marfeel_web_link()
    try:
        resp = requests.get(url.rstrip("/") + "/api/history", timeout=60)
        if resp.status_code == 200:
            urls = resp.json().get("urls") or []
            return [u for u in urls if isinstance(u, str)]
    except Exception:
        pass
    return []


def push_history_to_web(urls) -> bool:
    """Envía a la web las notas usadas en el .exe, así la web tampoco las repite (requiere la clave)."""
    if _on_render():
        return False
    url, key = marfeel_web_link()
    if not key:
        return False
    try:
        resp = requests.post(url.rstrip("/") + "/api/history",
                             json={"key": key, "urls": recent_history(urls)}, timeout=60)
        return resp.status_code == 200
    except Exception:
        return False


def read_history_file(path: str) -> list:
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return [u for u in data if isinstance(u, str)] if isinstance(data, list) else []
    except Exception:
        return []


_HISTORY_FILE_LOCK = threading.Lock()


def merge_history_file(path: str, urls) -> list:
    """Suma URLs al historial en disco sin perder las que otro proceso haya agregado. Devuelve el total."""
    with _HISTORY_FILE_LOCK:
        merged = sorted(set(read_history_file(path)) | {u for u in urls or () if isinstance(u, str)})
        with open(path, "w", encoding="utf-8") as f:
            json.dump(merged, f, indent=4)
        return merged


def history_file_path() -> str:
    _, dist_dir = resolve_dirs()
    path = os.path.join(dist_dir, "historial_urls.json")
    legacy = os.path.join(os.path.dirname(dist_dir), "historial_urls.json")
    if not os.path.exists(path) and os.path.exists(legacy):
        return legacy
    return path


def save_env_value(name: str, value: str) -> str:
    """Guarda NOMBRE=valor en el .env del programa (el que ya exista junto al exe o al proyecto)."""
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        paths = [os.path.join(exe_dir, ".env"), os.path.join(os.path.dirname(exe_dir), ".env")]
    else:
        paths = [os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")]
    path = next((p for p in paths if os.path.exists(p)), paths[0])
    lines = []
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as fh:
            lines = [ln for ln in fh.read().splitlines() if not ln.strip().startswith(f"{name}=")]
    lines.append(f"{name}={value}")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    os.environ[name] = value
    return path


def _push_marfeel_token_to_web(marfeel_compass) -> None:
    """Si el token se renovó en esta corrida y la web está vinculada, se le envía sin frenar el proceso."""
    url, key = marfeel_web_link()
    # Solo desde el PC (donde está la sesión del navegador): en Render el servidor se lo enviaría a sí mismo.
    if not key or not getattr(marfeel_compass, "last_renewed", 0) or not marfeel_compass.find_session_file():
        return

    def work():
        try:
            marfeel_compass.send_token_to_web(url, key)
            print("   [Marfeel] Token nuevo enviado también a la versión web.")
        except Exception as exc:
            print(f"   [i] Marfeel: no se pudo actualizar la versión web ({exc}).")
    threading.Thread(target=work, daemon=True).start()


def load_compass_audience() -> dict:
    """Audiencia en vivo de Marfeel Compass por nota ({clave_de_nota: datos}). Vacío si Marfeel no está
    conectado o si la lectura falla: Temas del Día sigue funcionando sin estos datos."""
    try:
        import marfeel_compass
    except ImportError:
        return {}
    if not marfeel_compass.is_configured():
        print("   [i] Marfeel no está conectado; el ranking se arma sin audiencia real.")
        return {}
    print("\n>> Leyendo la audiencia en vivo de Marfeel Compass...")
    try:
        arts = marfeel_compass.fetch_compass_articles()
    except Exception as exc:
        print(f"   [!] Marfeel: {exc}. El ranking se arma sin audiencia real.")
        return {}
    _push_marfeel_token_to_web(marfeel_compass)
    return {_story_key(a["url"]): a for a in arts}


def _attach_audience(candidates: list[dict], audiencia: dict) -> int:
    """Pega a cada candidata sus datos de Marfeel (art['mf']); devuelve cuántas los tienen."""
    con_datos = 0
    for art in candidates:
        art["mf"] = audiencia.get(_story_key(art["art_url"])) if audiencia else None
        con_datos += bool(art["mf"])
    return con_datos


def _audience_text(art: dict) -> str:
    mf = art.get("mf")
    if not mf:
        return "Marfeel: poco tráfico (fuera de las más leídas)"
    busqueda = mf["mediums_pct"].get("search")
    extra = f", {busqueda}% desde buscadores" if busqueda else ""
    return f"Marfeel: {mf['users_now']} lectores ahora, {mf['pageviews']} vistas hoy{extra}"


TEMAS_HOT_FROM_MARFEEL = 40  # Con Marfeel, las 40 notas más vistas del día entran sí o sí a la comparación


def _prioritize_by_audience(items: list[dict], audiencia: dict | None) -> list[dict]:
    """Pone primero las notas más vistas hoy según Marfeel; el resto sigue en su orden (más recientes)."""
    if not audiencia:
        return items
    hot = [a for a in items if _story_key(a["art_url"]) in audiencia]
    hot.sort(key=lambda a: -audiencia[_story_key(a["art_url"])]["pageviews"])
    hot = hot[:TEMAS_HOT_FROM_MARFEEL]
    hot_ids = {id(a) for a in hot}
    return hot + [a for a in items if id(a) not in hot_ids]


FLOWCARD_FRESH_HOURS = 6  # Flowcards: Marfeel solo reordena las notas de las últimas 6 h de cada sección


def _order_by_momentum(items: list[dict], audiencia: dict | None, url_field: str = "art_url") -> list[dict]:
    """Flowcards: entre las notas frescas, primero las que más lectores tienen AHORA en Marfeel
    (y luego más vistas hoy); las frescas sin datos siguen por fecha y al final las viejas."""
    if not audiencia or not items:
        return items
    newest = max(float(i.get("timestamp", 0) or 0) for i in items)
    cutoff = newest - FLOWCARD_FRESH_HOURS * 3600

    def mf(i):
        return audiencia.get(_story_key(i[url_field]))

    fresh = [i for i in items if float(i.get("timestamp", 0) or 0) >= cutoff]
    old = [i for i in items if float(i.get("timestamp", 0) or 0) < cutoff]
    hot = sorted((i for i in fresh if mf(i)), key=lambda i: (-mf(i)["users_now"], -mf(i)["pageviews"]))
    cold = sorted((i for i in fresh if not mf(i)), key=lambda i: -float(i.get("timestamp", 0) or 0))
    return hot + cold + old


def collect_temas_candidates(medio: str, audiencia: dict | None = None) -> list[dict]:
    """Reúne todas las notas de hoy de todas las secciones del medio (sin el historial de Flowcards).
    Si hoy hay pocas, completa con las más recientes de días anteriores, marcadas como tal."""
    feeds, url_base = _temas_feeds_for(medio)
    today = datetime.now(COLOMBIA_TZ).strftime("%Y-%m-%d")
    print(f"\n>> [{medio}] Reuniendo las notas del día de {len(feeds)} secciones...")

    by_key: dict[str, dict] = {}
    with ThreadPoolExecutor(max_workers=MAX_FETCH_WORKERS) as pool:
        future_map = {pool.submit(_parse_feed_items, url): section for section, url in feeds}
        results = {}
        for future in as_completed(future_map):
            section = future_map[future]
            try:
                results[section] = future.result()
            except Exception as exc:
                results[section] = ([], str(exc))
    # Recorrer en el orden de las secciones para que la sección principal sea estable
    for section, _ in feeds:
        items, error = results.get(section, ([], "sin respuesta"))
        if error:
            print(f"   [!] {medio} - {section}: {error}")
            continue
        for item in items:
            if _noise_reason(item):
                continue
            key = _story_key(item["art_url"])
            if key in by_key:
                if section not in by_key[key]["secciones"]:
                    by_key[key]["secciones"].append(section)
                continue
            by_key[key] = {**item, "categoria": section, "secciones": [section]}

    # Los feeds solo traen lo último de cada sección: las notas de la mañana más leídas pueden no estar.
    # Con Marfeel se suman las más vistas de hoy que falten (se verifican igual que las demás).
    if audiencia:
        host = url_base.split("//")[-1].split("/")[0].lower().replace("www.", "")  # url_base puede venir sin esquema
        hoy = datetime.now(COLOMBIA_TZ).strftime("%Y-%m-%d")
        hot = sorted((a for a in audiencia.values()
                      if urllib.parse.urlsplit(a["url"]).netloc.lower().replace("www.", "") == host
                      and (a.get("publish_time") or "").startswith(hoy)
                      and _STORY_ID_RE.search(urllib.parse.urlsplit(a["url"]).path.rstrip("/"))),
                     key=lambda a: -a["pageviews"])
        sumadas = 0
        for a in hot[:TEMAS_HOT_FROM_MARFEEL]:
            key = _story_key(a["url"])
            if key in by_key:
                continue
            dt = datetime.strptime(a["publish_time"][:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=COLOMBIA_TZ)
            seccion = _compass_section(a["url"])
            item = {"art_url": a["url"], "titulo_raw": a["title"], "resumen": "", "cat_raw": seccion,
                    "fecha": dt.strftime("%Y-%m-%d"), "hora": dt.strftime("%I:%M %p").lstrip("0"),
                    "timestamp": dt.timestamp()}
            if _noise_reason(item):
                continue
            by_key[key] = {**item, "categoria": seccion, "secciones": [seccion]}
            sumadas += 1
        if sumadas:
            print(f"   [{medio}] Marfeel suma {sumadas} notas muy leídas de hoy que no estaban en los feeds.")

    pool_items, seen_titles = [], {}
    for art in sorted(by_key.values(), key=lambda a: a["timestamp"], reverse=True):
        title_key = _norm_title(art["titulo_raw"])
        if not title_key:
            continue
        if title_key in seen_titles:  # misma nota con otra URL: se suman sus secciones
            kept = seen_titles[title_key]
            kept["secciones"] += [s for s in art["secciones"] if s not in kept["secciones"]]
            continue
        seen_titles[title_key] = art
        pool_items.append(art)

    # Verificar cada nota en su página ANTES de comparar: fecha real de publicación (el RSS puede traer
    # la de actualización) y, en El Tiempo, descartar exclusivas para suscriptores, igual que en Flowcards.
    pool_items = _prioritize_by_audience(pool_items, audiencia)[:TEMAS_MAX_CANDIDATES + 30]
    check_paywall = medio == "El Tiempo"
    with ThreadPoolExecutor(max_workers=10) as pool:
        checks = list(pool.map(lambda a: inspect_article_page(a["art_url"], check_paywall=check_paywall), pool_items))
    verified, exclusivas = [], 0
    for art, (is_sub, pub_exact) in zip(pool_items, checks):
        if is_sub:
            exclusivas += 1
            continue
        if pub_exact:
            art["fecha"], art["hora"], art["timestamp"] = parse_pubdate(pub_exact)
        verified.append(art)
    if exclusivas:
        print(f"   [i] {medio}: {exclusivas} notas exclusivas para suscriptores quedan fuera de la comparación.")
    pool_items = sorted(verified, key=lambda a: a["timestamp"], reverse=True)

    candidates = [a for a in pool_items if a["fecha"] == today]
    if len(candidates) < TEMAS_SHORTLIST:
        extra = [a for a in pool_items if a["fecha"] != today][: TEMAS_SHORTLIST - len(candidates)]
        if extra:
            print(f"   [i] {medio} solo tiene {len(candidates)} notas de hoy; se suman {len(extra)} recientes de días anteriores (marcadas).")
        candidates += extra
    candidates = _prioritize_by_audience(candidates, audiencia)[:TEMAS_MAX_CANDIDATES]

    for art in candidates:
        url = art["art_url"]
        art.update({
            "url_original": url,
            "medio": medio,
            "source_name": medio,
            "es_de_hoy": art["fecha"] == today,
            "titulo_3": clean_and_format_title(art["titulo_raw"]),
        })
    de_hoy = sum(1 for a in candidates if a["es_de_hoy"])
    print(f"   [{medio}] {de_hoy} notas de hoy entran a la comparación ({len(candidates)} candidatas en total).")
    return candidates


def _groq_json(system: str, prompt: str, max_tokens: int) -> tuple[dict | None, str]:
    """Llama a Groq probando los modelos de respaldo; devuelve (json, modelo) o (None, '')."""
    api_key = get_groq_api_key()
    if not api_key:
        return None, ""
    try:
        from groq import Groq
        client = Groq(api_key=api_key, timeout=90)
    except Exception:
        return None, ""
    for model in GROQ_FALLBACK_MODELS:
        for intento in (1, 2, 3):
            try:
                resp = client.chat.completions.create(
                    model=model,
                    messages=[{"role": "system", "content": system}, {"role": "user", "content": prompt}],
                    temperature=0.2,
                    max_completion_tokens=max_tokens,
                    response_format={"type": "json_object"},
                )
                content = resp.choices[0].message.content
                if content:
                    return json.loads(content), model
                break
            except Exception as exc:
                # 429 = cupo por minuto agotado (p. ej. justo después del ranking del otro medio): esperar y reintentar.
                # Sin "try again in", el cupo del minuto lo tomó la petición anterior: se espera a que se renueve.
                if intento < 3 and getattr(exc, "status_code", None) == 429:
                    m = re.search(r"try again in (?:(\d+)m)?([\d.]+)s", str(exc))
                    espera = min(62.0, (int(m.group(1) or 0) * 60 + float(m.group(2))) if m else 62.0) + 1
                    print(f"   [i] {model} pidió esperar (límite por minuto de Groq); se reintenta en {espera:.0f} s.")
                    time.sleep(espera)
                    continue
                print(f"   [i] {model} no entregó el ranking ({type(exc).__name__}: {str(exc)[:160]}); probando otro modelo.")
                break
    return None, ""


def rank_temas_with_groq(candidates: list[dict], medio: str, wanted: int,
                         con_audiencia: bool = False) -> tuple[list[dict], str, str] | None:
    """Pide a la IA comparar todas las notas y ordenarlas del puesto 1 al `wanted`."""
    if not get_groq_api_key():
        return None
    now = datetime.now(COLOMBIA_TZ)
    perfil = "diario general de Colombia" if medio == "El Tiempo" else "diario económico y de negocios de Colombia"
    # El plan gratuito de Groq admite ~7.000 tokens de entrada por minuto (qwen) y 8.000 en total (gpt-oss):
    # con muchas candidatas (El Tiempo llega a 70) se acorta el resumen y, si aún no cabe, se dejan fuera
    # las últimas de la lista (las menos leídas en Marfeel y las más antiguas).
    resumen_max = 180 if len(candidates) <= 30 else 100 if len(candidates) <= 45 else 45
    if con_audiencia:
        resumen_max = min(resumen_max, 100)
    lines = []
    for i, art in enumerate(candidates, 1):
        marca = "" if art["es_de_hoy"] else " [DÍA ANTERIOR]"
        secciones = ", ".join(art["secciones"])
        audiencia = ""
        if con_audiencia:
            audiencia = f" | {_audience_text(art)}" if art.get("mf") else " | Marfeel: poco tráfico"
        horas = max(0, int((now.timestamp() - float(art.get("timestamp") or 0)) // 3600))
        edad = "hace menos de 1 h" if horas == 0 else f"hace {horas} h"
        lines.append(f"{i}. [{secciones}] {art['hora']} ({edad}){marca} | {art['titulo_raw']} | "
                     f"{_plain_text(art.get('resumen', ''), resumen_max)}{audiencia}")
    while len(lines) > 20 and sum(len(line) + 1 for line in lines) > TEMAS_LISTADO_MAX_CHARS:
        lines.pop()
    if len(lines) < len(candidates):
        print(f"   [i] {medio}: a la IA van las {len(lines)} notas con más lectores y más recientes "
              f"(de {len(candidates)}), para no pasar el límite por minuto de Groq.")
        candidates = candidates[:len(lines)]  # los ids que devuelva la IA siguen valiendo en la lista completa
    listado = "\n".join(lines)
    # Suplentes: si al depurar temas repetidos se cae un puesto, se completa con ellos y no con el heurístico.
    wanted = min(wanted, len(candidates))
    total = min(len(candidates), wanted + TEMAS_RESERVA)
    reserva = total - wanted
    criterio_audiencia = (
        "\n   Cada nota trae datos REALES de Marfeel (lectores en este momento y vistas de hoy): úsalos como la "
        "prueba principal de este criterio. Pesan más los lectores EN ESTE MOMENTO: las vistas de hoy se acumulan "
        "desde la madrugada y favorecen a las notas de la mañana aunque ya estén superadas. Una nota muy leída "
        "debe subir, pero no supera a otra de mucho más impacto solo por tráfico."
    ) if con_audiencia else ""

    prompt = f"""Eres el editor jefe de portada de {medio} ({perfil}).
Hoy es {now:%Y-%m-%d} y son las {now:%I:%M %p} en Bogotá. Estas son TODAS las notas publicadas hoy en el sitio ({len(candidates)}):

{listado}

TAREA: compara las notas ENTRE SÍ y arma el orden de 'Temas del Día': cuál va de primera, de segunda, de tercera... hasta el puesto {wanted}.
ORDEN OBLIGATORIO: el puesto 1 es la nota MÁS importante del día y el puesto {wanted} la MENOS importante de las elegidas. La importancia baja a medida que sube el número del puesto.

CRITERIOS, en orden de peso:
1. Impacto: a cuántas personas afecta y qué tan grave o trascendente es (país, bolsillo, seguridad, salud, instituciones).
2. Interés de audiencia y de búsqueda: lo que la gente está buscando o comentando hoy.{criterio_audiencia}
3. Actualidad: la portada debe verse al día a esta hora. Un hecho nuevo pesa más que un seguimiento, y una nota de hace pocas horas pesa más que una de la madrugada con peso parecido. Si una nota más reciente actualiza, desmiente o deja atrás a otra (por ejemplo "Rappi busca comprador" y después "Rappi niega la venta"), la vieja queda FUERA.
4. Utilidad para el lector: servicio, cifras, decisiones de dinero.
5. Variedad: cada puesto es un TEMA distinto. Si varias notas tratan el mismo asunto (por ejemplo dos notas sobre la reforma tributaria, o dos sobre el mismo arresto, aunque sean ángulos distintos), elige solo una: la que trae la última versión de los hechos (normalmente la más reciente), y deja las demás fuera. Si dos notas pesan parecido, reparte entre secciones.
Las notas marcadas [DÍA ANTERIOR] solo entran si no hay suficientes notas de hoy con peso.

Después del puesto {wanted} agrega {reserva} puestos SUPLENTES (del {wanted + 1} al {total}), también de temas distintos a todos los anteriores: se usan solo si hay que reemplazar alguno.

Para CADA puesto entrega:
- "tema": el asunto de fondo en 2 a 4 palabras (ej.: "reforma tributaria", "arresto ministra de Minas", "precio del dólar"). Dos puestos nunca pueden tener el mismo tema.
- "titular_25": titular de portada de 15 a 24 caracteres (nunca más de 25), con sujeto y verbo o frase con sentido, sin terminar en preposición.
- "puntaje": peso editorial de 0 a 100; nunca sube al bajar de puesto.

Responde SOLO con JSON:
{{"criterio_general": "dos frases sobre qué marca la agenda de hoy",
 "ranking": [{{"puesto": 1, "id": 12, "tema": "...", "puntaje": 95, "titular_25": "..."}}]}}
Exactamente {total} elementos en "ranking" ({wanted} puestos + {reserva} suplentes), con ids y temas distintos tomados de la lista."""

    system = ("Eres un editor jefe de portada con criterio periodístico riguroso. Comparas notas entre sí "
              "y respondes únicamente en JSON.")
    data, model = _groq_json(system, prompt, 4500)
    if not data or not isinstance(data.get("ranking"), list):
        print(f"   [!] La IA no devolvió un ranking válido para {medio}; se usa el ranking heurístico.")
        return None

    picked, used = [], set()
    entries = [e for e in data["ranking"] if isinstance(e, dict)]
    for entry in sorted(entries, key=lambda e: _to_int(e.get("puesto"), 999)):
        idx = _to_int(entry.get("id"), 0) - 1
        if not (0 <= idx < len(candidates)) or idx in used:
            continue
        used.add(idx)
        picked.append({
            "idx": idx,
            "puntaje": max(0, min(100, _to_int(entry.get("puntaje"), 0))),
            "tema": _plain_text(entry.get("tema", ""), 60),
            "titular_25": str(entry.get("titular_25", "") or "").strip(),
        })
    if not picked:
        print(f"   [!] El ranking de la IA para {medio} no traía ids válidos; se usa el heurístico.")
        return None
    # Seguro de orden: el puesto 1 debe ser el de MÁS peso. Si la IA numeró al revés
    # (el primer puesto pesa menos que el último), se invierte la lista.
    if len(picked) > 1 and picked[0]["puntaje"] < picked[-1]["puntaje"]:
        print(f"   [i] {medio}: la IA numeró los puestos al revés (puesto 1 = {picked[0]['puntaje']} pts, "
              f"último = {picked[-1]['puntaje']} pts); se corrige para dejar lo más importante arriba.")
        picked.reverse()
    return picked, _plain_text(data.get("criterio_general", ""), 400), model


def _is_repeat(art: dict, chosen: list[dict]) -> bool:
    """True si `art` es la misma nota o el mismo hecho que alguna ya elegida."""
    key, title = _story_key(art["art_url"]), _norm_title(art["titulo_raw"])
    for other in chosen:
        if key == _story_key(other["art_url"]) or title == _norm_title(other["titulo_raw"]):
            return True
        if _similar_titles(art["titulo_raw"], other["titulo_raw"]):
            return True
    return False


def rank_temas_heuristic(candidates: list[dict], wanted: int, exclude: set | None = None,
                         taken: list[dict] | None = None) -> list[dict]:
    """Ranking sin IA: puntaje editorial + presencia en varias secciones, con variedad de secciones
    y sin repetir el mismo hecho (ni entre sí ni con `taken`, las ya elegidas por la IA)."""
    exclude = exclude or set()
    taken = taken or []
    # Bono de audiencia real (Marfeel): hasta +20 para la más vista entre las candidatas.
    vistas = sorted((a["mf"]["pageviews"] for a in candidates if a.get("mf")), reverse=True)
    scored = []
    for i, art in enumerate(candidates):
        if i in exclude:
            continue
        seo = analyze_seo_potential(art)
        bono = round(20 * (1 - vistas.index(art["mf"]["pageviews"]) / len(vistas))) if art.get("mf") else 0
        score = seo["seo_score"] + bono + 5 * (len(art["secciones"]) - 1) - (0 if art["es_de_hoy"] else 15)
        scored.append((max(0, min(100, score)), art["timestamp"], i))
    scored.sort(reverse=True)

    picked, per_section = [], {}
    # Primera pasada con variedad estricta; la segunda la relaja para completar siempre el número pedido.
    for strict in (True, False):
        for score, _, i in scored:
            if len(picked) >= wanted:
                break
            if any(p["idx"] == i for p in picked):
                continue
            art = candidates[i]
            # Nunca se repite una nota ni un mismo hecho; solo se relaja el tope por sección.
            if _is_repeat(art, taken + [candidates[p["idx"]] for p in picked]):
                continue
            if strict and per_section.get(art["categoria"], 0) >= TEMAS_MAX_PER_SECTION:
                continue
            per_section[art["categoria"]] = per_section.get(art["categoria"], 0) + 1
            picked.append({"idx": i, "puntaje": score, "titular_25": ""})

    picked.sort(key=lambda p: -p["puntaje"])
    return picked


def _pageviews_rank(audiencia: dict | None, candidates: list[dict]) -> dict:
    """{clave_de_nota: puesto} por vistas de hoy en Marfeel entre las notas del mismo medio."""
    if not audiencia or not candidates:
        return {}
    host = urllib.parse.urlsplit(candidates[0]["art_url"]).netloc.lower().replace("www.", "")
    del_medio = [a for a in audiencia.values()
                 if urllib.parse.urlsplit(a["url"]).netloc.lower().replace("www.", "") == host
                 and _STORY_ID_RE.search(urllib.parse.urlsplit(a["url"]).path.rstrip("/"))]
    del_medio.sort(key=lambda a: -a["pageviews"])
    return {_story_key(a["url"]): i for i, a in enumerate(del_medio, 1)}


def marfeel_reason(art: dict, vistas_rank: dict, medio: str, con_marfeel: bool) -> str:
    """Texto de "POR QUÉ VA EN ESE PUESTO": los datos reales de Marfeel de la nota o, si no los tiene,
    que es una nota reciente."""
    mf = art.get("mf")
    if mf:
        partes = [f"{_miles(mf['users_now'])} lectores ahora", f"{_miles(mf['pageviews'])} vistas hoy"]
        puesto = vistas_rank.get(_story_key(art.get("art_url") or art.get("url_original", "")))
        if puesto:
            partes.append(f"n.º {puesto} en vistas de hoy en {medio}")
        busqueda = (mf.get("mediums_pct") or {}).get("search")
        if busqueda:
            partes.append(f"{busqueda}% llega desde buscadores")
        return "Marfeel: " + " · ".join(partes) + "."
    hora = f" (publicada a las {art['hora']})" if art.get("hora") else ""
    if con_marfeel:
        return f"Nota reciente{hora}; todavía sin datos en Marfeel."
    return f"Nota reciente{hora}; Marfeel no estaba conectado en esta búsqueda."


def select_temas_del_dia(medio: str, on_step=None, audiencia: dict | None = None) -> dict:
    """Arma los 8 Temas del Día de un medio. Devuelve {medio, items, criterio, fuente, candidatas, de_hoy}.
    `on_step` se llama al terminar cada etapa (para la barra de progreso)."""
    step = on_step or (lambda: None)
    candidates = collect_temas_candidates(medio, audiencia)
    step()
    result = {"medio": medio, "items": [], "criterio": "", "fuente": "",
              "candidatas": len(candidates), "de_hoy": sum(1 for a in candidates if a["es_de_hoy"])}
    if not candidates:
        print(f"   [!] No se encontraron notas para Temas del Día en {medio}.")
        step()
        step()
        return result

    con_datos = _attach_audience(candidates, audiencia or {})
    if con_datos:
        print(f"   [{medio}] Marfeel tiene audiencia en vivo de {con_datos} de las {len(candidates)} candidatas.")
    wanted = min(TEMAS_TOTAL, len(candidates))
    print(f"   [{medio}] Comparando {len(candidates)} notas para decidir el orden del 1 al {TEMAS_TOTAL}...")
    ai = rank_temas_with_groq(candidates, medio, wanted, con_audiencia=bool(con_datos))
    if ai:
        shortlist, criterio, model = ai
        fuente = f"Groq ({model})"
    else:
        shortlist, criterio, fuente = [], "", "Heurístico"
    # La IA a veces elige dos notas del mismo hecho o del mismo tema (o la misma nota con otra URL):
    # el tema conserva el puesto mejor ubicado, pero con la nota MÁS RECIENTE (la de la mañana suele quedar
    # superada por la de la tarde), y los suplentes que pidió el ranking ocupan los puestos que quedan libres.
    unique, dropped = [], set()
    for p in shortlist:
        if len(unique) >= wanted:
            break
        art = candidates[p["idx"]]
        repeated = next((u for u in unique if _is_repeat(art, [candidates[u["idx"]]])), None)
        same_topic = repeated or next((u for u in unique
                                       if _same_topic(p.get("tema", ""), u.get("tema", ""))
                                       or _title_covers_topic(u.get("tema", ""), art["titulo_raw"])
                                       or _title_covers_topic(p.get("tema", ""), candidates[u["idx"]]["titulo_raw"])),
                                      None)
        if same_topic:
            kept = candidates[same_topic["idx"]]
            if float(art.get("timestamp") or 0) - float(kept.get("timestamp") or 0) >= 3600:
                dropped.add(same_topic["idx"])
                print(f"   [i] {medio}: se cambia por la versión más reciente del mismo tema "
                      f"({kept['hora']} -> {art['hora']}): {art['titulo_raw'][:80]}")
                same_topic.update({"idx": p["idx"], "tema": p.get("tema") or same_topic.get("tema", ""),
                                   "titular_25": p.get("titular_25", "")})
            else:
                dropped.add(p["idx"])
                print(f"   [i] {medio}: se descarta (mismo tema que «{same_topic.get('tema') or kept['titulo_raw'][:40]}»): "
                      f"{art['titulo_raw'][:80]}")
            continue
        unique.append(p)
    shortlist = unique
    if len(shortlist) < wanted:
        relleno = rank_temas_heuristic(candidates, wanted - len(shortlist),
                                       exclude={p["idx"] for p in shortlist} | dropped,
                                       taken=[candidates[p["idx"]] for p in shortlist])
        shortlist += relleno
    if con_datos:
        fuente += " + audiencia Marfeel"
    if not criterio:
        criterio = ("Orden por puntaje editorial: peso de la sección, frescura, tracción de tendencia y presencia "
                    f"en varias secciones, con máximo {TEMAS_MAX_PER_SECTION} notas por sección.")
    step()

    # Las candidatas ya vienen verificadas (fecha real y sin exclusivas), así que el orden se respeta tal cual.
    final = [(p, dict(candidates[p["idx"]])) for p in shortlist[:TEMAS_TOTAL]]

    used_titles = set()
    vistas_rank = _pageviews_rank(audiencia, candidates)
    for pos, (p, art) in enumerate(final, 1):
        titular = shorten_to_25_chars(p["titular_25"]) if p.get("titular_25") else ""
        if not titular or len(titular.split()) < 2 or titular.lower() in used_titles:
            titular = generate_temas_del_dia_headline(art)
        if titular.lower() in used_titles:
            titular = shorten_to_25_chars(art["titulo_raw"])
        used_titles.add(titular.lower())
        art.update({
            "ranking": pos,
            "titulo_temas_25": titular,
            "motivo_ranking": marfeel_reason(art, vistas_rank, medio, bool(audiencia)),
            "seo_score": p.get("puntaje") or 0,
            "analysis_source": fuente,
            "mf_users": (art.get("mf") or {}).get("users_now"),
            "mf_pageviews": (art.get("mf") or {}).get("pageviews"),
        })
        art.pop("mf", None)
        result["items"].append(art)
    step()

    result.update({"criterio": criterio, "fuente": fuente})
    if len(result["items"]) < TEMAS_TOTAL:
        print(f"   [!] {medio}: solo {len(result['items'])} notas aptas en total; no alcanzan para {TEMAS_TOTAL}.")
    return result


def _copy_style(src, dst) -> None:
    dst.font = copy(src.font)
    dst.fill = copy(src.fill)
    dst.border = copy(src.border)
    dst.alignment = copy(src.alignment)


def _new_temas_workbook():
    """Libro con el mismo esquema de la plantilla, por si la plantilla no está disponible."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TEMAS DEL DÍA"
    ws["A1"] = "TEMAS DEL DÍA"
    ws["A1"].font = Font(name="Century Gothic", bold=True, size=14)
    ws.merge_cells("A1:D1")
    hdr_fill = PatternFill("solid", fgColor="000000")
    hdr_font = Font(name="Century Gothic", bold=True, color="FFFFFF", size=11)
    for col, texto in enumerate(["RANKING", "CARACTERES", "TÍTULO", "URL"], 1):
        cell = ws.cell(row=2, column=col, value=texto)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border()
    return wb


def _fill_temas_sheet(ws, ranking: dict) -> None:
    """Escribe un ranking en la hoja: columnas A-D de la plantilla + sección, publicación y motivo."""
    medio = ranking["medio"]
    hoy = datetime.now(COLOMBIA_TZ).strftime("%Y-%m-%d")
    last_row = TEMAS_FIRST_ROW + TEMAS_TOTAL - 1

    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == 1 or rng.min_row > last_row:
            ws.unmerge_cells(str(rng))
    ws["A1"] = f"TEMAS DEL DÍA · {medio} · {hoy}"
    ws.merge_cells("A1:G1")

    header_src = ws.cell(row=2, column=4)
    for col, texto in ((5, "SECCIÓN"), (6, "PUBLICADA"), (7, "POR QUÉ VA EN ESE PUESTO")):
        cell = ws.cell(row=2, column=col, value=texto)
        _copy_style(header_src, cell)

    body_font = copy(ws.cell(row=TEMAS_FIRST_ROW, column=3).font)
    wrap = Alignment(wrap_text=True, vertical="top")
    items = ranking["items"]
    for pos in range(1, TEMAS_TOTAL + 1):
        row = TEMAS_FIRST_ROW + pos - 1
        art = items[pos - 1] if pos <= len(items) else None
        # Temas del Día siempre enlaza la nota canónica.
        url = art.get("url_original", "") if art else ""
        values = [
            pos,
            f"=+LEN(C{row})",
            art["titulo_temas_25"] if art else "",
            url,
            ", ".join(art["secciones"]) if art else "",
            f"{art['fecha']} {art['hora']}" if art else "",
            art["motivo_ranking"] if art else "",
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.hyperlink = None
            if col >= 5:
                cell.font = copy(body_font)
                cell.alignment = wrap
        url_cell = ws.cell(row=row, column=4)
        if url:
            url_cell.hyperlink = url
            url_cell.font = Font(name="Century Gothic", color="0277BD", underline="single", size=10)
        ws.row_dimensions[row].height = 48 if art else 15

    # Resumen del análisis debajo de la tabla
    for row in range(last_row + 1, last_row + 5):
        for col in range(1, 8):
            ws.cell(row=row, column=col, value=None)
    crit_row, info_row = last_row + 2, last_row + 3
    ws.cell(row=crit_row, column=1, value="CRITERIO DEL DÍA").font = Font(bold=True)
    ws.cell(row=crit_row, column=2, value=ranking["criterio"]).alignment = wrap
    ws.merge_cells(start_row=crit_row, start_column=2, end_row=crit_row, end_column=7)
    ws.row_dimensions[crit_row].height = 45
    ws.cell(row=info_row, column=1, value="ANÁLISIS").font = Font(bold=True)
    ws.cell(row=info_row, column=2,
            value=f"{ranking['de_hoy']} notas de hoy comparadas ({ranking['candidatas']} candidatas) · Motor: {ranking['fuente']}")
    ws.merge_cells(start_row=info_row, start_column=2, end_row=info_row, end_column=7)

    for col, width in (("C", 28), ("D", 60), ("E", 20), ("F", 18), ("G", 75)):
        ws.column_dimensions[col].width = width


MEDIO_POR_HOST = {"eltiempo.com": "El Tiempo", "portafolio.co": "Portafolio"}


def _compass_section(url: str) -> str:
    parts = [p for p in urllib.parse.urlsplit(url).path.split("/") if p][:-1][:2]
    return " / ".join(p.replace("-", " ").capitalize() for p in parts) or "Portada"


def _fill_marfeel_sheet(wb, compass: list[dict], rankings: list[dict]) -> int:
    """Hoja 'Métricas Marfeel': notas publicadas HOY con su audiencia del día. Devuelve cuántas filas escribe."""
    from openpyxl.formatting.rule import DataBarRule
    now = datetime.now(COLOMBIA_TZ)
    today = now.strftime("%Y-%m-%d")
    puestos = {}
    for r in rankings:
        for art in r.get("items", []):
            puestos[_story_key(art.get("url_original") or art.get("art_url", ""))] = f"{r['medio']} #{art['ranking']}"

    rows = []
    for a in compass:
        if not (a.get("publish_time") or "").startswith(today):
            continue
        host = urllib.parse.urlsplit(a["url"]).netloc.lower().replace("www.", "")
        medio = MEDIO_POR_HOST.get(host)
        if medio:
            rows.append((medio, a))
    rows.sort(key=lambda x: -x[1]["pageviews"])

    ws = wb.create_sheet("Métricas Marfeel")
    headers = ["#", "Medio", "Título", "Sección", "Publicada", "Autores", "Vistas hoy", "Usuarios hoy",
               "Lectores ahora", "Lectura media (s)", "RFV", "% Buscadores", "% Redes", "% Directo",
               "% Interno", "Temas del Día", "URL"]
    widths = [5, 12, 70, 24, 10, 28, 12, 13, 13, 12, 8, 12, 10, 10, 10, 15, 60]
    thin = Side(style="thin", color="C9D5E3")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title = ws.cell(row=1, column=1, value="MÉTRICAS MARFEEL: NOTAS PUBLICADAS HOY")
    title.font = Font(bold=True, size=14, color="FFFFFF")
    title.fill = PatternFill("solid", fgColor="0F1B2D")
    ws.row_dimensions[1].height = 24
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    note = ws.cell(row=2, column=1, value=(
        f"Datos de Marfeel Compass tomados el {now:%d/%m/%Y} a las {now:%I:%M %p}. Solo notas publicadas el "
        f"{now:%d/%m/%Y}, entre las ~300 más vistas del día en Compass. Vistas, usuarios y fuentes son el "
        "acumulado de hoy; 'Lectores ahora' es el momento de la consulta."))
    note.font = Font(italic=True, size=10, color="3E4D5E")
    note.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[2].height = 30

    for col, (h, w) in enumerate(zip(headers, widths), 1):
        c = ws.cell(row=3, column=col, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B2E4A")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[3].height = 30

    for i, (medio, a) in enumerate(rows, 1):
        r = i + 3
        pct = a.get("mediums_pct") or {}
        puesto = puestos.get(_story_key(a["url"]), "")
        values = [i, medio, a["title"], _compass_section(a["url"]), (a.get("publish_time") or "")[11:16],
                  ", ".join(a.get("authors") or []), a["pageviews"], a.get("users_today"), a.get("users_now"),
                  a.get("engagement_s"), a.get("rfv"), pct.get("search", 0), pct.get("social", 0),
                  pct.get("direct", 0), pct.get("internal", 0), puesto, a["url"]]
        for col, v in enumerate(values, 1):
            c = ws.cell(row=r, column=col, value=v)
            c.border = Border(bottom=thin)
            c.alignment = Alignment(vertical="center", wrap_text=col in (3, 6))
            if i % 2 == 0:
                c.fill = PatternFill("solid", fgColor="EEF1F4")
            if col in (7, 8, 9):
                c.number_format = "#,##0"
        ws.cell(row=r, column=3).hyperlink = a["url"]
        ws.cell(row=r, column=3).font = Font(color="1F57B8", underline="single")
        if puesto:
            ws.cell(row=r, column=16).font = Font(bold=True, color="B45309")

    if rows:
        last = len(rows) + 3
        ws.conditional_formatting.add(f"G4:G{last}", DataBarRule(start_type="min", end_type="max", color="3D7BE0"))
        ws.conditional_formatting.add(f"I4:I{last}", DataBarRule(start_type="min", end_type="max", color="F2B807"))
        ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{last}"
    else:
        ws.cell(row=4, column=1, value="Compass no tenía notas publicadas hoy entre las más vistas.")
    ws.freeze_panes = "D4"
    return len(rows)


def export_temas_del_dia(rankings: list[dict], work_dir: str, compass: list[dict] | None = None) -> str | None:
    """Guarda 'TEMAS DEL DÍA.xlsx' en dist con una hoja por medio (8 puestos cada una).
    `rankings` es la lista que devuelve select_temas_del_dia para cada medio."""
    rankings = [r for r in rankings if r]
    if not rankings:
        print("\n[!] No hay rankings para generar Temas del Día.")
        return None

    base_dir, dist_dir = resolve_dirs()
    target_file = os.path.join(dist_dir, "TEMAS DEL DÍA.xlsx")

    # Plantilla limpia primero (empaquetada en el .exe o la del proyecto); la salida anterior es el último recurso.
    template_candidates = []
    bundle_dir = getattr(sys, "_MEIPASS", None)
    if bundle_dir:
        template_candidates.append(os.path.join(bundle_dir, "TEMAS DEL DÍA.xlsx"))
    for folder in (base_dir, work_dir, dist_dir):
        template_candidates += [os.path.join(folder, "TEMAS DEL DÍA.xlsx"), os.path.join(folder, "TEMAS DEL DIA.xlsx")]
    template_file = next((c for c in template_candidates if os.path.exists(c)), None)

    try:
        wb = openpyxl.load_workbook(template_file) if template_file else _new_temas_workbook()
        base_ws = wb.worksheets[0]
        for extra in wb.worksheets[1:]:
            wb.remove(extra)
        sheets = [base_ws] + [wb.copy_worksheet(base_ws) for _ in rankings[1:]]
        for ws, ranking in zip(sheets, rankings):
            ws.title = ranking["medio"][:31]
            _fill_temas_sheet(ws, ranking)
        filas_marfeel = _fill_marfeel_sheet(wb, compass, rankings) if compass else 0
        wb.active = 0

        wb.save(target_file)
        if base_dir and os.path.abspath(base_dir) != os.path.abspath(dist_dir):
            try:
                shutil.copy2(target_file, os.path.join(base_dir, os.path.basename(target_file)))
            except Exception:
                pass
        resumen = ", ".join(f"{r['medio']} ({len(r['items'])})" for r in rankings)
        print(f"\n[LISTO] Guardado 'TEMAS DEL DÍA.xlsx' con el Top {TEMAS_TOTAL} de: {resumen}.")
        if filas_marfeel:
            print(f"   Hoja 'Métricas Marfeel': {filas_marfeel} notas publicadas hoy con su audiencia del día.")
        return target_file
    except PermissionError:
        print("\n[ERROR CRÍTICO] 'TEMAS DEL DÍA.xlsx' en dist está abierto en Excel. Ciérrelo para actualizar.")
        return None
    except Exception as e:
        print(f"\n[ERROR] Falló la exportación de Temas del Día: {e}")
        return None


def _request_with_retry(url: str, tries: int = 3, timeout: int = 15) -> requests.Response | None:
    """GET con reintentos ante fallos transitorios de red (timeout, 5xx, 408)."""
    for attempt in range(1, tries + 1):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=timeout)
            resp.raise_for_status()
            return resp
        except requests.RequestException:
            if attempt >= tries:
                return None
            time.sleep(1.0 * attempt)
    return None


def inspect_article_page(article_url: str, check_paywall: bool = False) -> tuple[bool, str | None]:
    """Descarga e inspecciona la página del artículo:
    1. Si check_paywall=True, verifica si es exclusivo para suscriptores (solo El Tiempo).
    2. Extrae la fecha exacta de publicación original de la nota (article:published_time, datePublished, etc.).
    Devuelve (es_suscriptor, fecha_publicacion_iso)."""
    try:
        resp = _request_with_retry(article_url, tries=2, timeout=12)
        if resp is None:
            return False, None
        html_content = resp.text
        lower_html = html_content.lower()
        
        # 1. Verificación de Paywall si se solicita (solo El Tiempo)
        is_sub = False
        if check_paywall:
            EXACT_MATCHES = [
                'content="csuscriptor-modal"',
                'content="exclusivo suscriptores"',
                '"premium": true', '"premium":true',
                'isrestricted":true'
            ]
            for match in EXACT_MATCHES:
                if match in lower_html:
                    is_sub = True
                    break
                    
            if not is_sub and BeautifulSoup is not None:
                soup = BeautifulSoup(html_content, "html.parser")
                article_tag = soup.find("article")
                
                if article_tag:
                    header = article_tag.find("header") or article_tag
                    SUBSCRIBER_CLASSES = [
                        "badge-premium", "badge-subscriber", "premium-badge", "paywall"
                    ]
                    for css_class in SUBSCRIBER_CLASSES:
                        if header.find(class_=lambda c: c and css_class in c.lower()):
                            is_sub = True
                            break
                            
                    if not is_sub:
                        PAYWALL_ATTRS = ["data-premium", "data-paywall"]
                        for attr in PAYWALL_ATTRS:
                            if header.find(attrs={attr: True}):
                                is_sub = True
                                break
                            
                    if not is_sub:
                        for tag in header.find_all(["span", "div", "label"]):
                            tag_class = str(tag.get("class", "")).lower()
                            if tag.get_text(strip=True) == "ET" and ("badge" in tag_class or "label" in tag_class):
                                is_sub = True
                                break

        # 2. Extracción de fecha exacta original de publicación (article:published_time)
        pub_exact = None
        if BeautifulSoup is not None:
            soup_pub = BeautifulSoup(html_content, "html.parser")
            
            # A. Meta tags estándar de fecha de publicación
            meta_candidates = [
                ("meta", {"property": "article:published_time"}),
                ("meta", {"name": "article:published_time"}),
                ("meta", {"property": "og:article:published_time"}),
                ("meta", {"itemprop": "datePublished"}),
                ("meta", {"name": "date"}),
                ("meta", {"name": "DC.date.issued"}),
            ]
            for tag_name, attrs in meta_candidates:
                meta_tag = soup_pub.find(tag_name, attrs=attrs)
                if meta_tag and meta_tag.get("content"):
                    val = meta_tag["content"].strip()
                    if val:
                        pub_exact = val
                        break

            # B. JSON-LD datePublished (schema.org NewsArticle)
            if not pub_exact:
                for s in soup_pub.find_all("script", type="application/ld+json"):
                    try:
                        data = json.loads(s.string)
                        if isinstance(data, dict):
                            val = data.get("datePublished")
                            if val:
                                pub_exact = str(val).strip()
                                break
                        elif isinstance(data, list):
                            for item in data:
                                if isinstance(item, dict) and item.get("datePublished"):
                                    pub_exact = str(item["datePublished"]).strip()
                                    break
                            if pub_exact:
                                break
                    except Exception:
                        pass

            # C. Etiqueta <time datetime="...">
            if not pub_exact:
                time_tag = soup_pub.find("time", attrs={"datetime": True})
                if time_tag and time_tag.get("datetime"):
                    pub_exact = time_tag["datetime"].strip()

            # D. Elemento HTML con clase de fecha del autor (El Tiempo / Portafolio)
            if not pub_exact:
                fecha_el = soup_pub.find(class_=lambda c: c and "fecha" in c)
                if fecha_el:
                    txt = fecha_el.get_text(strip=True)
                    if "actualizado" in txt.lower():
                        txt = re.split(r'actualizado', txt, flags=re.IGNORECASE)[0].strip()
                    if txt:
                        pub_exact = txt

        # E. Fallback por expresiones regulares directas en el HTML
        if not pub_exact:
            regex_candidates = [
                r'property=["\'](?:article:published_time|og:article:published_time)["\']\s+content=["\']([^"\']+)["\']',
                r'content=["\']([^"\']+)["\']\s+property=["\'](?:article:published_time|og:article:published_time)["\']',
                r'"datePublished"\s*:\s*["\']([^"\']+)["\']',
                r'name=["\'](?:article:published_time|date|DC\.date\.issued)["\']\s+content=["\']([^"\']+)["\']',
                r'content=["\']([^"\']+)["\']\s+name=["\'](?:article:published_time|date|DC\.date\.issued)["\']',
            ]
            for pattern in regex_candidates:
                m = re.search(pattern, html_content, re.IGNORECASE)
                if m:
                    pub_exact = m.group(1).strip()
                    break

        return is_sub, pub_exact

    except Exception:
        return False, None


def is_subscriber_only(article_url: str) -> bool:
    """Verifica si un artículo de El Tiempo es exclusivo para suscriptores."""
    is_sub, _ = inspect_article_page(article_url, check_paywall=True)
    return is_sub


# ─────────────────────────────────────────────
# SCRAPING
# ─────────────────────────────────────────────


def _parse_feed_items(feed_url: str) -> tuple[list[dict], str | None]:
    """Descarga un feed RSS y devuelve (items normalizados del más reciente al más antiguo, error).
    El error es un texto corto si el feed no se pudo leer; en ese caso la lista viene vacía."""
    resp = _request_with_retry(feed_url)
    if resp is None:
        return [], "Omitido (No accesible o no existe el feed)."

    try:
        root = ET.fromstring(resp.content)
    except ET.ParseError:
        return [], "XML invalido."

    items = root.findall(".//item")
    if not items:
        return [], "Feed vacío."

    def _get_text(element) -> str:
        if element is not None and isinstance(element.text, str):
            val: str = element.text
            return val.strip()
        return ""

    parsed_items = []
    
    for item in items:
        link_el = item.find("link")
        art_url = _get_text(link_el)
        if not art_url:
            guid_el = item.find("guid")
            art_url = _get_text(guid_el)

        if art_url and not art_url.startswith(("http://", "https://")):
            # Resolver enlaces relativos usando el feed como base
            art_url = urllib.parse.urljoin(feed_url, art_url)

        if not art_url:
            continue
            
        title_el = item.find("title")
        titulo_raw = _get_text(title_el)

        pub_el = item.find("pubDate")
        pub_str = _get_text(pub_el)
        fecha, hora, timestamp = parse_pubdate(pub_str)

        desc_el = item.find("description")
        resumen = _get_text(desc_el)

        cat_el = item.find("category")
        cat_raw = _get_text(cat_el)
        
        parsed_items.append({
            "art_url": art_url,
            "titulo_raw": titulo_raw,
            "fecha": fecha,
            "hora": hora,
            "timestamp": timestamp,
            "resumen": resumen,
            "cat_raw": cat_raw
        })

    # Ordenar chronológicamente descendente para asegurar que el primero es el más reciente
    parsed_items.sort(key=lambda x: x["timestamp"], reverse=True)
    return parsed_items, None


def _noise_reason(item_data: dict) -> str | None:
    """Devuelve el motivo si el ítem no es una nota publicable (opinión, video, podcast, galería...)."""
    cat_check = str(item_data.get("cat_raw", "") or "").lower()
    url_check = str(item_data.get("art_url", "") or "").lower()
    titulo_check = str(item_data.get("titulo_raw", "") or "").lower()

    if "opinion" in cat_check or "opinión" in cat_check or "/opinion/" in url_check:
        return "Opinión"
    if "/video/" in url_check or "/videos/" in url_check:
        return "Video"
    if "/podcast/" in url_check or "/podcasts/" in url_check:
        return "Podcast"
    if re.match(r'^(video|fotos|galería|podcast|en vivo|en directo)\s*[:\-]', titulo_check):
        return "formato no válido"
    return None


def fetch_top_article(feed_url: str, label: str, url_base: str, seen: SeenNotes, check_paywall: bool = False,
                      audiencia: dict | None = None) -> dict | None:
    """Extrae el primer articulo valido de un feed RSS (el mas reciente; con Marfeel, la nota fresca
    que más lectores está atrayendo) que no esté usado ni reservado por otra sección.
    Si check_paywall=True, verifica que no sea exclusivo para suscriptores."""
    print(f"\n>> [{label}] Buscando en {feed_url}")
    parsed_items, error = _parse_feed_items(feed_url)
    if error:
        print(f"   [!] {error}")
        return None

    parsed_items = _order_by_momentum(parsed_items, audiencia)
    for item_data in parsed_items:
        art_url = item_data["art_url"]

        if art_url in seen:
            continue

        # Bug 6 fix: filtrar opinión, videos y podcasts en AMBOS medios
        noise = _noise_reason(item_data)
        if noise:
            seen.mark(art_url)
            print(f"   [!] Omitido ({noise}): {item_data['titulo_raw'][:60]}")
            continue

        # Reservar la nota ANTES de inspeccionarla: otra sección que la tenga en su feed (o una nota del
        # mismo hecho con otra URL) pasa a su siguiente candidata en vez de repetirla.
        motivo = seen.claim(art_url, item_data["titulo_raw"])
        if motivo:
            print(f"   [i] Se salta ({motivo}): {item_data['titulo_raw'][:60]}")
            continue

        # Inspeccionar artículo para paywall y para extraer fecha exacta de publicación original
        is_sub, pub_exact = inspect_article_page(art_url, check_paywall=check_paywall)
        if check_paywall and is_sub:
            file_name_part = str(art_url.split('/')[-1])
            print(f"   [!] Omitido (Solo para suscriptores): {file_name_part[:60]}")
            seen.reject(art_url)
            continue

        if pub_exact:
            f_exact, h_exact, ts_exact = parse_pubdate(pub_exact)
            item_data["fecha"] = f_exact
            item_data["hora"] = h_exact
            item_data["timestamp"] = ts_exact

        # Mapeo por defecto o nombre del label
        categoria = label
        if label == "Opinion":
            cat_map = {"Columnistas": "Opinion", "Editorial": "Opinion", "Cartas": "Opinion", "Caricaturas": "Opinion"}
            categoria = cat_map.get(item_data["cat_raw"], label)
        titulo_3 = clean_and_format_title(item_data["titulo_raw"])

        medio_name = "El Tiempo" if "eltiempo" in url_base.lower() else "Portafolio"
        article_data = {
            "titulo_3":     titulo_3,
            "titulo_raw":   item_data["titulo_raw"],
            "url_original": art_url,
            "categoria":    categoria,
            "fecha":        item_data["fecha"],
            "hora":         item_data["hora"],
            "timestamp":    item_data["timestamp"],
            "resumen":      item_data["resumen"],
            "medio":        medio_name,
            "source_name":  medio_name,
        }
        # Bug 4 fix: habilitar analyze_with_groq para AMBOS medios (El Tiempo y Portafolio)
        ai_analysis = analyze_with_groq(article_data)
        if ai_analysis:
            if ai_analysis.get("titulo_flowcard"):
                article_data["titulo_3"] = ai_analysis["titulo_flowcard"]
                titulo_3 = article_data["titulo_3"]
            article_data.update(ai_analysis)
        else:
            heuristic_analysis = analyze_seo_potential(article_data)
            heuristic_analysis["analysis_source"] = "Heuristico"
            article_data.update(heuristic_analysis)

        mf = audiencia.get(_story_key(art_url)) if audiencia else None
        article_data["eleccion"] = "marfeel" if mf else ("reciente" if audiencia else "sin_marfeel")
        if mf:
            article_data["mf_users"] = mf["users_now"]
            article_data["mf_pageviews"] = mf["pageviews"]
        # Por qué se eligió: datos de Marfeel o, si no los hay, que es la nota más reciente (web y .exe).
        article_data["motivo_ranking"] = _flowcard_choice_label(article_data)[0]
        extra = f" | Marfeel: {mf['users_now']} lectores ahora, {mf['pageviews']} vistas hoy" if mf else ""
        print(f"   OK -> \"{titulo_3}\" | {item_data['fecha']} {item_data['hora']}{extra}")
        return article_data

    print(f"   [!] Omitido (Todos los artículos de esta categoría ya fueron agregados o descartados).")
    return None


def _flowcard_is_repeat(art: dict, chosen: list[dict]) -> bool:
    """Última verificación antes del Excel: misma nota (por clave) o mismo hecho que una ya elegida."""
    key, title = _story_key(art["url_original"]), art["titulo_raw"]
    for other in chosen:
        if key == _story_key(other["url_original"]) or _norm_title(title) == _norm_title(other["titulo_raw"]) \
                or _similar_titles(title, other["titulo_raw"]):
            print(f"   [!] Omitido (repetida con «{other['titulo_raw'][:50]}»): {title[:60]}")
            return True
    return False


def fetch_top_from_group(feed_urls: list, label: str, url_base: str, seen: SeenNotes, check_paywall: bool = False,
                         audiencia: dict | None = None) -> dict | None:
    """Busca en multiples feeds RSS y devuelve el articulo mas reciente no repetido.
    Usado para las categorias agrupadas de Portafolio. Cada feed reserva su candidata (así dos feeds
    del grupo no proponen la misma nota) y al final se liberan las que no ganaron, para que otros
    grupos puedan usarlas."""
    candidates = []
    for feed_url in feed_urls:
        art = fetch_top_article(feed_url, label, url_base, seen, check_paywall=check_paywall,
                                audiencia=audiencia)
        if art:
            candidates.append(art)

    if not candidates:
        return None

    # Ordenar por fecha+hora descendente y devolver el mas reciente
    candidates.sort(key=lambda x: x.get("timestamp", 0), reverse=True)
    candidates = _order_by_momentum(candidates, audiencia, url_field="url_original")
    winner = candidates[0]
    for art in candidates[1:]:
        seen.release(art["url_original"])
    return winner


# ─────────────────────────────────────────────
# EXCEL - DISEÑO Y EXPORTACIÓN
# ─────────────────────────────────────────────

def thin_border():
    s = Side(style="thin", color="B0BEC5")
    return Border(left=s, right=s, top=s, bottom=s)

def _miles(n) -> str:
    return f"{int(n or 0):,}".replace(",", ".")


def _flowcard_choice_label(art: dict) -> tuple[str, str]:
    """Texto y color de la columna ELEGIDA POR del Excel de Flowcards."""
    eleccion = art.get("eleccion")
    if eleccion == "marfeel":
        return (f"Marfeel: {_miles(art.get('mf_users'))} lectores ahora, "
                f"{_miles(art.get('mf_pageviews'))} vistas hoy", "1B5E20")
    if eleccion == "reciente":
        return "Más reciente (sin datos en Marfeel)", "616161"
    return "Más reciente (Marfeel no disponible)", "9E9E9E"


def export_to_excel(articles: list, output_path: str, book_name: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = book_name
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 25

    is_el_tiempo = book_name == "El Tiempo"
    # "URL SIN AMP" se conserva como encabezado: flowcards_marfeel.py lo usa para leer las URLs.
    encabezados = ["✔", "Titulo", "URL SIN AMP", "CATEGORÍA", "Fecha", "Resumen"]
    if is_el_tiempo:
        encabezados.extend(["POTENCIAL", "PUNTAJE SEO", "MOTIVO SEO", "KEYWORD", "FUENTE ANALISIS"])
    encabezados.append("ELEGIDA POR")
    col_eleccion = len(encabezados)

    hdr_fill = PatternFill("solid", fgColor="000000")
    hdr_font = Font(name="Century Gothic", bold=True, color="FFFFFF", size=11)
    hdr_align = Alignment(horizontal="center", vertical="center")

    for col, texto in enumerate(encabezados, 1):
        cell = ws.cell(row=1, column=col, value=texto)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = hdr_align
        cell.border = thin_border()

    last_column = get_column_letter(len(encabezados))
    ws.auto_filter.ref = f"A1:{last_column}1"

    fill_a = PatternFill("solid", fgColor="EEF2FA")
    fill_b = PatternFill("solid", fgColor="FFFFFF")

    if is_el_tiempo:
        sorted_arts = sorted(
            articles,
            key=lambda x: (x.get("seo_score", 0), x.get("timestamp", 0)),
            reverse=True,
        )
    else:
        sorted_arts = sorted(articles, key=lambda x: x.get("timestamp", 0), reverse=True)
    last_row = len(sorted_arts) + 1

    for r, art in enumerate(sorted_arts, 2):
        relleno = fill_a if r % 2 == 0 else fill_b
        fecha_hora = f"{art['fecha']}  {art['hora']}"

        ca = ws.cell(row=r, column=1, value="")
        ca.border = thin_border()
        ca.fill = relleno
        ca.font = Font(name="Century Gothic", bold=True, size=14, color="1B5E20")
        ca.alignment = Alignment(horizontal="center", vertical="center")

        cb = ws.cell(row=r, column=2, value=art["titulo_3"])
        cb.border = thin_border()
        cb.fill = relleno
        cb.font = Font(name="Century Gothic", bold=True, size=11)
        cb.alignment = Alignment(horizontal="left", vertical="center")

        cc = ws.cell(row=r, column=3, value=art["url_original"])
        cc.border = thin_border()
        cc.fill = relleno
        cc.alignment = Alignment(horizontal="left", vertical="center")
        if art["url_original"]:
            cc.hyperlink = art["url_original"]
            cc.font = Font(name="Century Gothic", color="0277BD", underline="single", size=10)
        else:
            cc.font = Font(name="Century Gothic", size=10)

        cat_color = CATEGORY_COLORS.get(art["categoria"], "424242")
        cd = ws.cell(row=r, column=4, value=art["categoria"])
        cd.border = thin_border()
        cd.fill = relleno
        cd.font = Font(name="Century Gothic", bold=True, color=cat_color, size=11)
        cd.alignment = Alignment(horizontal="center", vertical="center")

        ce = ws.cell(row=r, column=5, value=fecha_hora)
        ce.border = thin_border()
        ce.fill = relleno
        ce.font = Font(name="Century Gothic", size=10)
        ce.alignment = Alignment(horizontal="center", vertical="center")

        # Columna Resumen
        cg = ws.cell(row=r, column=6, value=art.get("resumen", ""))
        cg.border = thin_border()
        cg.fill = relleno
        cg.font = Font(name="Century Gothic", size=9, color="424242")
        cg.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        if is_el_tiempo:
            seo_level = art.get("seo_level", "N/D")
            seo_score = art.get("seo_score", 0)
            seo_reason = art.get("seo_reason", "")

            level_color = "2E7D32"
            if seo_level == "Alto":
                level_color = "1565C0"
            elif seo_level == "Medio":
                level_color = "EF6C00"
            elif seo_level == "Bajo":
                level_color = "6D4C41"

            ch = ws.cell(row=r, column=7, value=seo_level)
            ch.border = thin_border()
            ch.fill = relleno
            ch.font = Font(name="Century Gothic", bold=True, size=10, color=level_color)
            ch.alignment = Alignment(horizontal="center", vertical="center")

            ci = ws.cell(row=r, column=8, value=seo_score)
            ci.border = thin_border()
            ci.fill = relleno
            ci.font = Font(name="Century Gothic", bold=True, size=10)
            ci.alignment = Alignment(horizontal="center", vertical="center")

            cj = ws.cell(row=r, column=9, value=seo_reason)
            cj.border = thin_border()
            cj.fill = relleno
            cj.font = Font(name="Century Gothic", size=9, color="424242")
            cj.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            ck = ws.cell(row=r, column=10, value=art.get("keyword_objetivo", ""))
            ck.border = thin_border()
            ck.fill = relleno
            ck.font = Font(name="Century Gothic", size=9, color="424242")
            ck.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            cl = ws.cell(row=r, column=11, value=art.get("analysis_source", "Heuristico"))
            cl.border = thin_border()
            cl.fill = relleno
            cl.font = Font(name="Century Gothic", bold=True, size=9, color="424242")
            cl.alignment = Alignment(horizontal="center", vertical="center")

        texto_eleccion, color_eleccion = _flowcard_choice_label(art)
        cm = ws.cell(row=r, column=col_eleccion, value=texto_eleccion)
        cm.border = thin_border()
        cm.fill = relleno
        cm.font = Font(name="Century Gothic", bold=True, size=9, color=color_eleccion)
        cm.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    dv = DataValidation(
        type="list",
        formula1='" ,✔"',
        allow_blank=True,
        showDropDown=False,
    )
    dv.prompt = "Escribe ✔ para marcar"
    dv.promptTitle = "Marcar artículo"
    dv.error = "Solo se permite el signo: ✔ o celda vacía"
    dv.errorTitle = "Valor no válido"

    if last_row >= 2:
        dv.add(f"A2:A{last_row}")
        ws.add_data_validation(dv)

        green_fill = PatternFill("solid", fgColor="C8E6C9")
        green_font_bold = Font(name="Century Gothic", bold=True, color="1B5E20", size=11)
        rule = FormulaRule(
            formula=['LEN(TRIM($A2))>0'],
            fill=green_fill,
            font=green_font_bold,
        )
        ws.conditional_formatting.add(f"A2:{last_column}{last_row}", rule)

    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 60
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 22
    ws.column_dimensions["F"].width = 55   # Resumen
    if is_el_tiempo:
        ws.column_dimensions["G"].width = 16
        ws.column_dimensions["H"].width = 14
        ws.column_dimensions["I"].width = 42
        ws.column_dimensions["J"].width = 24
        ws.column_dimensions["K"].width = 18
    ws.column_dimensions[get_column_letter(col_eleccion)].width = 34

    try:
        wb.save(output_path)
        print(f"\n[LISTO] Guardado con éxito el libro: {output_path}")
        # Sincronizar también en base_dir si es diferente de dist_dir
        base_dir, dist_dir = resolve_dirs()
        if base_dir and os.path.abspath(base_dir) != os.path.abspath(dist_dir):
            try:
                base_target = os.path.join(base_dir, os.path.basename(output_path))
                shutil.copy2(output_path, base_target)
            except Exception:
                pass
    except PermissionError:
        print(f"\n[ERROR CRÍTICO] Microsoft Excel tiene abierto el archivo '{book_name}.xlsx'.")
        print("POR FAVOR CIERRE EL EJECUTABLE DE EXCEL O EL ARCHIVO E INICIE LA BÚSQUEDA NUEVAMENTE.")
        raise RuntimeError(f"El archivo {book_name}.xlsx está abierto o bloqueado. Ciérrelo primero.")


# ─────────────────────────────────────────────
# BLOQUE PRINCIPAL
# ─────────────────────────────────────────────

def run_scraper_selected(selected_sources=None, process_type: str = "both", extra_history=None):
    if not selected_sources:
        selected_sources = ["El Tiempo", "Portafolio"]

    run_flowcards = process_type in ("flowcards", "both")
    run_temas = process_type in ("temas_del_dia", "both")

    run_el_tiempo = "El Tiempo" in selected_sources
    run_portafolio = "Portafolio" in selected_sources

    if hasattr(sys.stdout, "buffer"):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

    print("=" * 60)
    print("  FLOWCATS v2.0 - Generador de Noticias & Radar Editorial")
    print(f"  Fecha: {datetime.now().strftime('%Y-%m-%d %I:%M %p')}")
    print(f"  Modo de Proceso: {process_type.upper()} | Fuentes: {', '.join(selected_sources)}")
    print("=" * 60)

    if not get_groq_api_key():
        print("\n[!] No se encontró GROQ_API_KEY — los titulares se generarán en MODO HEURÍSTICO (sin IA).")

    temas_media = [m for m in ("El Tiempo", "Portafolio") if m in selected_sources] if run_temas else []
    TEMAS_STEPS = 3  # reunir notas, ranking, verificación

    total_tasks = 0
    if run_flowcards and run_el_tiempo:
        total_tasks += sum(len(config["feeds"]) for config in SITES.values())
    if run_flowcards and run_portafolio:
        total_tasks += len(PORTAFOLIO_CONFIG.get("feeds_grouped", {}))
    total_tasks += TEMAS_STEPS * len(temas_media)
    if total_tasks == 0:
        print(f"\n[!] No se seleccionó ningún medio para procesar.")
        return {"El Tiempo": [], "Portafolio": [], "top": []}

    current_task = 0
    # PyInstaller one-file: sys.frozen=True y sys.executable → el .exe real en dist.
    _, dist_dir = resolve_dirs()
    work_dir = os.path.dirname(dist_dir)

    history_file = history_file_path()
    # Un solo registro para toda la corrida: historial de Flowcards anteriores + lo que se elija ahora.
    seen = SeenNotes(read_history_file(history_file))
    if extra_history:
        n = seen.merge(extra_history)
        if n:
            print(f"   Historial: {n} nota(s) ya usadas recordadas por este navegador.")
    if run_flowcards and not _on_render():
        n = seen.merge(pull_history_from_web())
        if n:
            print(f"   Historial: {n} nota(s) ya usadas en la web; no se repetirán.")

    # Marfeel: una sola lectura de Compass para Flowcards y Temas del Día.
    audiencia = load_compass_audience() if (run_flowcards or temas_media) else {}
    if run_flowcards and audiencia:
        print("   Flowcards: en cada sección se prefiere la nota reciente que más lectores tiene ahora en Marfeel.")

    articles = []
    if run_flowcards and run_el_tiempo:
        for site_name, config in SITES.items():
            print(f"\n\n--- INICIANDO EXTRACCIÓN PARA: {site_name} ---")
            out_path = os.path.join(dist_dir, config["output_file"])
            url_base = config["url_base"]
            is_eltiempo = ("eltiempo" in url_base)

            cat_order = list(config["feeds"].items())
            cat_results = {}
            with ThreadPoolExecutor(max_workers=MAX_FETCH_WORKERS) as pool:
                future_map = {
                    pool.submit(fetch_top_article, url, cat_label, url_base, seen, check_paywall=is_eltiempo,
                                audiencia=audiencia): cat_label
                    for cat_label, url in cat_order
                }
                for future in as_completed(future_map):
                    cat_label = future_map[future]
                    current_task += 1
                    try:
                        cat_results[cat_label] = future.result()
                    except Exception as exc:
                        print(f"   [!] Error en feed {cat_label}: {exc}")
                        cat_results[cat_label] = None
                    pct = int((current_task / total_tasks) * 100)
                    print(f"\nEspere un momento, buscando noticias para {site_name} - {cat_label} ({pct}%)")
            for cat_label, _ in cat_order:
                art = cat_results.get(cat_label)
                if art and not _flowcard_is_repeat(art, articles):
                    articles.append(art)

            if articles:
                if run_flowcards:
                    export_to_excel(articles, out_path, site_name)
                    print(f"\n[+] Archivo {site_name}.xlsx generado exitosamente con {len(articles)} Flowcards en carpeta dist.")
            else:
                print(f"\n[!] No se encontró artículos aptos para {site_name}.")

    p_articles = []
    if run_flowcards and run_portafolio:
        print(f"\n\n--- INICIANDO EXTRACCIÓN PARA: Portafolio ---")
        p_config = PORTAFOLIO_CONFIG
        p_out_path = os.path.join(dist_dir, str(p_config["output_file"]))
        p_url_base = str(p_config["url_base"])

        feeds_grouped_dict: dict = p_config.get("feeds_grouped", {})
        for group_label, feed_list in feeds_grouped_dict.items():
            pct = int((current_task / total_tasks) * 100)
            print(f"\nEspere un momento, buscando noticias para Portafolio - {group_label} ({pct}%)")
            art = fetch_top_from_group(feed_list, group_label, p_url_base, seen, check_paywall=False,
                                       audiencia=audiencia)
            current_task += 1
            if art and not _flowcard_is_repeat(art, p_articles):
                p_articles.append(art)

        if p_articles:
            if run_flowcards:
                export_to_excel(p_articles, p_out_path, "Portafolio")
                print(f"\n[+] Archivo Portafolio.xlsx generado exitosamente con {len(p_articles)} Flowcards en carpeta dist.")
        else:
            print(f"\n[!] No se encontraron artículos aptos para Portafolio.")

    # El historial solo registra URLs usadas en Flowcards; Temas del Día no lo consume.
    historial = []
    if run_flowcards:
        try:
            historial = merge_history_file(history_file, seen.urls)
        except Exception as e:
            print(f"\n[!] No se pudo guardar el historial: {e}")
            historial = sorted(seen.urls)
        if push_history_to_web(historial):
            print("   Historial enviado a la web: allí tampoco se repetirán estas notas.")

    # Temas del Día: ranking propio por medio, comparando TODAS las notas del día (8 puestos por medio).
    top_8 = []
    temas_por_medio: dict[str, list] = {}
    if temas_media:
        print(f"\n--- PROCESANDO TEMAS DEL DÍA (Top {TEMAS_TOTAL} por medio con análisis comparativo) ---")
        rankings = []
        progress = {"done": current_task}
        for medio in temas_media:
            def _step(medio=medio):
                progress["done"] += 1
                pct = min(99, int((progress["done"] / total_tasks) * 100))
                print(f"Espere un momento, armando Temas del Día - {medio} ({pct}%)")
            ranking = select_temas_del_dia(medio, on_step=_step, audiencia=audiencia)
            rankings.append(ranking)
            temas_por_medio[medio] = ranking["items"]
            if ranking["items"]:
                print(f"\n   CRITERIO DEL DÍA ({medio}): {ranking['criterio']}")
                for art in ranking["items"]:
                    print(f"   #{art['ranking']} [{len(art['titulo_temas_25'])} chars] \"{art['titulo_temas_25']}\" "
                          f"({', '.join(art['secciones'])} · {art['hora']}) -> {art['motivo_ranking']}")
            top_8.extend(ranking["items"])
        export_temas_del_dia(rankings, dist_dir, compass=list(audiencia.values()))

    print(f"\nEspere un momento, finalizando proceso. (100%)")

    return {
        "El Tiempo": (articles if run_flowcards else temas_por_medio.get("El Tiempo", [])) if run_el_tiempo else [],
        "Portafolio": (p_articles if run_flowcards else temas_por_medio.get("Portafolio", [])) if run_portafolio else [],
        "top": top_8,
        "temas": {r["medio"]: r for r in rankings} if temas_media else {},
        "historial": historial,
    }

import threading
import webbrowser

try:
    import customtkinter as ctk
    from PIL import Image
    HAS_GUI = True
except (ImportError, ModuleNotFoundError):
    ctk = None
    Image = None
    HAS_GUI = False

_PCT_RE = re.compile(r'\(([0-9]+)%\)')
_STAGE_RE = re.compile(r'Espere un momento,\s*(.+?)\s*\(\d+%\)')


class RealtimeLog:
    """Redirige print() a la consola de la GUI (thread-safe vía after) y reporta avance y etapa."""

    def __init__(self, widget, progress_callback, stage_callback=None):
        self.widget = widget
        self.progress_callback = progress_callback
        self.stage_callback = stage_callback

    def write(self, message):
        if not message:
            return
        text = str(message)
        self.widget.after(0, self._insert_text, text)
        stage = _STAGE_RE.search(text)
        if stage and self.stage_callback:
            label = stage.group(1).rstrip(".")
            self.widget.after(0, self.stage_callback, label[:1].upper() + label[1:])
        pct = _PCT_RE.search(text)
        if pct and self.progress_callback:
            self.widget.after(0, self.progress_callback, int(pct.group(1)))

    @staticmethod
    def _tag_for(line):
        s = line.strip()
        if not s:
            return None
        if s.startswith(("[ERROR]", "[!]", "ERROR")) or "Error" in s[:20]:
            return "err"
        if s.startswith("[+]") or "✔" in s or "Guardado" in s:
            return "ok"
        if s.startswith("---") or s.startswith("CRITERIO") or s.startswith("==="):
            return "head"
        if s.startswith("#") or s.startswith("[i]"):
            return "info"
        if s.startswith("Espere un momento"):
            return "dim"
        return None

    def _insert_text(self, message):
        box = self.widget
        box.configure(state="normal")
        for line in message.splitlines(keepends=True):
            tag = self._tag_for(line)
            if tag:
                box.insert("end", line, tag)
            else:
                box.insert("end", line)
        box.see("end")
        box.configure(state="disabled")

    def flush(self):
        pass


_BaseAppClass = ctk.CTk if ctk is not None else object


class FlowcatsApp(_BaseAppClass):
    """Interfaz de escritorio Flowcats: panel de control a la izquierda y resultados a la derecha."""

    APP_VERSION = "v2.1"
    OUTPUT_FILES = (
        ("El Tiempo.xlsx", "Flowcards · El Tiempo", "#60A5FA"),
        ("Portafolio.xlsx", "Flowcards · Portafolio", "#FBBF24"),
        ("TEMAS DEL DÍA.xlsx", "Temas del Día (ambos medios)", "#00FA9A"),
    )

    # Paleta (misma línea editorial que la versión web)
    C_BG0 = "#0B0F19"
    C_BG1 = "#111827"
    C_PANEL = "#161F30"
    C_CARD = "#1A2438"
    C_BORDER = "#22304A"
    C_SPRING = "#00FA9A"
    C_EMERALD = "#10B981"
    C_PAPER = "#F2EEE3"
    C_MUTED = "#94A3B8"
    C_FAINT = "#64748B"
    C_AMBER = "#FBBF24"
    C_BLUE = "#3B82F6"
    C_RED = "#F87171"
    C_DARK_INK = "#070B14"

    F_HEAD = "Century Gothic"
    F_BODY = "Segoe UI"
    F_MONO = "Consolas"

    def __init__(self):
        if not HAS_GUI or ctk is None:
            raise RuntimeError("CustomTkinter / Tkinter no está disponible.")
        super().__init__()
        ctk.set_appearance_mode("dark")

        self.title(f"Flowcats {self.APP_VERSION} — Sala de Redacción Automatizada")
        self.geometry("1200x800")
        self.minsize(1040, 680)
        self.configure(fg_color=self.C_BG0)
        self._set_window_icon()

        self.running = False
        self.started_at = None
        self.last_result = None
        self.temas_medio = None
        self.wrap_labels = []
        self.original_stdout = sys.stdout

        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._build_sidebar()
        self._build_main()
        self._build_statusbar()

        self.refresh_analysis_status()
        self.check_generated_files()
        self.on_config_change()
        self._show_empty_states()

        self.bind("<Control-Return>", lambda e: self.start_thread())
        self.bind("<F5>", lambda e: self.start_thread())
        self.bind("<Control-l>", lambda e: self.clear_logs())

    # ───────────────────────── helpers de construcción ─────────────────────────
    def _asset_path(self, name):
        base = sys._MEIPASS if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))  # type: ignore[attr-defined]
        return os.path.join(base, name)

    def _set_window_icon(self):
        try:
            from PIL import ImageTk
            path = self._asset_path("logo_flowcats.png")
            if os.path.exists(path):
                self._icon_img = ImageTk.PhotoImage(Image.open(path).resize((64, 64)))
                self.after(250, lambda: self.iconphoto(False, self._icon_img))
        except Exception:
            pass

    def _section(self, parent, text):
        ctk.CTkLabel(parent, text=text, font=(self.F_MONO, 10, "bold"),
                     text_color=self.C_FAINT).pack(anchor="w", padx=18, pady=(12, 4))

    def _option_card(self, parent, var, title, desc, color, hover, cell=None):
        card = ctk.CTkFrame(parent, fg_color=self.C_PANEL, corner_radius=8,
                            border_width=1, border_color=self.C_BORDER)
        if cell is None:
            card.pack(fill="x", padx=14, pady=3)
        else:
            card.grid(row=0, column=cell, sticky="ew", padx=(0, 3) if cell == 0 else (3, 0))
        chk = ctk.CTkCheckBox(card, text=title, variable=var, font=(self.F_BODY, 13, "bold"),
                              fg_color=color, hover_color=hover, text_color=self.C_PAPER,
                              border_color=self.C_FAINT, checkbox_width=20, checkbox_height=20,
                              corner_radius=5, command=self.on_config_change)
        chk.pack(anchor="w", padx=12, pady=(9, 0 if desc else 9))
        if desc:
            ctk.CTkLabel(card, text=desc, font=(self.F_BODY, 11), text_color=self.C_MUTED,
                         justify="left", anchor="w", wraplength=250).pack(anchor="w", padx=(42, 10), pady=(0, 8))
        card.bind("<Button-1>", lambda e, c=chk: c.toggle())
        return chk

    def _refresh_marfeel_label(self):
        try:
            import marfeel_compass
            path = marfeel_compass.find_session_file()
        except ImportError:
            self.mf_label.configure(text="No disponible en esta versión.")
            self.btn_mf.configure(state="disabled")
            self.btn_mf_web.configure(state="disabled")
            return
        estado = marfeel_compass.token_status()
        if estado["connected"]:
            vence = datetime.fromtimestamp(estado["expires_at"]).strftime("%d/%m")
            self.mf_label.configure(text=f"Conectado. El acceso vale hasta el {vence} y se renueva solo.",
                                    text_color=self.C_MUTED)
        elif path:
            self.mf_label.configure(text="Sesión guardada; el acceso se renueva en la próxima búsqueda.",
                                    text_color=self.C_MUTED)
        else:
            self.mf_label.configure(text="Sin sesión: el ranking no usa audiencia real.", text_color=self.C_AMBER)
        self.btn_mf_web.configure(state="normal" if (estado["connected"] or path) else "disabled")

    def marfeel_send_to_web(self):
        """Envía el acceso de Marfeel a la versión web, para usarla desde cualquier dispositivo."""
        import marfeel_compass
        url, key = marfeel_web_link()
        if not key:
            dialog = ctk.CTkInputDialog(
                title="Vincular la versión web",
                text=("Escribe la clave de vinculación: la misma que pusiste en Render\n"
                      "como variable MARFEEL_LINK_KEY. Se guarda en este equipo."))
            key = (dialog.get_input() or "").strip()
            if not key:
                return
            save_env_value("MARFEEL_LINK_KEY", key)
        self.btn_mf_web.configure(state="disabled", text="Enviando…")
        self.mf_web_label.configure(text=f"Conectando con {url.split('//')[-1]} (puede tardar si estaba dormida)…",
                                    text_color=self.C_PAPER)

        def work():
            try:
                if not marfeel_compass.load_token():
                    marfeel_compass.renew_token()
                data = marfeel_compass.send_token_to_web(url, key)
                msg, color = f"Web conectada a Marfeel hasta el {data.get('expires', '?')}.", self.C_SPRING
            except Exception as exc:
                msg, color = f"No se pudo: {exc}", self.C_AMBER
                if "clave" in str(exc).lower():
                    save_env_value("MARFEEL_LINK_KEY", "")  # la próxima vez vuelve a pedirla

            def done():
                self.btn_mf_web.configure(state="normal", text="Enviar a la web")
                self.mf_web_label.configure(text=msg, text_color=color)
                self._refresh_marfeel_label()
            self.after(0, done)
        threading.Thread(target=work, daemon=True).start()

    def marfeel_login(self):
        """Abre Marfeel para iniciar sesión (sin bloquear la ventana) y guarda la sesión."""
        import marfeel_compass
        self.btn_mf.configure(state="disabled", text="Esperando…")
        self.mf_label.configure(text="Inicia sesión en la ventana de Marfeel que se abrió.", text_color=self.C_PAPER)

        def work():
            try:
                ok = marfeel_compass.login_interactive()
                if ok:
                    _push_marfeel_token_to_web(marfeel_compass)  # si la web ya está vinculada, se actualiza
            except Exception as exc:
                print(f"[!] Marfeel: no se pudo abrir el inicio de sesión ({exc})")
                ok = False

            def done():
                self.btn_mf.configure(state="normal", text="Iniciar sesión")
                self._refresh_marfeel_label()
                if not ok:
                    self.mf_label.configure(text="No se guardó la sesión. Intenta de nuevo.", text_color=self.C_AMBER)
            self.after(0, done)
        threading.Thread(target=work, daemon=True).start()

    # ───────────────────────── panel izquierdo ─────────────────────────
    def _build_sidebar(self):
        side = ctk.CTkScrollableFrame(self, width=318, fg_color=self.C_BG1, corner_radius=0,
                                      scrollbar_button_color=self.C_BG1,
                                      scrollbar_button_hover_color=self.C_BORDER)
        side.grid(row=0, column=0, sticky="nsw")
        self.sidebar = side

        # Marca
        brand = ctk.CTkFrame(side, fg_color="transparent")
        brand.pack(fill="x", padx=14, pady=(14, 2))
        logo = None
        try:
            path = self._asset_path("logo_flowcats.png")
            if os.path.exists(path):
                img = Image.open(path)
                logo = ctk.CTkImage(light_image=img, dark_image=img, size=(46, 46))
        except Exception:
            logo = None
        if logo:
            ctk.CTkLabel(brand, image=logo, text="").pack(side="left", padx=(0, 10))
        else:
            ctk.CTkLabel(brand, text="🐈‍⬛", font=("Segoe UI Emoji", 32)).pack(side="left", padx=(0, 10))
        names = ctk.CTkFrame(brand, fg_color="transparent")
        names.pack(side="left", fill="x")
        row = ctk.CTkFrame(names, fg_color="transparent")
        row.pack(anchor="w")
        ctk.CTkLabel(row, text="FLOWCATS", font=(self.F_HEAD, 22, "bold"),
                     text_color=self.C_PAPER).pack(side="left")
        ctk.CTkLabel(row, text=self.APP_VERSION, font=(self.F_MONO, 10, "bold"), text_color=self.C_SPRING,
                     fg_color="#064E3B", corner_radius=4, padx=6).pack(side="left", padx=(8, 0))
        ctk.CTkLabel(names, text="Sala de redacción automatizada", font=(self.F_BODY, 11),
                     text_color=self.C_FAINT).pack(anchor="w")

        self.ai_badge = ctk.CTkLabel(side, text="", font=(self.F_MONO, 11, "bold"),
                                     corner_radius=6, padx=10, pady=5, anchor="w")
        self.ai_badge.pack(fill="x", padx=14, pady=(8, 0))

        # Proceso
        self._section(side, "01 · QUÉ GENERAR")
        self.flowcards_var = ctk.BooleanVar(value=True)
        self.temas_var = ctk.BooleanVar(value=True)
        self.flowcards_check = self._option_card(
            side, self.flowcards_var, "Flowcards SEO",
            "La nota más reciente por sección, con título de máx. 5 palabras.",
            self.C_EMERALD, "#059669")
        self.temas_check = self._option_card(
            side, self.temas_var, "Temas del Día",
            f"Top {TEMAS_TOTAL} por medio: compara todas las notas del día y explica cada puesto.",
            self.C_AMBER, "#D97706")

        # Medios
        self._section(side, "02 · MEDIOS")
        self.el_tiempo_var = ctk.BooleanVar(value=True)
        self.portafolio_var = ctk.BooleanVar(value=True)
        media_row = ctk.CTkFrame(side, fg_color="transparent")
        media_row.pack(fill="x", padx=14, pady=3)
        media_row.grid_columnconfigure((0, 1), weight=1, uniform="m")
        self.el_tiempo_check = self._option_card(
            media_row, self.el_tiempo_var, "El Tiempo", None, self.C_BLUE, "#2563EB", cell=0)
        self.portafolio_check = self._option_card(
            media_row, self.portafolio_var, "Portafolio", None, self.C_AMBER, "#D97706", cell=1)

        # Marfeel: audiencia en vivo para Temas del Día
        self._section(side, "03 · AUDIENCIA MARFEEL")
        mf_row = ctk.CTkFrame(side, fg_color="transparent")
        mf_row.pack(fill="x", padx=14, pady=3)
        self.mf_label = ctk.CTkLabel(mf_row, text="", font=(self.F_BODY, 11), text_color=self.C_FAINT,
                                     anchor="w", justify="left", wraplength=170)
        self.mf_label.pack(side="left", fill="x", expand=True)
        self.btn_mf = ctk.CTkButton(mf_row, text="Iniciar sesión", width=96, height=28, corner_radius=6,
                                    font=(self.F_BODY, 11), command=self.marfeel_login)
        self.btn_mf.pack(side="right")
        web_row = ctk.CTkFrame(side, fg_color="transparent")
        web_row.pack(fill="x", padx=14, pady=(2, 3))
        self.mf_web_label = ctk.CTkLabel(web_row, text="Úsalo también desde la web, en cualquier dispositivo.",
                                         font=(self.F_BODY, 11), text_color=self.C_FAINT,
                                         anchor="w", justify="left", wraplength=170)
        self.mf_web_label.pack(side="left", fill="x", expand=True)
        self.btn_mf_web = ctk.CTkButton(web_row, text="Enviar a la web", width=96, height=28, corner_radius=6,
                                        font=(self.F_BODY, 11), fg_color="transparent", border_width=1,
                                        border_color=self.C_BORDER, command=self.marfeel_send_to_web)
        self.btn_mf_web.pack(side="right")
        self._refresh_marfeel_label()

        # Ejecución
        self.btn_run = ctk.CTkButton(side, text="▶  INICIAR BÚSQUEDA", font=(self.F_HEAD, 14, "bold"),
                                     fg_color=self.C_EMERALD, hover_color="#34D399", text_color="#04120C",
                                     text_color_disabled="#94A3B8", height=44, corner_radius=8,
                                     command=self.start_thread)
        self.btn_run.pack(fill="x", padx=14, pady=(10, 2))
        ctk.CTkLabel(side, text="Atajo: F5 o Ctrl+Enter", font=(self.F_BODY, 10),
                     text_color=self.C_FAINT).pack(anchor="center")

        prog = ctk.CTkFrame(side, fg_color=self.C_PANEL, corner_radius=8, border_width=1,
                            border_color=self.C_BORDER)
        prog.pack(fill="x", padx=14, pady=(10, 4))
        top = ctk.CTkFrame(prog, fg_color="transparent")
        top.pack(fill="x", padx=12, pady=(10, 2))
        self.status_label = ctk.CTkLabel(top, text="En espera", font=(self.F_BODY, 12, "bold"),
                                         text_color=self.C_PAPER, anchor="w")
        self.status_label.pack(side="left")
        self.pct_label = ctk.CTkLabel(top, text="0%", font=(self.F_MONO, 15, "bold"), text_color=self.C_PAPER)
        self.pct_label.pack(side="right")
        self.stage_label = ctk.CTkLabel(prog, text="Elige qué generar y pulsa Iniciar.", font=(self.F_BODY, 11),
                                        text_color=self.C_MUTED, anchor="w", justify="left", wraplength=262)
        self.stage_label.pack(fill="x", padx=12)
        self.progress_bar = ctk.CTkProgressBar(prog, mode="determinate", progress_color=self.C_SPRING,
                                               fg_color=self.C_DARK_INK, height=8, corner_radius=4)
        self.progress_bar.pack(fill="x", padx=12, pady=(8, 4))
        self.progress_bar.set(0)
        self.elapsed_label = ctk.CTkLabel(prog, text="", font=(self.F_MONO, 10), text_color=self.C_FAINT,
                                          anchor="e")
        self.elapsed_label.pack(fill="x", padx=12, pady=(0, 8))

        ctk.CTkFrame(side, fg_color="transparent", height=10).pack()

    # ───────────────────────── panel derecho ─────────────────────────
    def _build_main(self):
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.grid(row=0, column=1, sticky="nsew", padx=(14, 16), pady=(10, 4))
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(0, weight=1)

        self.tabs = ctk.CTkTabview(main, fg_color=self.C_BG1, corner_radius=10, border_width=1,
                                   border_color=self.C_BORDER, segmented_button_fg_color=self.C_DARK_INK,
                                   segmented_button_selected_color="#064E3B",
                                   segmented_button_selected_hover_color="#065F46",
                                   segmented_button_unselected_color=self.C_DARK_INK,
                                   segmented_button_unselected_hover_color="#1E293B",
                                   text_color=self.C_PAPER, anchor="w")
        self.tabs.grid(row=0, column=0, sticky="nsew")
        self._build_files_strip(main)
        self.tab_temas = self.tabs.add("⭐ Temas del Día")
        self.tab_fc = self.tabs.add("📰 Flowcards")
        self.tab_log = self.tabs.add("⌨ Consola")
        self.tabs._segmented_button.configure(font=(self.F_BODY, 12, "bold"))  # noqa: SLF001

        # Temas del Día
        self.tab_temas.grid_columnconfigure(0, weight=1)
        self.tab_temas.grid_rowconfigure(2, weight=1)
        bar = ctk.CTkFrame(self.tab_temas, fg_color="transparent")
        bar.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 6))
        self.temas_title = ctk.CTkLabel(bar, text="Temas del Día", font=(self.F_HEAD, 18, "bold"),
                                        text_color=self.C_PAPER)
        self.temas_title.pack(side="left")
        self.temas_switch = ctk.CTkSegmentedButton(bar, values=["El Tiempo", "Portafolio"],
                                                   command=self._render_temas, font=(self.F_BODY, 12, "bold"),
                                                   selected_color="#064E3B", selected_hover_color="#065F46",
                                                   unselected_color=self.C_PANEL,
                                                   unselected_hover_color="#1E293B")
        self.temas_switch.pack(side="right")
        self.criterio_box = ctk.CTkLabel(self.tab_temas, text="", font=(self.F_BODY, 12), text_color=self.C_MUTED,
                                         fg_color=self.C_PANEL, corner_radius=8, justify="left", anchor="w",
                                         wraplength=760, padx=14, pady=10)
        self.criterio_box.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 8))
        self.temas_list = ctk.CTkScrollableFrame(self.tab_temas, fg_color="transparent",
                                                 scrollbar_button_color=self.C_BORDER)
        self.temas_list.grid(row=2, column=0, sticky="nsew")
        self.temas_list.grid_columnconfigure(0, weight=1)

        # Flowcards
        self.tab_fc.grid_columnconfigure(0, weight=1)
        self.tab_fc.grid_rowconfigure(1, weight=1)
        fbar = ctk.CTkFrame(self.tab_fc, fg_color="transparent")
        fbar.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 6))
        ctk.CTkLabel(fbar, text="Flowcards por sección", font=(self.F_HEAD, 18, "bold"),
                     text_color=self.C_PAPER).pack(side="left")
        self.fc_count = ctk.CTkLabel(fbar, text="", font=(self.F_MONO, 11), text_color=self.C_FAINT)
        self.fc_count.pack(side="right")
        self.fc_list = ctk.CTkScrollableFrame(self.tab_fc, fg_color="transparent",
                                              scrollbar_button_color=self.C_BORDER)
        self.fc_list.grid(row=1, column=0, sticky="nsew")
        self.fc_list.grid_columnconfigure(0, weight=1)

        # Consola
        self.tab_log.grid_columnconfigure(0, weight=1)
        self.tab_log.grid_rowconfigure(1, weight=1)
        lbar = ctk.CTkFrame(self.tab_log, fg_color="transparent")
        lbar.grid(row=0, column=0, sticky="ew", padx=4, pady=(2, 6))
        ctk.CTkLabel(lbar, text="Registro del proceso", font=(self.F_HEAD, 18, "bold"),
                     text_color=self.C_PAPER).pack(side="left")
        ctk.CTkButton(lbar, text="Limpiar", width=70, height=26, font=(self.F_BODY, 11),
                      fg_color="transparent", border_width=1, border_color=self.C_BORDER,
                      hover_color="#1E293B", text_color=self.C_MUTED, command=self.clear_logs).pack(side="right")
        ctk.CTkButton(lbar, text="Copiar", width=70, height=26, font=(self.F_BODY, 11),
                      fg_color="transparent", border_width=1, border_color=self.C_BORDER,
                      hover_color="#1E293B", text_color=self.C_MUTED, command=self.copy_logs).pack(side="right", padx=6)
        self.log_box = ctk.CTkTextbox(self.tab_log, font=(self.F_MONO, 11), fg_color=self.C_DARK_INK,
                                      text_color="#CBD5E1", corner_radius=8, wrap="word")
        self.log_box.grid(row=1, column=0, sticky="nsew")
        for tag, color in (("err", self.C_RED), ("ok", self.C_SPRING), ("head", self.C_AMBER),
                           ("info", "#93C5FD"), ("dim", self.C_FAINT)):
            self.log_box.tag_config(tag, foreground=color)
        self.log_box.configure(state="disabled")

        main.bind("<Configure>", self._on_resize)

    def _build_files_strip(self, parent):
        strip = ctk.CTkFrame(parent, fg_color=self.C_BG1, corner_radius=10, border_width=1,
                             border_color=self.C_BORDER)
        strip.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        strip.grid_columnconfigure((0, 1, 2), weight=1, uniform="f")
        self.file_rows = {}
        for col, (fname, desc, color) in enumerate(self.OUTPUT_FILES):
            cell = ctk.CTkFrame(strip, fg_color=self.C_PANEL, corner_radius=8)
            cell.grid(row=0, column=col, sticky="ew", padx=(8, 0), pady=8)
            info = ctk.CTkFrame(cell, fg_color="transparent")
            info.pack(side="left", fill="x", expand=True, padx=(10, 4), pady=5)
            ctk.CTkLabel(info, text=fname, font=(self.F_BODY, 12, "bold"), text_color=color,
                         anchor="w").pack(anchor="w")
            meta = ctk.CTkLabel(info, text=desc, font=(self.F_BODY, 10), text_color=self.C_FAINT, anchor="w")
            meta.pack(anchor="w")
            btn = ctk.CTkButton(cell, text="Abrir", width=58, height=28, corner_radius=6,
                                font=(self.F_BODY, 11, "bold"), fg_color="#1E293B", hover_color="#334155",
                                text_color=self.C_PAPER, text_color_disabled=self.C_FAINT,
                                command=lambda f=fname: self.open_excel_file(f))
            btn.pack(side="right", padx=8)
            self.file_rows[fname] = (meta, btn, desc)
        self.btn_folder = ctk.CTkButton(strip, text="📂 Carpeta", width=96, height=44, corner_radius=8,
                                        font=(self.F_BODY, 12, "bold"), fg_color="transparent", border_width=1,
                                        border_color=self.C_BORDER, hover_color="#1E293B",
                                        text_color=self.C_MUTED, command=self.open_output_folder)
        self.btn_folder.grid(row=0, column=3, padx=8, pady=8)

    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, fg_color=self.C_DARK_INK, corner_radius=0, height=26)
        bar.grid(row=1, column=0, columnspan=2, sticky="ew")
        _, save_dir = resolve_dirs()
        self.footer_path = ctk.CTkLabel(bar, text=f"Salida: {save_dir}", font=(self.F_MONO, 10),
                                        text_color=self.C_FAINT, anchor="w")
        self.footer_path.pack(side="left", padx=12)
        self.footer_info = ctk.CTkLabel(bar, text="", font=(self.F_MONO, 10), text_color=self.C_FAINT)
        self.footer_info.pack(side="right", padx=12)

    def _on_resize(self, event):
        width = max(420, event.width - 120)
        self.criterio_box.configure(wraplength=width + 40)
        for lbl in list(self.wrap_labels):
            try:
                lbl.configure(wraplength=width)
            except Exception:
                self.wrap_labels.remove(lbl)

    # ───────────────────────── resultados ─────────────────────────
    def _clear(self, frame):
        for child in frame.winfo_children():
            child.destroy()
        self.wrap_labels = [w for w in self.wrap_labels if w.winfo_exists()]

    def _empty(self, frame, title, text):
        box = ctk.CTkFrame(frame, fg_color="transparent")
        box.grid(row=0, column=0, sticky="ew", pady=60)
        ctk.CTkLabel(box, text=title, font=(self.F_HEAD, 16, "bold"), text_color=self.C_MUTED).pack()
        ctk.CTkLabel(box, text=text, font=(self.F_BODY, 12), text_color=self.C_FAINT, justify="center",
                     wraplength=520).pack(pady=(6, 0))

    def _show_empty_states(self):
        self._clear(self.temas_list)
        self._clear(self.fc_list)
        self.criterio_box.grid_remove()
        self.temas_switch.configure(state="disabled")
        self._empty(self.temas_list, "Aún no hay ranking en esta sesión",
                    f"Al terminar verás aquí los {TEMAS_TOTAL} Temas del Día de cada medio, del más importante "
                    "al menos importante, con los datos de Marfeel de cada puesto.\nEl último Excel generado se abre desde "
                    "«Archivos generados».")
        self._empty(self.fc_list, "Aún no hay Flowcards en esta sesión",
                    "Al terminar verás aquí la nota elegida para cada sección.")

    def _link(self, parent, url):
        if not url:
            return
        ctk.CTkButton(parent, text="Abrir nota ↗", width=90, height=24, corner_radius=5,
                      font=(self.F_BODY, 11), fg_color="transparent", border_width=1,
                      border_color=self.C_BORDER, hover_color="#1E293B", text_color="#93C5FD",
                      command=lambda u=url: webbrowser.open(u)).pack(side="right")

    def _render_temas(self, medio=None):
        result = self.last_result or {}
        rankings = result.get("temas") or {}
        medio = medio or self.temas_medio
        if medio not in rankings:
            medio = next(iter(rankings), None)
        self.temas_medio = medio
        self._clear(self.temas_list)
        if not medio:
            self.criterio_box.grid_remove()
            self._empty(self.temas_list, "Sin Temas del Día en esta corrida",
                        "Activa «Temas del Día» en el panel izquierdo para generar el ranking.")
            return
        self.temas_switch.configure(state="normal", values=list(rankings.keys()))
        self.temas_switch.set(medio)
        ranking = rankings[medio]
        items = ranking.get("items") or []
        fuente = ranking.get("fuente") or ""
        self.temas_title.configure(text=f"Temas del Día · {medio}")
        crit = ranking.get("criterio") or ""
        meta = f"{len(items)} puestos · {ranking.get('de_hoy', '?')} notas de hoy comparadas"
        if fuente:
            meta += f" · {fuente}"
        self.criterio_box.configure(text=(f"Criterio del día: {crit}\n" if crit else "") + meta)
        self.criterio_box.grid()

        if not items:
            self._empty(self.temas_list, "No hubo notas aptas", "Revisa la pestaña Consola para ver el detalle.")
            return
        width = max(420, self.temas_list.winfo_width() - 120)
        for i, art in enumerate(items):
            pos = art.get("ranking", i + 1)
            accent = self.C_SPRING if pos <= 3 else self.C_MUTED
            card = ctk.CTkFrame(self.temas_list, fg_color=self.C_CARD, corner_radius=10,
                                border_width=1, border_color="#065F46" if pos <= 3 else self.C_BORDER)
            card.grid(row=i, column=0, sticky="ew", padx=(2, 8), pady=4)
            card.grid_columnconfigure(1, weight=1)
            ctk.CTkLabel(card, text=f"{pos:02d}", font=(self.F_HEAD, 28, "bold"), text_color=accent,
                         width=60).grid(row=0, column=0, rowspan=3, sticky="n", padx=(10, 4), pady=10)
            head = ctk.CTkFrame(card, fg_color="transparent")
            head.grid(row=0, column=1, sticky="ew", padx=(4, 12), pady=(10, 0))
            titular = art.get("titulo_temas_25") or ""
            ctk.CTkLabel(head, text=titular, font=(self.F_HEAD, 16, "bold"), text_color=self.C_PAPER,
                         anchor="w").pack(side="left")
            ctk.CTkLabel(head, text=f"{len(titular)}c", font=(self.F_MONO, 10), text_color=self.C_FAINT,
                         fg_color=self.C_DARK_INK, corner_radius=4, padx=5).pack(side="left", padx=8)
            self._link(head, art.get("url_original"))
            secs = ", ".join(art.get("secciones") or [art.get("categoria", "")])
            sub = ctk.CTkLabel(card, text=f"{art.get('titulo_raw', '')}\n{secs} · {art.get('hora', '')}",
                               font=(self.F_BODY, 11), text_color=self.C_FAINT, anchor="w", justify="left",
                               wraplength=width)
            sub.grid(row=1, column=1, sticky="ew", padx=(4, 12), pady=(2, 0))
            why = ctk.CTkLabel(card, text=art.get("motivo_ranking") or "—", font=(self.F_BODY, 12),
                               text_color="#CBD5E1", anchor="w", justify="left", wraplength=width)
            why.grid(row=2, column=1, sticky="ew", padx=(4, 12), pady=(6, 10))
            self.wrap_labels += [sub, why]
        self.temas_list._parent_canvas.yview_moveto(0)  # noqa: SLF001

    def _render_flowcards(self):
        result = self.last_result or {}
        self._clear(self.fc_list)
        fcs = result.get("flowcards") or {}
        total = sum(len(v) for v in fcs.values())
        self.fc_count.configure(text=f"{total} notas" if total else "")
        if not total:
            self._empty(self.fc_list, "Sin Flowcards en esta corrida",
                        "Activa «Flowcards SEO» en el panel izquierdo para generarlas.")
            return
        row = 0
        width = max(420, self.fc_list.winfo_width() - 80)
        for medio, arts in fcs.items():
            if not arts:
                continue
            ctk.CTkLabel(self.fc_list, text=f"{medio.upper()} · {len(arts)}", font=(self.F_MONO, 11, "bold"),
                         text_color=self.C_BLUE if medio == "El Tiempo" else self.C_AMBER,
                         anchor="w").grid(row=row, column=0, sticky="w", padx=4, pady=(10, 4))
            row += 1
            for art in arts:
                card = ctk.CTkFrame(self.fc_list, fg_color=self.C_CARD, corner_radius=8,
                                    border_width=1, border_color=self.C_BORDER)
                card.grid(row=row, column=0, sticky="ew", padx=(2, 8), pady=3)
                card.grid_columnconfigure(1, weight=1)
                ctk.CTkLabel(card, text=art.get("categoria", ""), font=(self.F_MONO, 10, "bold"),
                             text_color=self.C_SPRING, fg_color="#064E3B", corner_radius=4, padx=6,
                             width=110).grid(row=0, column=0, rowspan=2, sticky="nw", padx=10, pady=10)
                head = ctk.CTkFrame(card, fg_color="transparent")
                head.grid(row=0, column=1, sticky="ew", padx=(0, 12), pady=(8, 0))
                ctk.CTkLabel(head, text=art.get("titulo_3", ""), font=(self.F_HEAD, 14, "bold"),
                             text_color=self.C_PAPER, anchor="w").pack(side="left")
                self._link(head, art.get("url_original"))
                sub = ctk.CTkLabel(card, text=f"{art.get('titulo_raw', '')} · {art.get('hora', '')}",
                                   font=(self.F_BODY, 11), text_color=self.C_FAINT, anchor="w",
                                   justify="left", wraplength=width)
                sub.grid(row=1, column=1, sticky="ew", padx=(0, 12), pady=(0, 2))
                why = ctk.CTkLabel(card, text=art.get("motivo_ranking") or "", font=(self.F_BODY, 11),
                                   text_color="#86EFAC" if art.get("eleccion") == "marfeel" else self.C_MUTED,
                                   anchor="w", justify="left", wraplength=width)
                why.grid(row=2, column=1, sticky="ew", padx=(0, 12), pady=(0, 8))
                self.wrap_labels += [sub, why]
                row += 1

    # ───────────────────────── estado ─────────────────────────
    def refresh_analysis_status(self):
        if get_groq_api_key():
            self.ai_badge.configure(text=f"⚡ IA Groq · {GROQ_MODEL.split('/')[-1]}",
                                    fg_color="#064E3B", text_color="#6EE7B7")
            mode = "Groq AI"
        else:
            self.ai_badge.configure(text="⚙ Modo heurístico (sin GROQ_API_KEY)",
                                    fg_color="#78350F", text_color=self.C_AMBER)
            mode = "Heurístico"
        if hasattr(self, "footer_info"):
            self.footer_info.configure(text=f"Análisis: {mode}")
        return mode

    def on_config_change(self):
        if self.running:
            return
        has_sources = self.el_tiempo_var.get() or self.portafolio_var.get()
        has_modes = self.flowcards_var.get() or self.temas_var.get()
        if has_sources and has_modes:
            self.btn_run.configure(state="normal", fg_color=self.C_EMERALD)
            self.status_label.configure(text="Listo", text_color=self.C_PAPER)
            self.stage_label.configure(text=self._plan_text(), text_color=self.C_MUTED)
        else:
            self.btn_run.configure(state="disabled", fg_color="#334155")
            self.status_label.configure(text="Falta elegir", text_color=self.C_AMBER)
            msg = "Selecciona al menos un medio." if not has_sources else "Selecciona al menos un tipo de proceso."
            self.stage_label.configure(text=msg, text_color=self.C_AMBER)

    def _plan_text(self):
        what = [n for n, v in (("Flowcards", self.flowcards_var), ("Temas del Día", self.temas_var)) if v.get()]
        return f"Se generará: {' + '.join(what)} para {' y '.join(self.get_selected_sources())}."

    def get_selected_sources(self):
        sources = []
        if self.el_tiempo_var.get():
            sources.append("El Tiempo")
        if self.portafolio_var.get():
            sources.append("Portafolio")
        return sources

    def get_process_type(self):
        fc, td = self.flowcards_var.get(), self.temas_var.get()
        if fc and td:
            return "both"
        return "temas_del_dia" if td else "flowcards"

    def clear_logs(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def copy_logs(self):
        self.clipboard_clear()
        self.clipboard_append(self.log_box.get("1.0", "end"))
        self.footer_info.configure(text="Registro copiado al portapapeles")

    def open_excel_file(self, filename: str):
        _, save_dir = resolve_dirs()
        path = os.path.join(save_dir, filename)
        if not os.path.exists(path) and filename == "TEMAS DEL DÍA.xlsx":
            path = os.path.join(save_dir, "TEMAS DEL DIA.xlsx")
        if os.path.exists(path):
            try:
                os.startfile(path)
            except Exception as e:
                self.footer_info.configure(text=f"No se pudo abrir {filename}: {e}")
        else:
            self.footer_info.configure(text=f"«{filename}» aún no se ha generado")

    def open_output_folder(self):
        _, save_dir = resolve_dirs()
        try:
            os.startfile(save_dir)
        except Exception as e:
            self.footer_info.configure(text=f"No se pudo abrir la carpeta: {e}")

    def check_generated_files(self):
        _, save_dir = resolve_dirs()
        for fname, (meta, btn, desc) in self.file_rows.items():
            path = os.path.join(save_dir, fname)
            if not os.path.exists(path) and fname == "TEMAS DEL DÍA.xlsx":
                path = os.path.join(save_dir, "TEMAS DEL DIA.xlsx")
            if os.path.exists(path):
                stamp = datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d/%m %I:%M %p").lower()
                meta.configure(text=f"Actualizado {stamp}", text_color=self.C_MUTED)
                btn.configure(state="normal", fg_color="#1E3A5F")
            else:
                meta.configure(text=f"{desc} · sin generar", text_color=self.C_FAINT)
                btn.configure(state="disabled", fg_color="#1E293B")

    def set_stage(self, text):
        if self.running:
            self.stage_label.configure(text=text, text_color=self.C_MUTED)

    def update_progress(self, pct):
        self.progress_bar.set(max(0, min(pct, 100)) / 100.0)
        self.pct_label.configure(text=f"{pct}%")

    def _tick(self):
        if not self.running or self.started_at is None:
            return
        secs = int(time.time() - self.started_at)
        self.elapsed_label.configure(text=f"Tiempo: {secs // 60:02d}:{secs % 60:02d}")
        self.after(1000, self._tick)

    def _set_controls(self, enabled):
        state = "normal" if enabled else "disabled"
        for w in (self.flowcards_check, self.temas_check, self.el_tiempo_check, self.portafolio_check):
            w.configure(state=state)

    def start_thread(self):
        if self.running:
            return
        sources = self.get_selected_sources()
        if not sources or not (self.flowcards_var.get() or self.temas_var.get()):
            return
        process_type = self.get_process_type()
        ai_mode = self.refresh_analysis_status()

        self.running = True
        self.started_at = time.time()
        self._set_controls(False)
        self.btn_run.configure(state="disabled", text="⏳  PROCESANDO…", fg_color="#334155")
        self.status_label.configure(text="Trabajando", text_color=self.C_SPRING)
        self.stage_label.configure(text=f"Conectando con los feeds ({ai_mode})…", text_color=self.C_MUTED)
        self.update_progress(0)
        self.clear_logs()
        self.tabs.set("⌨ Consola")
        self._tick()

        sys.stdout = RealtimeLog(self.log_box, self.update_progress, self.set_stage)  # type: ignore[assignment]
        self.thread = threading.Thread(target=self.run_process, args=(sources, process_type),
                                       daemon=True)
        self.thread.start()

    def run_process(self, sources, process_type):
        result, error = None, None
        try:
            result = run_scraper_selected(sources, process_type=process_type)
        except Exception as e:
            error = e
            print(f"\n[ERROR] Ocurrió un fallo en la extracción: {e}")
        finally:
            sys.stdout = self.original_stdout
            self.after(0, self.on_finished, result, error, process_type)

    def on_finished(self, result, error, process_type):
        self.running = False
        secs = int(time.time() - (self.started_at or time.time()))
        self._set_controls(True)
        self.btn_run.configure(state="normal", text="▶  INICIAR BÚSQUEDA", fg_color=self.C_EMERALD)
        self.check_generated_files()
        if error is not None or result is None:
            self.status_label.configure(text="Error", text_color=self.C_RED)
            self.stage_label.configure(text=f"La ejecución falló: {error}. Revisa la Consola.", text_color=self.C_RED)
            self.btn_run.configure(text="↻  REINTENTAR")
            return

        self.update_progress(100)
        temas = {m: r for m, r in (result.get("temas") or {}).items()}
        flowcards = {}
        for medio in ("El Tiempo", "Portafolio"):
            if process_type in ("both", "flowcards") and result.get(medio):
                flowcards[medio] = result[medio]
        self.last_result = {"temas": temas, "flowcards": flowcards}

        n_temas = sum(len(v["items"]) for v in temas.values())
        n_fc = sum(len(v) for v in flowcards.values())
        parts = []
        if n_fc:
            parts.append(f"{n_fc} Flowcards")
        if n_temas:
            parts.append(f"{n_temas} Temas del Día")
        self.status_label.configure(text="✔ Completado", text_color=self.C_SPRING)
        self.stage_label.configure(text=(", ".join(parts) or "Sin resultados") +
                                   f" en {secs // 60} min {secs % 60} s.", text_color=self.C_MUTED)
        self.footer_info.configure(text=f"Última corrida: {datetime.now().strftime('%I:%M %p').lower()}")
        self._render_temas()
        self._render_flowcards()
        self.tabs.set("⭐ Temas del Día" if temas else "📰 Flowcards" if flowcards else "⌨ Consola")

    def on_closing(self):
        try:
            sys.stdout = self.original_stdout
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    if HAS_GUI and ctk is not None:
        try:
            app = FlowcatsApp()
            app.protocol("WM_DELETE_WINDOW", app.on_closing)
            app.mainloop()
        except Exception as e:
            print(f"[!] Error al iniciar interfaz gráfica: {e}")
            print("[*] Ejecutando extracción en modo consola (CLI)...")
            run_scraper_selected(["El Tiempo", "Portafolio"])
    else:
        print("[!] Interfaz gráfica no disponible en este entorno (falta _tkinter / CustomTkinter).")
        print("[*] Ejecutando extracción en modo consola (CLI)...")
        run_scraper_selected(["El Tiempo", "Portafolio"])

