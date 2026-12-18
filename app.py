# -*- coding: utf-8 -*-
"""
Flowcats v2.0 · Servidor Web para Render y Plataformas Cloud / Local
Mesa de Redacción Automatizada:
- Procesos separados e independientes: Flowcards SEO (máx 3 palabras) y Temas del Día (Top 8 <= 25c).
- Selección flexible de medios: El Tiempo y/o Portafolio.
- IA Groq (modelo configurable con GROQ_MODEL, por defecto qwen/qwen3.8-27b) para titulares periodísticos de alto impacto.
- Módulo Anti-Sleep Guard integrado para Render Cloud.
- Descarga directa e individual de libros Excel.
"""

import os
import sys
import io
import hmac
import json
import threading
import time
import urllib.request
import urllib.parse
from typing import List, Dict, Any, Optional
from fastapi import FastAPI, BackgroundTasks, HTTPException
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DIST_DIR = os.path.join(BASE_DIR, "dist")
os.makedirs(DIST_DIR, exist_ok=True)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from automatizacion_santamaria import (
    run_scraper_selected,
    get_groq_api_key,
    GROQ_MODEL,
    export_temas_del_dia,
    recent_history,
    read_history_file,
    merge_history_file,
    history_file_path,
)
import marfeel_compass

app = FastAPI(
    title="Flowcats v2.0 — Sala de Redacción Automatizada",
    description="Plataforma Web para extracción de Flowcards y Temas del Día con IA Groq.",
    version="2.0.0"
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Estado global de ejecución
state_lock = threading.Lock()
execution_state: Dict[str, Any] = {
    "running": False,
    "progress": 0,
    "status": "Sistema en espera · listo para ejecutar",
    "logs": [
        "[✓] Flowcats 4 inicializado.",
        "[*] Esperando instrucciones del operador..."
    ],
    "last_updated": time.time(),
    "files_generated": [],
    "topics": {"El Tiempo": [], "Portafolio": [], "flowcards": [], "criterio": {}},
}

class LogRedirector:
    def __init__(self, original_stdout):
        self.original_stdout = original_stdout

    def write(self, message):
        if self.original_stdout:
            try:
                self.original_stdout.write(message)
                self.original_stdout.flush()
            except Exception:
                pass

        if message and str(message).strip():
            msg_str = str(message).rstrip()
            with state_lock:
                execution_state["logs"].append(msg_str)
                if len(execution_state["logs"]) > 600:
                    execution_state["logs"] = execution_state["logs"][-600:]
                
                import re
                match = re.search(r'\(([0-9]+)%\)', msg_str)
                if match:
                    try:
                        p = int(match.group(1))
                        execution_state["progress"] = p
                        if p < 100:
                            execution_state["status"] = f"Procesando noticias... ({p}%)"
                    except Exception:
                        pass
                
                if "INICIANDO EXTRACCIÓN PARA: El Tiempo" in msg_str or "INICIANDO EXTRACCION PARA: El Tiempo" in msg_str:
                    execution_state["status"] = "Extrayendo noticias de El Tiempo..."
                elif "INICIANDO EXTRACCIÓN PARA: Portafolio" in msg_str or "INICIANDO EXTRACCION PARA: Portafolio" in msg_str:
                    execution_state["status"] = "Extrayendo grupos económicos de Portafolio..."
                elif "PROCESANDO TEMAS DEL DÍA" in msg_str:
                    execution_state["status"] = "Comparando las notas del día para armar el Top 8 de Temas del Día..."
                elif "Archivo El Tiempo.xlsx generado" in msg_str:
                    execution_state["status"] = "Empaquetando El Tiempo.xlsx..."
                elif "Archivo Portafolio.xlsx generado" in msg_str:
                    execution_state["status"] = "Empaquetando Portafolio.xlsx..."
                elif "TEMAS DEL DÍA.xlsx" in msg_str and "Guardado" in msg_str:
                    execution_state["status"] = "Guardando TEMAS DEL DÍA.xlsx..."
                
                execution_state["last_updated"] = time.time()

    def flush(self):
        if self.original_stdout:
            try:
                self.original_stdout.flush()
            except Exception:
                pass


class RunRequest(BaseModel):
    selected_sources: List[str] = ["El Tiempo", "Portafolio"]
    process_type: str = "both"  # "flowcards", "temas_del_dia", "both"
    # Notas ya usadas en Flowcards que recuerda el navegador: el disco de Render se borra al reiniciar.
    history: List[str] = []


def _clean_history(urls) -> List[str]:
    return [u for u in (urls or []) if isinstance(u, str) and u.startswith("https://")
            and any(h in u for h in ("eltiempo.com/", "portafolio.co/")) and len(u) < 600][:20000]


def format_article_topic(art: dict, source_name: str) -> dict:
    title = str(art.get("titulo_temas_25") or art.get("titulo_flowcard") or art.get("titulo_3") or art.get("titulo_raw") or "Sin título").strip()
    category = str(art.get("categoria") or "GENERAL").strip().upper()
    score = int(art.get("seo_score") or 85)
    score = max(50, min(99, score))
    
    keywords = art.get("keywords") or []
    if not keywords and art.get("titulo_flowcard"):
        keywords = [w.lower() for w in art["titulo_flowcard"].split() if len(w) > 2][:3]
    if not keywords and title:
        words = [w.lower() for w in title.split() if len(w) > 4][:3]
        keywords = words
        
    medio_src = art.get("medio") or art.get("source_name") or source_name
    fecha = str(art.get("fecha") or "").strip()
    hora = str(art.get("hora") or "").strip()
    url = str(art.get("url_original") or art.get("art_url") or "").strip()
    secciones = art.get("secciones") or []
    if secciones:
        category = ", ".join(secciones).upper()
    return {
        "t": title,
        "c": category,
        "h": score,
        "k": keywords[:3],
        "s": medio_src,
        "d": fecha,
        "hr": hora,
        "u": url,
        "o": str(art.get("titulo_raw") or "").strip(),          # titular original de la nota
        "r": art.get("ranking"),                         # puesto en Temas del Día (None en Flowcards)
        "why": str(art.get("motivo_ranking") or "").strip(),  # por qué ocupa ese puesto
    }


def _empty_topics() -> dict:
    return {"El Tiempo": [], "Portafolio": [], "flowcards": [], "criterio": {}}


def background_scraper_task(selected_sources: List[str], process_type: str, history: Optional[List[str]] = None):
    global execution_state
    original_stdout = sys.stdout
    original_stderr = sys.stderr  # BUG FIX: capturar stderr antes de redirigir
    redirector = LogRedirector(original_stdout)
    
    run_flowcards = process_type in ("flowcards", "both")
    run_temas = process_type in ("temas_del_dia", "both")
    run_el_tiempo = "El Tiempo" in selected_sources
    run_portafolio = "Portafolio" in selected_sources

    with state_lock:
        execution_state["running"] = True
        execution_state["progress"] = 2
        execution_state["status"] = "Inicializando motores de extracción..."
        execution_state["logs"] = [
            "=== INICIANDO PROCESO EN FLOWCATS WEB ===",
            f"[*] Modo de proceso: {process_type.upper()} ({'Flowcards (máx 5 palabras)' if run_flowcards else ''}{' + ' if run_flowcards and run_temas else ''}{'Temas del Día (<= 25 chars)' if run_temas else ''})",
            f"[*] Fuentes seleccionadas: {', '.join(selected_sources)}",
            f"[*] Motor IA: Groq ({GROQ_MODEL}) · {'Conectado' if get_groq_api_key() else 'Modo heurístico'}"
        ]
        execution_state["files_generated"] = []
        execution_state["topics"] = _empty_topics()

    sys.stdout = redirector
    sys.stderr = redirector
    try:
        results = run_scraper_selected(selected_sources, process_type=process_type, extra_history=history)
        topics = _empty_topics()

        if isinstance(results, dict):
            # Temas del Día: un ranking propio por medio (8 puestos), con el criterio de la IA.
            for medio, ranking in (results.get("temas") or {}).items():
                if medio in topics:
                    topics[medio] = [format_article_topic(a, medio) for a in ranking.get("items", [])]
                    topics["criterio"][medio] = str(ranking.get("criterio") or "").strip()
            # Flowcards: una nota por sección y medio.
            if run_flowcards:
                for medio, enabled in (("El Tiempo", run_el_tiempo), ("Portafolio", run_portafolio)):
                    if enabled:
                        topics["flowcards"] += [format_article_topic(a, medio) for a in results.get(medio, [])]

        # Detectar archivos generados según el tipo de proceso y medio (en dist o raíz)
        files = []
        if run_flowcards:
            if run_el_tiempo and (os.path.exists(os.path.join(DIST_DIR, "El Tiempo.xlsx")) or os.path.exists(os.path.join(BASE_DIR, "El Tiempo.xlsx"))):
                files.append("El Tiempo.xlsx")
            if run_portafolio and (os.path.exists(os.path.join(DIST_DIR, "Portafolio.xlsx")) or os.path.exists(os.path.join(BASE_DIR, "Portafolio.xlsx"))):
                files.append("Portafolio.xlsx")

        # Bug 5 fix: detectar TEMAS DEL DÍA.xlsx sin importar qué medio fue seleccionado
        if run_temas:
            for temas_name in ["TEMAS DEL DÍA.xlsx", "TEMAS DEL DIA.xlsx"]:
                if os.path.exists(os.path.join(DIST_DIR, temas_name)) or os.path.exists(os.path.join(BASE_DIR, temas_name)):
                    files.append(temas_name)
                    break

        with state_lock:
            execution_state["progress"] = 100
            execution_state["status"] = "Proceso completado exitosamente"
            execution_state["files_generated"] = files
            execution_state["topics"] = topics
            execution_state["logs"].append("=== PROCESO COMPLETADO EXITOSAMENTE ===")
            
    except Exception as exc:
        with state_lock:
            execution_state["status"] = f"Error: {exc}"
            execution_state["logs"].append(f"[ERROR CRÍTICO] {exc}")
    finally:
        sys.stdout = original_stdout
        sys.stderr = original_stderr
        with state_lock:
            execution_state["running"] = False
            execution_state["last_updated"] = time.time()


@app.post("/api/run")
def api_run_scraper(req: RunRequest, background_tasks: BackgroundTasks):
    if not req.selected_sources:
        raise HTTPException(status_code=400, detail="Debes seleccionar al menos una fuente de noticias (El Tiempo o Portafolio).")
    
    if req.process_type not in ("flowcards", "temas_del_dia", "both"):
        req.process_type = "both"

    with state_lock:
        if execution_state["running"]:
            raise HTTPException(status_code=400, detail="Ya hay un proceso de extracción en ejecución.")
        execution_state["running"] = True

    background_tasks.add_task(background_scraper_task, req.selected_sources, req.process_type,
                              _clean_history(req.history))
    return {
        "message": "Proceso iniciado en segundo plano",
        "sources": req.selected_sources,
        "process_type": req.process_type
    }


@app.get("/api/status")
def api_get_status():
    with state_lock:
        has_groq = bool(get_groq_api_key())
        return {
            "running": execution_state["running"],
            "progress": execution_state["progress"],
            "status": execution_state["status"],
            "logs": execution_state["logs"],
            "groq_active": has_groq,
            "marfeel": marfeel_compass.token_status(),
            "files": execution_state["files_generated"],
            "topics": execution_state["topics"]
        }


@app.get("/api/history")
def api_get_history():
    """Notas que ya salieron en Flowcards (las más recientes de cada medio). El navegador las guarda y
    el .exe las lee antes de buscar, para que ninguna nota se repita entre la web y el PC."""
    return {"urls": recent_history(read_history_file(history_file_path()))}


class HistoryRequest(BaseModel):
    key: str
    urls: List[str] = []


@app.post("/api/history")
def api_post_history(req: HistoryRequest):
    """El .exe envía las notas que usó (protegido con MARFEEL_LINK_KEY, la misma clave de vinculación)."""
    expected = os.environ.get("MARFEEL_LINK_KEY", "").strip()
    if not expected:
        raise HTTPException(status_code=503, detail="la web no tiene configurada la variable MARFEEL_LINK_KEY en Render")
    if not hmac.compare_digest(req.key.strip().encode(), expected.encode()):
        raise HTTPException(status_code=403, detail="la clave de vinculación no coincide con MARFEEL_LINK_KEY")
    total = merge_history_file(history_file_path(), _clean_history(req.urls))
    return {"ok": True, "total": len(total)}


class MarfeelLinkRequest(BaseModel):
    key: str
    code: str = ""      # código copiado con el marcador desde hub.marfeel.com (cualquier computador)
    refresh: str = ""   # código de acceso enviado por el .exe
    token: str = ""     # token de Compass de 2 semanas enviado por el .exe


@app.post("/api/marfeel/token")
def api_marfeel_link(req: MarfeelLinkRequest):
    """Conecta la web con Marfeel Compass: con el código de acceso (desde cualquier navegador con sesión
    en Marfeel o desde el .exe) la web obtiene y renueva sola su acceso de 2 semanas. Protegido con la
    clave MARFEEL_LINK_KEY de Render: sin ella nadie puede cambiar el acceso de la web."""
    expected = os.environ.get("MARFEEL_LINK_KEY", "").strip()
    if not expected:
        raise HTTPException(status_code=503, detail="la web no tiene configurada la variable MARFEEL_LINK_KEY en Render")
    if not hmac.compare_digest(req.key.strip().encode(), expected.encode()):
        raise HTTPException(status_code=403, detail="la clave de vinculación no coincide con MARFEEL_LINK_KEY")
    try:
        refresh = marfeel_compass.parse_access_code(req.code or req.refresh) if (req.code or req.refresh) else None
        if refresh:
            token = marfeel_compass.renew_token_with_refresh(refresh, log=lambda *_: None)
        elif req.token.strip():
            token = req.token.strip()
            marfeel_compass.check_token(token)
            marfeel_compass.save_token(token)
        else:
            raise marfeel_compass.CompassError("falta el código de acceso de Marfeel")
    except marfeel_compass.CompassError as exc:
        raise HTTPException(status_code=400, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"no se pudo comprobar el acceso con Marfeel ({type(exc).__name__})")
    estado = marfeel_compass.token_status()
    vence = time.strftime("%d/%m", time.localtime(estado["expires_at"]))
    with state_lock:
        execution_state["logs"].append(f"[✓] Marfeel conectado; el acceso vale hasta el {vence} y se renueva solo.")
    return {"ok": True, "expires": vence, "days_left": estado["days_left"], "renews_until": estado["renews_until"]}


@app.get("/api/download/{filename:path}")
def api_download_file(filename: str):
    filename_clean = urllib.parse.unquote(filename).strip()
    filename_clean = os.path.basename(filename_clean)
    
    allowed_files = [
        "El Tiempo.xlsx",
        "Portafolio.xlsx",
        "TEMAS DEL DÍA.xlsx",
        "TEMAS DEL DIA.xlsx",
        "TEMAS_DEL_DIA.xlsx"
    ]
    
    found_path = None
    for cand in allowed_files:
        if cand.lower() == filename_clean.lower():
            p_dist = os.path.join(DIST_DIR, cand)
            p_base = os.path.join(BASE_DIR, cand)
            if os.path.exists(p_dist):
                found_path = p_dist
                filename_clean = cand
                break
            elif os.path.exists(p_base):
                found_path = p_base
                filename_clean = cand
                break
    
    if not found_path:
        for p in [os.path.join(DIST_DIR, filename_clean), os.path.join(BASE_DIR, filename_clean)]:
            if os.path.exists(p) and filename_clean.endswith(".xlsx"):
                found_path = p
                break

    if not found_path or not os.path.exists(found_path):
        raise HTTPException(status_code=404, detail=f"El archivo '{filename_clean}' no fue encontrado en el servidor.")

    return FileResponse(
        path=found_path,
        filename=filename_clean,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.get("/ping")
@app.get("/health")
@app.get("/api/health")
def health_check():
    return {
        "status": "ok",
        "app": "Flowcats Web",
        "version": "4.0.0",
        "keep_alive": "active",
        "timestamp": time.time()
    }


@app.get("/", response_class=HTMLResponse)
def root_page():
    return _load_index_html()


# Background self-pinging thread for Render
def _start_internal_keep_alive():
    external_url = os.environ.get("RENDER_EXTERNAL_URL") or os.environ.get("KEEP_ALIVE_URL")
    if not external_url:
        return
    
    def _worker():
        time.sleep(60)  # Esperar a que el servidor termine de arrancar
        target = f"{external_url.rstrip('/')}/health"
        print(f"[Anti-Sleep Guard] Iniciado worker de auto-ping hacia {target} cada 10 min.")
        while True:
            try:
                req = urllib.request.Request(target, headers={"User-Agent": "Flowcats-SelfPing/2.0"})
                with urllib.request.urlopen(req, timeout=20) as resp:
                    pass
            except Exception:
                pass
            time.sleep(600)  # Cada 10 minutos
            
    t = threading.Thread(target=_worker, daemon=True)
    t.start()

_start_internal_keep_alive()


WEB_INDEX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web", "index.html")


def _load_index_html() -> str:
    with open(WEB_INDEX, encoding="utf-8") as fh:
        return fh.read().replace("__GROQ_MODEL__", GROQ_MODEL)


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    print(f"[OK] Iniciando Flowcats v2.0 Web en puerto {port}...")
    uvicorn.run("app:app", host="0.0.0.0", port=port, reload=False)
