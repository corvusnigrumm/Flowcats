# -*- coding: utf-8 -*-
"""
marfeel_compass.py
==================
Lee la audiencia en vivo de Marfeel Compass (hub.marfeel.com/compass/editorial): por cada nota,
lectores en este momento, páginas vistas de hoy y de dónde llega el tráfico.

Cómo se conecta:
- Marfeel entra con la cuenta Microsoft de la empresa, así que el inicio de sesión se hace una vez
  en el PC con el navegador (marfeel_session.json, la misma sesión que usa flowcards_marfeel.py).
- Con esa sesión se pide a Marfeel un token de Compass "recordado 2 semanas" (marfeel_token.json).
- Con el token, los datos se leen directamente de la API de Compass, sin navegador. Por eso el
  token también sirve en la versión web (Render): el .exe se lo envía con "Enviar a la web".
- Cuando el token vence, el PC lo renueva solo con la sesión guardada; la web necesita que el .exe
  vuelva a enviarlo (pasa solo cada vez que el .exe lo renueva).

Uso:
    python marfeel_compass.py --login     # abre Marfeel para iniciar sesión y guarda sesión y token
    python marfeel_compass.py             # prueba la lectura y muestra las 15 notas más leídas
"""

import base64
import json
import os
import sys
import time

import requests

COMPASS_URL = "https://hub.marfeel.com/compass/editorial"
API_BASE = "https://api.newsroom.bi/api"
SESSION_NAME = "marfeel_session.json"
TOKEN_NAME = "marfeel_token.json"
REALTIME_LIMIT = 150          # notas de la vista Realtime: lectores en este momento
TODAY_LIMIT = 350             # notas de la vista Today: acumulado del día
TOKEN_MARGIN_S = 15 * 60      # un token que vence en menos de 15 minutos ya no se usa
LOGIN_TIMEOUT_S = 600
last_renewed = 0.0            # cuándo se renovó el token en esta ejecución (para reenviarlo a la web)


def _prepare_playwright_env() -> None:
    """En el exe, Playwright buscaría Chromium dentro de la carpeta temporal del paquete; se le indica
    la carpeta normal de navegadores de Playwright en este equipo."""
    if getattr(sys, "frozen", False):
        default = os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright")
        if os.path.isdir(default):
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = default


def _launch(pw, headless: bool):
    """Abre Chromium de Playwright; si no está instalado, usa Microsoft Edge (viene con Windows)."""
    try:
        return pw.chromium.launch(headless=headless)
    except Exception as first:
        try:
            return pw.chromium.launch(headless=headless, channel="msedge")
        except Exception:
            raise first


class CompassError(Exception):
    """La lectura de Compass no fue posible (sin sesión, sesión vencida, sin navegador...)."""


def _base_dirs() -> list[str]:
    """Carpetas donde buscar la sesión: junto al exe (dist), la carpeta del proyecto y la del script."""
    dirs = []
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        dirs += [exe_dir, os.path.dirname(exe_dir)]
    dirs.append(os.path.dirname(os.path.abspath(__file__)))
    return dirs


def find_session_file() -> str | None:
    for d in _base_dirs():
        path = os.path.join(d, SESSION_NAME)
        if os.path.exists(path):
            return path
    return None


def default_session_path() -> str:
    return find_session_file() or os.path.join(_base_dirs()[0], SESSION_NAME)


# ───────────────────────────── token de Compass ─────────────────────────────

def token_path() -> str:
    """El token vive junto a la sesión (o en la primera carpeta de búsqueda si aún no hay sesión)."""
    for d in _base_dirs():
        path = os.path.join(d, TOKEN_NAME)
        if os.path.exists(path):
            return path
    return os.path.join(os.path.dirname(default_session_path()), TOKEN_NAME)


def token_expiry(token: str) -> float:
    """Fecha de vencimiento (epoch) que trae el propio token; 0 si no se puede leer."""
    try:
        payload = token.split(".")[1]
        data = json.loads(base64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)))
        return float(data.get("exp") or 0)
    except Exception:
        return 0.0


def save_token(token: str) -> float:
    """Guarda el token y devuelve su vencimiento. Lanza CompassError si no es un token de Compass."""
    exp = token_expiry(token)
    if exp <= time.time():
        raise CompassError("el token de Marfeel no es válido o ya venció")
    with open(token_path(), "w", encoding="utf-8") as fh:
        json.dump({"token": token, "exp": exp, "saved_at": time.time()}, fh)
    return exp


def load_token() -> str | None:
    """Token vigente: el guardado en marfeel_token.json o, si no hay, la variable MARFEEL_TOKEN."""
    candidates = []
    try:
        with open(token_path(), "r", encoding="utf-8") as fh:
            candidates.append(json.load(fh).get("token") or "")
    except (OSError, ValueError):
        pass
    candidates.append(os.environ.get("MARFEEL_TOKEN", "").strip())
    for tok in candidates:
        if tok and token_expiry(tok) > time.time() + TOKEN_MARGIN_S:
            return tok
    return None


def token_status() -> dict:
    """Estado para mostrar en pantalla (nunca incluye el token)."""
    tok = load_token()
    if not tok:
        return {"connected": False, "expires_at": None, "days_left": 0}
    exp = token_expiry(tok)
    return {"connected": True, "expires_at": exp, "days_left": round((exp - time.time()) / 86400, 1)}


def is_configured() -> bool:
    """Hay forma de leer Compass: un token vigente o una sesión del navegador para pedir uno."""
    return bool(load_token() or find_session_file())


def _request_long_token(auth_header: str, keycloak_token: str) -> str:
    """Pide a Marfeel el token de Compass recordado 2 semanas (el mismo que pide la página)."""
    resp = requests.post(f"{API_BASE}/user/getCompassToken",
                         json={"token": keycloak_token, "rememberFor2Weeks": True},
                         headers={"authorization": auth_header, "content-type": "application/json",
                                  "referer": "https://hub.marfeel.com/"}, timeout=30)
    if resp.status_code != 200 or not resp.json().get("token"):
        raise CompassError(f"Marfeel no entregó el token de Compass (HTTP {resp.status_code})")
    return resp.json()["token"]


def _watch_token_request(page, captured: dict) -> None:
    """Anota la petición getCompassToken que Marfeel aceptó al abrir Compass (la página a veces hace
    primero una con credenciales viejas, que recibe 401)."""
    def on_resp(resp):
        if "getCompassToken" not in resp.url or resp.status != 200:
            return
        try:
            req = resp.request
            body = json.loads(req.post_data or "{}")
            captured.update(auth=req.headers.get("authorization", ""), kc=body.get("token", ""))
        except ValueError:
            pass
    page.on("response", on_resp)


def renew_token_with_session(log=print) -> str:
    """Abre Compass invisible con la sesión guardada del PC y obtiene un token nuevo de 2 semanas."""
    session = find_session_file()
    if not session:
        raise CompassError("no hay sesión de Marfeel guardada en este equipo; inicia sesión")
    _prepare_playwright_env()
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise CompassError("Playwright no está instalado") from exc
    captured: dict = {}
    with sync_playwright() as pw:
        try:
            browser = _launch(pw, headless=True)
        except Exception as exc:
            raise CompassError(f"no se pudo abrir Chromium ({str(exc).splitlines()[0][:120]})") from exc
        try:
            ctx = browser.new_context(storage_state=session, viewport={"width": 1600, "height": 1000})
            page = ctx.new_page()
            _watch_token_request(page, captured)
            page.goto(COMPASS_URL, timeout=60000)
            t0 = time.time()
            while not captured.get("kc") and time.time() - t0 < 40:
                if "auth.marfeel.com" in page.url or "login" in page.url:
                    break
                page.wait_for_timeout(500)
            if not captured.get("kc"):
                raise CompassError("la sesión de Marfeel venció; hay que iniciar sesión de nuevo")
            try:  # guardar la sesión renovada para que dure más
                with open(session, "w", encoding="utf-8") as fh:
                    json.dump(ctx.storage_state(), fh)
            except OSError:
                pass
        finally:
            browser.close()
    token = _request_long_token(captured["auth"], captured["kc"])
    save_token(token)
    global last_renewed
    last_renewed = time.time()
    log(f"   [Marfeel] Token renovado; vale hasta el {time.strftime('%d/%m %I:%M %p', time.localtime(token_expiry(token)))}.")
    return token


# ───────────────────────────── lectura de Compass ─────────────────────────────

def _mediums_share(mediums: dict) -> dict:
    total = sum(v for v in mediums.values() if isinstance(v, (int, float))) or 0
    if not total:
        return {}
    return {k: round(100 * v / total) for k, v in mediums.items() if isinstance(v, (int, float))}


def _pv(a: dict) -> int:
    return int(((a.get("metrics") or {}).get("hits::pageViews") or {}).get("value") or 0)


def _read_view(token: str, preset: str, limit: int) -> dict[str, dict]:
    """Una vista de Compass ("realtime" o "today") por API: {url: nota}."""
    body = {"filters": [], "limit": limit, "article": None, "dates": {"preset": preset}, "plotBy": "medium",
            "model": "posts", "tagValue": None, "metrics": ["hits::currentTraffic"], "version": 2}
    resp = requests.post(f"{API_BASE}/traffic/realtime", json=body, timeout=60,
                         headers={"authorization": f"Bearer {token}", "content-type": "application/json",
                                  "referer": "https://hub.marfeel.com/"})
    if resp.status_code in (401, 403):
        raise CompassError("el token de Marfeel venció o no tiene permisos")
    if resp.status_code != 200:
        raise CompassError(f"Compass respondió HTTP {resp.status_code}")
    return {a["url"]: a for a in resp.json().get("main", []) if a.get("url")}


def check_token(token: str) -> None:
    """Comprueba que el token abre Compass (lanza CompassError si no)."""
    _read_view(token, "realtime", 1)


def fetch_compass_articles(log=print) -> list[dict]:
    """Lee Compass en dos vistas: Realtime (lectores en este momento) y Today (acumulado del día).
    Devuelve una lista de notas con: url, title, users_now, users_today, pageviews (de hoy),
    engagement_s, rfv, publish_time, folder, authors, visibility, mediums (visitas de hoy por fuente)
    y mediums_pct. Ordenada por páginas vistas de hoy."""
    t0 = time.time()
    token = load_token()
    if not token:
        if not find_session_file():
            raise CompassError("Marfeel no está conectado (sin token ni sesión guardada)")
        token = renew_token_with_session(log)
    try:
        realtime = _read_view(token, "realtime", REALTIME_LIMIT)
    except CompassError:
        if not find_session_file():  # en la web no hay sesión: el .exe debe enviar un token nuevo
            raise
        token = renew_token_with_session(log)
        realtime = _read_view(token, "realtime", REALTIME_LIMIT)
    try:
        today = _read_view(token, "today", TODAY_LIMIT)
    except CompassError as exc:
        log(f"   [i] Marfeel: no se pudo leer la vista Today ({exc}); se usan solo los datos en vivo.")
        today = {}

    if not realtime and not today:
        raise CompassError("Compass no devolvió notas (¿la cuenta no tiene permisos?)")
    out = []
    for url in set(realtime) | set(today):
        rt, td = realtime.get(url), today.get(url)
        base = td or rt
        metrics = base.get("metrics") or {}
        mediums = {k: v for k, v in (base.get("mediums") or {}).items() if isinstance(v, (int, float))}
        out.append({
            "url": url,
            "title": base.get("title", ""),
            "users_now": int(rt.get("users") or 0) if rt else 0,
            "users_today": int(td.get("users") or 0) if td else None,
            "pageviews": _pv(td) if td else _pv(rt),
            "engagement_s": round(float((metrics.get("hits::avgEngagement") or {}).get("value") or 0)),
            "rfv": round(float((metrics.get("hits::rfv") or {}).get("value") or 0), 1),
            "publish_time": base.get("publishTime"),
            "folder": base.get("folder", ""),
            "authors": [x.get("name") for x in base.get("authors") or [] if x.get("name") and x.get("name") != "Unknown"],
            "visibility": base.get("visibility", ""),
            "mediums": mediums,
            "mediums_pct": _mediums_share(mediums),
        })
    out.sort(key=lambda x: -x["pageviews"])
    log(f"   [Marfeel] {len(out)} notas leídas de Compass ({len(realtime)} en vivo, {len(today)} del día) "
        f"en {time.time() - t0:.0f} s.")
    return out


# ───────────────────────────── inicio de sesión y web ─────────────────────────────

def login_interactive(log=print) -> bool:
    """Abre Marfeel visible para que el usuario inicie sesión; guarda la sesión y el token de 2 semanas."""
    _prepare_playwright_env()
    from playwright.sync_api import sync_playwright
    session = default_session_path()
    captured: dict = {}
    with sync_playwright() as pw:
        browser = _launch(pw, headless=False)
        ctx = browser.new_context(viewport={"width": 1400, "height": 860})
        page = ctx.new_page()
        _watch_token_request(page, captured)
        page.goto("https://hub.marfeel.com/compass", timeout=60000)
        log("   [Marfeel] Inicia sesión en la ventana que se abrió (tienes 10 minutos).")
        t0 = time.time()
        while time.time() - t0 < LOGIN_TIMEOUT_S and not captured.get("kc"):
            try:
                page.wait_for_timeout(1500)
            except Exception:
                break  # el usuario cerró la ventana
        if captured.get("kc"):
            page.wait_for_timeout(3000)
            with open(session, "w", encoding="utf-8") as fh:
                json.dump(ctx.storage_state(), fh)
            log("   [Marfeel] Sesión guardada.")
        try:
            browser.close()
        except Exception:
            pass
    if not captured.get("kc"):
        return False
    try:
        save_token(_request_long_token(captured["auth"], captured["kc"]))
        global last_renewed
        last_renewed = time.time()
    except (CompassError, requests.RequestException) as exc:
        log(f"   [!] Marfeel: la sesión quedó guardada pero no se obtuvo el token ({exc}).")
    return True


def send_token_to_web(web_url: str, link_key: str, token: str | None = None) -> dict:
    """Envía el token vigente a la versión web (endpoint /api/marfeel/token). Devuelve su respuesta."""
    token = token or load_token()
    if not token:
        raise CompassError("no hay token de Marfeel vigente para enviar; inicia sesión primero")
    url = web_url.rstrip("/") + "/api/marfeel/token"
    try:
        resp = requests.post(url, json={"token": token, "key": link_key}, timeout=90)
    except requests.RequestException as exc:
        raise CompassError(f"no se pudo conectar con la web ({type(exc).__name__})") from exc
    try:
        data = resp.json()
    except ValueError:
        data = {}
    if resp.status_code != 200:
        raise CompassError(data.get("detail") or f"la web respondió HTTP {resp.status_code}")
    return data


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if "--login" in sys.argv:
        sys.exit(0 if login_interactive() else 1)
    try:
        for a in fetch_compass_articles()[:15]:
            print(f"{a['users_now']:>6} ahora | {a['pageviews']:>8} vistas hoy | {a['publish_time']} | {a['title'][:70]}")
    except CompassError as exc:
        print(f"[!] {exc}")
        sys.exit(1)
