# -*- coding: utf-8 -*-
"""
marfeel_compass.py
==================
Lee la audiencia en vivo de Marfeel Compass (hub.marfeel.com/compass/editorial): por cada nota,
lectores en este momento, páginas vistas de hoy y de dónde llega el tráfico.

Cómo se conecta (marfeel_token.json guarda el acceso; nunca se sube a git):
- Marfeel entra con la cuenta Microsoft de la empresa: el inicio de sesión siempre lo hace una
  persona en un navegador (en cualquier computador).
- De esa sesión sale un "código de acceso" (el refresh token de Marfeel, válido mientras dure la
  sesión, unos 11 días). Se obtiene con el marcador "Flowcats · copiar acceso" desde
  hub.marfeel.com, o lo toma solo el .exe del PC.
- Con el código, el programa pide sin navegador un token de Compass de 2 semanas y lo renueva
  cada día mientras el código siga vigente. Así cada inicio de sesión da hasta ~25 días de datos.
- Con el token de Compass los datos se leen directamente de la API, sin navegador: funciona igual
  en el .exe y en la versión web (Render).

Uso:
    python marfeel_compass.py --login     # abre Marfeel para iniciar sesión y guarda sesión y acceso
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
KEYCLOAK_TOKEN_URL = "https://auth.marfeel.com/auth/realms/marfeel/protocol/openid-connect/token"
KEYCLOAK_CLIENT = "compass"
CODE_PREFIX = "FLOWCATS:"     # el marcador antepone esto al código para reconocerlo al pegarlo
SESSION_NAME = "marfeel_session.json"
TOKEN_NAME = "marfeel_token.json"
REALTIME_LIMIT = 150          # notas de la vista Realtime: lectores en este momento
TODAY_LIMIT = 350             # notas de la vista Today: acumulado del día
TOKEN_MARGIN_S = 15 * 60      # un token que vence en menos de 15 minutos ya no se usa
RENEW_EVERY_S = 24 * 3600     # con código vigente, el token de 2 semanas se renueva una vez al día
RETRY_AFTER_FAIL_S = 10 * 60  # si una renovación falla, no se reintenta antes de 10 minutos
LOGIN_TIMEOUT_S = 600
last_renewed = 0.0            # cuándo se renovó el acceso en esta ejecución (para reenviarlo a la web)
_last_auto_attempt = 0.0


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


# ───────────────────────────── acceso guardado ─────────────────────────────

def token_path() -> str:
    """El acceso vive junto a la sesión (o en la primera carpeta de búsqueda si aún no hay sesión)."""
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


def _read_store() -> dict:
    try:
        with open(token_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
            return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_token(token: str, refresh: str | None = None) -> float:
    """Guarda el token de Compass (y el código de acceso, si viene). Devuelve el vencimiento del token."""
    exp = token_expiry(token)
    if exp <= time.time():
        raise CompassError("el token de Marfeel no es válido o ya venció")
    store = _read_store()
    store.update({"token": token, "exp": exp, "saved_at": time.time()})
    if refresh:
        store.update({"refresh": refresh, "refresh_exp": token_expiry(refresh)})
    with open(token_path(), "w", encoding="utf-8") as fh:
        json.dump(store, fh)
    return exp


def _stored_refresh() -> str | None:
    store = _read_store()
    ref = store.get("refresh") or ""
    if ref and token_expiry(ref) > time.time() + 60:
        return ref
    return None


def load_token(auto_renew: bool = True) -> str | None:
    """Token de Compass vigente. Si hay código de acceso vigente y el token tiene más de un día, se
    renueva antes (sin navegador), para que siempre queden ~2 semanas por delante."""
    global _last_auto_attempt
    store = _read_store()
    tok = store.get("token") or ""
    stale = time.time() - float(store.get("saved_at") or 0) > RENEW_EVERY_S
    weak = token_expiry(tok) <= time.time() + TOKEN_MARGIN_S
    if auto_renew and (stale or weak) and _stored_refresh() and time.time() - _last_auto_attempt > RETRY_AFTER_FAIL_S:
        _last_auto_attempt = time.time()
        try:
            tok = renew_token_with_refresh(log=lambda *_: None)
        except Exception:
            pass
    for cand in (tok, os.environ.get("MARFEEL_TOKEN", "").strip()):
        if cand and token_expiry(cand) > time.time() + TOKEN_MARGIN_S:
            return cand
    return None


def token_status() -> dict:
    """Estado para mostrar en pantalla (nunca incluye el token ni el código)."""
    tok = load_token()
    ref = _stored_refresh()
    renews_until = token_expiry(ref) if ref else None
    if not tok:
        return {"connected": False, "expires_at": None, "days_left": 0, "renews_until": renews_until}
    exp = token_expiry(tok)
    return {"connected": True, "expires_at": exp, "days_left": round((exp - time.time()) / 86400, 1),
            "renews_until": renews_until}


def is_configured() -> bool:
    """Hay forma de leer Compass: acceso vigente, código para renovarlo o una sesión del navegador."""
    return bool(load_token() or _stored_refresh() or find_session_file())


# ───────────────────────────── obtener y renovar el acceso ─────────────────────────────

def _request_long_token(keycloak_token: str, auth_header: str | None = None) -> str:
    """Pide a Marfeel el token de Compass recordado 2 semanas (el mismo que pide la página)."""
    resp = requests.post(f"{API_BASE}/user/getCompassToken",
                         json={"token": keycloak_token, "rememberFor2Weeks": True},
                         headers={"authorization": auth_header or f"Bearer {keycloak_token}",
                                  "content-type": "application/json", "referer": "https://hub.marfeel.com/"},
                         timeout=30)
    if resp.status_code != 200 or not resp.json().get("token"):
        raise CompassError(f"Marfeel no entregó el token de Compass (HTTP {resp.status_code})")
    return resp.json()["token"]


def parse_access_code(code: str) -> str:
    """Código pegado por el usuario (con o sin el prefijo del marcador) -> refresh token de Marfeel."""
    code = (code or "").strip().strip('"').strip()
    if code.upper().startswith(CODE_PREFIX):
        code = code[len(CODE_PREFIX):].strip()
    if code.count(".") != 2 or token_expiry(code) <= time.time():
        raise CompassError("el código de acceso no es válido o ya venció; cópialo de nuevo desde Marfeel")
    return code


def renew_token_with_refresh(refresh: str | None = None, log=print) -> str:
    """Con el código de acceso (refresh token de Marfeel) pide, sin navegador, un token de Compass
    nuevo de 2 semanas y lo guarda junto con el código."""
    global last_renewed
    refresh = refresh or _stored_refresh()
    if not refresh:
        raise CompassError("no hay código de acceso de Marfeel vigente")
    resp = requests.post(KEYCLOAK_TOKEN_URL, timeout=30, data={
        "grant_type": "refresh_token", "client_id": KEYCLOAK_CLIENT, "refresh_token": refresh})
    if resp.status_code != 200:
        raise CompassError("la sesión de Marfeel terminó; inicia sesión de nuevo y vuelve a conectar")
    data = resp.json()
    token = _request_long_token(data["access_token"])
    save_token(token, data.get("refresh_token") or refresh)
    last_renewed = time.time()
    log(f"   [Marfeel] Acceso renovado; vale hasta el {time.strftime('%d/%m %I:%M %p', time.localtime(token_expiry(token)))}.")
    return token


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


def _page_refresh_token(page) -> str | None:
    """El código de acceso que la página de Marfeel guarda en su almacenamiento local."""
    try:
        raw = page.evaluate("localStorage.getItem('kcToken')")
        return (json.loads(raw) or {}).get("refreshToken") if raw else None
    except Exception:
        return None


def renew_token_with_session(log=print) -> str:
    """Abre Compass invisible con la sesión guardada del PC y obtiene un acceso nuevo de 2 semanas
    (y el código de acceso para renovarlo después sin navegador)."""
    global last_renewed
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
            refresh = _page_refresh_token(page)
            try:  # guardar la sesión renovada para que dure más
                with open(session, "w", encoding="utf-8") as fh:
                    json.dump(ctx.storage_state(), fh)
            except OSError:
                pass
        finally:
            browser.close()
    token = _request_long_token(captured["kc"], captured["auth"])
    save_token(token, refresh)
    last_renewed = time.time()
    log(f"   [Marfeel] Acceso renovado; vale hasta el {time.strftime('%d/%m %I:%M %p', time.localtime(token_expiry(token)))}.")
    return token


def renew_token(log=print) -> str:
    """Renueva el acceso: primero con el código guardado (sin navegador) y, si no hay o venció,
    con la sesión del navegador de este PC."""
    if _stored_refresh():
        try:
            return renew_token_with_refresh(log=log)
        except CompassError:
            if not find_session_file():
                raise
    return renew_token_with_session(log)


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
        if not (_stored_refresh() or find_session_file()):
            raise CompassError("Marfeel no está conectado (sin acceso, código ni sesión guardada)")
        token = renew_token(log)
    try:
        realtime = _read_view(token, "realtime", REALTIME_LIMIT)
    except CompassError:
        if not (_stored_refresh() or find_session_file()):
            raise
        token = renew_token(log)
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
    """Abre Marfeel visible para que el usuario inicie sesión; guarda la sesión y el acceso de 2 semanas."""
    global last_renewed
    _prepare_playwright_env()
    from playwright.sync_api import sync_playwright
    session = default_session_path()
    captured: dict = {}
    refresh = None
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
            refresh = _page_refresh_token(page)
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
        save_token(_request_long_token(captured["kc"], captured["auth"]), refresh)
        last_renewed = time.time()
    except (CompassError, requests.RequestException) as exc:
        log(f"   [!] Marfeel: la sesión quedó guardada pero no se obtuvo el acceso ({exc}).")
    return True


def send_token_to_web(web_url: str, link_key: str) -> dict:
    """Envía el acceso vigente (y el código para renovarlo) a la versión web. Devuelve su respuesta."""
    token = load_token()
    refresh = _stored_refresh()
    if not token and not refresh:
        raise CompassError("no hay acceso de Marfeel vigente para enviar; inicia sesión primero")
    url = web_url.rstrip("/") + "/api/marfeel/token"
    payload = {"key": link_key, "token": token or "", "refresh": refresh or ""}
    try:
        resp = requests.post(url, json=payload, timeout=90)
    except requests.RequestException as exc:
        raise CompassError(f"no se pudo conectar con la web ({type(exc).__name__})") from exc
    try:
        data = resp.json()
    except ValueError:
        data = {}
    if resp.status_code != 200:
        detail = data.get("detail") if isinstance(data, dict) else None
        if resp.status_code == 404 and not detail:
            detail = f"la dirección {web_url} no tiene Flowcats actualizado (revisa FLOWCATS_WEB_URL)"
        raise CompassError(detail or f"la web respondió HTTP {resp.status_code}")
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
