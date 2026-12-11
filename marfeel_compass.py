# -*- coding: utf-8 -*-
"""
marfeel_compass.py
==================
Lee la audiencia en vivo de Marfeel Compass (hub.marfeel.com/compass/editorial) con la sesión
guardada en marfeel_session.json, la misma que usa flowcards_marfeel.py.

No llama a la API por fuera: abre Compass en un navegador invisible, pulsa "See more" y anota las
respuestas que la propia página recibe. Por cada nota devuelve lectores en este momento, páginas
vistas de hoy y de dónde llega el tráfico.

Solo funciona donde haya sesión de Marfeel (el exe en este equipo). En Render no hay sesión y el
programa sigue sin estos datos.

Uso:
    python marfeel_compass.py --login     # abre Marfeel para iniciar sesión y guarda la sesión
    python marfeel_compass.py             # prueba la lectura y muestra las 15 notas más leídas
"""

import json
import os
import sys
import time

COMPASS_URL = "https://hub.marfeel.com/compass/editorial"
SESSION_NAME = "marfeel_session.json"
SEE_MORE_CLICKS = 10          # ~20 notas por clic: unas 240 notas en total
LOGIN_TIMEOUT_S = 600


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


def _mediums_share(mediums: dict) -> dict:
    total = sum(v for v in mediums.values() if isinstance(v, (int, float))) or 0
    if not total:
        return {}
    return {k: round(100 * v / total) for k, v in mediums.items() if isinstance(v, (int, float))}


def fetch_compass_articles(see_more_clicks: int = SEE_MORE_CLICKS, log=print) -> list[dict]:
    """Devuelve [{url, title, users, pageviews, publish_time, folder, mediums_pct}] ordenadas por lectores."""
    session = find_session_file()
    if not session:
        raise CompassError("no hay sesión de Marfeel guardada (marfeel_session.json)")
    _prepare_playwright_env()
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise CompassError("Playwright no está instalado") from exc

    arts: dict[str, dict] = {}

    def on_resp(resp):
        if "traffic/realtime" not in resp.url or resp.status != 200:
            return
        try:
            req = json.loads(resp.request.post_data or "{}")
            if req.get("model") != "posts" or req.get("filters"):
                return
            for a in resp.json().get("main", []):
                if a.get("url"):
                    arts[a["url"]] = a
        except Exception:
            pass

    t0 = time.time()
    with sync_playwright() as pw:
        try:
            browser = _launch(pw, headless=True)
        except Exception as exc:
            raise CompassError(f"no se pudo abrir Chromium ({str(exc).splitlines()[0][:120]})") from exc
        try:
            ctx = browser.new_context(storage_state=session, viewport={"width": 1600, "height": 1000})
            page = ctx.new_page()
            page.on("response", on_resp)
            page.goto(COMPASS_URL, timeout=60000)
            try:
                page.wait_for_load_state("networkidle", timeout=40000)
            except Exception:
                pass
            if "auth.marfeel.com" in page.url or "login" in page.url:
                raise CompassError("la sesión de Marfeel venció; hay que iniciar sesión de nuevo")
            for _ in range(see_more_clicks):
                btn = page.get_by_text("See more", exact=True)
                if not btn.count():
                    break
                try:
                    btn.first.scroll_into_view_if_needed(timeout=5000)
                    btn.first.click(timeout=5000)
                except Exception:
                    break
                page.wait_for_timeout(1800)
            page.wait_for_timeout(1000)
            # Guardar la sesión renovada para que dure más.
            try:
                with open(session, "w", encoding="utf-8") as fh:
                    json.dump(ctx.storage_state(), fh)
            except OSError:
                pass
        finally:
            browser.close()

    if not arts:
        raise CompassError("Compass no devolvió notas (¿cambió la página o la sesión no tiene permisos?)")
    out = []
    for a in arts.values():
        out.append({
            "url": a["url"],
            "title": a.get("title", ""),
            "users": int(a.get("users") or 0),
            "pageviews": int(((a.get("metrics") or {}).get("hits::pageViews") or {}).get("value") or 0),
            "publish_time": a.get("publishTime"),
            "folder": a.get("folder", ""),
            "mediums_pct": _mediums_share(a.get("mediums") or {}),
        })
    out.sort(key=lambda x: -x["users"])
    log(f"   [Marfeel] {len(out)} notas leídas de Compass en {time.time() - t0:.0f} s.")
    return out


def login_interactive(log=print) -> bool:
    """Abre Marfeel visible para que el usuario inicie sesión; guarda la sesión al entrar a Compass."""
    _prepare_playwright_env()
    from playwright.sync_api import sync_playwright
    session = default_session_path()
    ok = {"v": False}
    with sync_playwright() as pw:
        browser = _launch(pw, headless=False)
        ctx = browser.new_context(viewport={"width": 1400, "height": 860})
        page = ctx.new_page()
        page.on("response", lambda r: ok.update(v=True) if "getCompassToken" in r.url and r.status == 200 else None)
        page.goto("https://hub.marfeel.com/compass", timeout=60000)
        log("   [Marfeel] Inicia sesión en la ventana que se abrió (tienes 10 minutos).")
        t0 = time.time()
        while time.time() - t0 < LOGIN_TIMEOUT_S and not ok["v"]:
            try:
                page.wait_for_timeout(1500)
            except Exception:
                break  # el usuario cerró la ventana
        if ok["v"]:
            page.wait_for_timeout(3000)
            with open(session, "w", encoding="utf-8") as fh:
                json.dump(ctx.storage_state(), fh)
            log("   [Marfeel] Sesión guardada.")
        try:
            browser.close()
        except Exception:
            pass
    return ok["v"]


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    if "--login" in sys.argv:
        sys.exit(0 if login_interactive() else 1)
    try:
        for a in fetch_compass_articles()[:15]:
            print(f"{a['users']:>6} ahora | {a['pageviews']:>8} vistas | {a['title'][:80]}")
    except CompassError as exc:
        print(f"[!] {exc}")
        sys.exit(1)
