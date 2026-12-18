# -*- coding: utf-8 -*-
"""
Gestiona el token de acceso a Microsoft Graph a partir de un refresh token.

Microsoft caduca cada refresh token a los 90 días, pero cada vez que se usa
entrega uno nuevo. Para no depender del valor fijo de MS_REFRESH_TOKEN (que se
quedaría viejo), el más reciente se guarda en la propia variable de entorno del
servicio de Render a través de su API, y al arrancar se lee de ahí. Hace falta
RENDER_API_KEY; RENDER_SERVICE_ID lo pone Render solo. Sin ellas (uso local) se
usa MS_REFRESH_TOKEN tal cual.

Además se deja una copia en OneDrive (_app_data/refresh_token.txt), compartida
con Gastos de viajes.
"""
import os
import time
import threading

import msal
import requests

TENANT_ID = os.environ.get("MS_TENANT_ID", "")
CLIENT_ID = os.environ.get("MS_CLIENT_ID", "")
CLIENT_SECRET = os.environ.get("MS_CLIENT_SECRET", "")
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["Files.ReadWrite", "User.Read"]
REDIRECT_URI = "http://localhost:8400/callback"

REFRESH_TOKEN_ONEDRIVE_PATH = "_app_data/refresh_token.txt"
REFRESH_TOKEN_ENV_KEY = "MS_REFRESH_TOKEN"

RENDER_API_KEY = os.environ.get("RENDER_API_KEY", "")
RENDER_SERVICE_ID = os.environ.get("RENDER_SERVICE_ID", "")
RENDER_ENV_URL = f"https://api.render.com/v1/services/{RENDER_SERVICE_ID}/env-vars/{REFRESH_TOKEN_ENV_KEY}"

# Gastos de viajes y Parque de Ecógrafos usan la misma app de Azure y la misma cuenta, así que el
# token de una vale para la otra: si el propio ha caducado, se prueba el que tenga guardado la otra.
RENDER_SERVICES = {
    "gastos-viajes": "srv-dav2gm17lnhs73ahqdt0",
    "parque-ecografos": "srv-dag7gttbedkc73fp99eg",
}

def _clean(rt):
    """Un refresh token no lleva espacios: al copiarlo de la terminal a veces se cuelan saltos de línea."""
    return "".join((rt or "").split()) or None


_lock = threading.RLock()
_state = {
    "refresh_token": _clean(os.environ.get(REFRESH_TOKEN_ENV_KEY)),
    "access_token": None,
    "expires_at": 0,
    "tried_render": False,
    "tried_onedrive_sync": False,
}


class NotConfigured(Exception):
    pass


class TokenExpired(Exception):
    """El refresh token ya no vale: hay que generar otro con bootstrap_auth.py."""


def confidential_app():
    if not (TENANT_ID and CLIENT_ID and CLIENT_SECRET):
        raise NotConfigured("Faltan MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET.")
    return msal.ConfidentialClientApplication(CLIENT_ID, authority=AUTHORITY, client_credential=CLIENT_SECRET)


def _exchange_refresh_token(rt):
    app = confidential_app()
    result = app.acquire_token_by_refresh_token(rt, scopes=SCOPES)
    if "access_token" not in result:
        if result.get("error") == "invalid_grant":
            raise TokenExpired(str(result.get("error_description") or result))
        raise RuntimeError("No se pudo renovar el token: " + str(result.get("error_description") or result))
    return result


def _render_enabled():
    return bool(RENDER_API_KEY and RENDER_SERVICE_ID)


def _render_headers():
    return {"Authorization": "Bearer " + RENDER_API_KEY, "Accept": "application/json"}


def _load_from_render(service_id=None):
    """Valor actual de MS_REFRESH_TOKEN guardado en Render (puede ser más nuevo que el del arranque)."""
    url = RENDER_ENV_URL
    if service_id:
        url = f"https://api.render.com/v1/services/{service_id}/env-vars/{REFRESH_TOKEN_ENV_KEY}"
    try:
        res = requests.get(url, headers=_render_headers(), timeout=15)
        if res.status_code == 200:
            return _clean(res.json().get("value"))
        print(f"WARN: Render API GET env var -> {res.status_code}: {res.text[:200]}")
    except Exception as e:
        print("WARN: no se pudo leer el refresh token de Render:", e)
    return None


def _save_to_render(rt):
    try:
        res = requests.put(RENDER_ENV_URL, headers=_render_headers(), json={"value": rt}, timeout=15)
        if res.status_code >= 400:
            print(f"WARN: Render API PUT env var -> {res.status_code}: {res.text[:200]}")
    except Exception as e:
        print("WARN: no se pudo guardar el refresh token en Render:", e)


def _maybe_load_from_render():
    if _state["tried_render"] or not _render_enabled():
        return
    _state["tried_render"] = True
    stored = _load_from_render()
    if stored:
        _state["refresh_token"] = stored


def _maybe_sync_from_onedrive():
    """Best-effort: si hay un refresh token más reciente guardado en OneDrive, úsalo."""
    if _state["tried_onedrive_sync"]:
        return
    _state["tried_onedrive_sync"] = True
    try:
        import graph_client
        data = graph_client.download_bytes_by_path(REFRESH_TOKEN_ONEDRIVE_PATH)
        if data:
            stored = data.decode().strip()
            if stored and stored != _state["refresh_token"]:
                result = _exchange_refresh_token(stored)
                _state["refresh_token"] = stored
                _apply_result(result)
    except Exception as e:
        print("WARN: no se pudo sincronizar el refresh token desde OneDrive:", e)


def _persist_refresh_token(rt):
    if _render_enabled():
        _save_to_render(rt)
    try:
        import graph_client
        graph_client.upload_bytes_by_path(REFRESH_TOKEN_ONEDRIVE_PATH, rt.encode())
    except Exception as e:
        print("WARN: no se pudo guardar el refresh token en OneDrive:", e)


def _apply_result(result):
    _state["access_token"] = result["access_token"]
    _state["expires_at"] = time.time() + result.get("expires_in", 3600)
    new_rt = result.get("refresh_token")
    if new_rt and new_rt != _state["refresh_token"]:
        _state["refresh_token"] = new_rt
        _persist_refresh_token(new_rt)


def get_access_token():
    with _lock:
        if _state["access_token"] and time.time() < _state["expires_at"] - 60:
            return _state["access_token"]
        _maybe_load_from_render()
        if not _state["refresh_token"]:
            raise NotConfigured(
                "No hay refresh token configurado (MS_REFRESH_TOKEN). "
                "Ejecuta bootstrap_auth.py para generarlo."
            )
        try:
            result = _exchange_refresh_token(_state["refresh_token"])
        except TokenExpired:
            if not _render_enabled():
                raise
            # Puede que haya un token más nuevo en Render (el propio, puesto después de arrancar,
            # o el de la otra app). Se prueban por orden; el que funcione se guarda como propio.
            tried = {_state["refresh_token"]}
            candidates = [None] + [sid for sid in RENDER_SERVICES.values() if sid != RENDER_SERVICE_ID]
            result = None
            for sid in candidates:
                fresh = _load_from_render(sid)
                if not fresh or fresh in tried:
                    continue
                tried.add(fresh)
                try:
                    result = _exchange_refresh_token(fresh)
                except TokenExpired:
                    continue
                _state["refresh_token"] = fresh
                _persist_refresh_token(fresh)
                break
            if result is None:
                raise
        _apply_result(result)
        _maybe_sync_from_onedrive()
        return _state["access_token"]
