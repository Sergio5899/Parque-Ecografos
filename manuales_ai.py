# -*- coding: utf-8 -*-
"""
Asistente de manuales: busca en el índice de PDF (hecho con indexar_manuales.py y
dejado en OneDrive) y pide a Gemini (Google, plan gratuito) que responda con esos
fragmentos, citando manual y página.

Variables de entorno:
    GEMINI_API_KEY   clave de https://aistudio.google.com (obligatoria)
    GEMINI_MODEL     opcional; por defecto se prueba gemini-flash-latest y luego otros
"""
import gzip
import json
import os
import re
import shutil
import sqlite3
import tempfile
import threading
import time

import requests

INDEX_ONEDRIVE_PATH = "_app_data/manuales_index.db.gz"
INDEX_LOCAL = os.path.join(tempfile.gettempdir(), "manuales_index.db")
CHECK_EVERY = 600  # s entre comprobaciones de si hay índice nuevo en OneDrive

GEMINI_URL = "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
GEMINI_MODELS = [m for m in [os.environ.get("GEMINI_MODEL")] if m] or [
    "gemini-flash-latest", "gemini-2.5-flash", "gemini-2.0-flash"]

# Si el principal está saturado se prueban estos (los que no existan dan 404 y se saltan).
GEMINI_BACKUP_MODELS = ["gemini-flash-lite-latest", "gemini-2.5-flash-lite", "gemini-2.0-flash-lite"]

MAX_FRAGMENTS = 10
MAX_PER_DOC = 3
MAX_CONTEXT_CHARS = 26000

_lock = threading.Lock()
_index = {"etag": None, "checked": 0.0, "built_at": None, "docs": None}
_model_ok = {"name": None}


class AssistantError(Exception):
    """Error con un mensaje para mostrar tal cual al usuario."""


# ---------------------------------------------------------------- índice
def _graph():
    import graph_client
    return graph_client


def _refresh_index():
    """Descarga el índice de OneDrive si ha cambiado (comprueba cada CHECK_EVERY s)."""
    with _lock:
        have = os.path.exists(INDEX_LOCAL)
        if have and time.time() - _index["checked"] < CHECK_EVERY:
            return
        gc = _graph()
        url = f"{gc.GRAPH_ROOT}/me/drive/root:/{INDEX_ONEDRIVE_PATH}"
        res = requests.get(url, headers=gc._headers(), timeout=30)
        _index["checked"] = time.time()
        if res.status_code == 404:
            if have:
                return
            raise AssistantError("Todavía no hay índice de manuales. Ejecuta indexar_manuales.py en el PC "
                                 "(ver DESPLIEGUE.md) y espera a que OneDrive lo suba.")
        if res.status_code >= 400:
            if have:
                print("WARN: no se pudo comprobar el índice de manuales:", res.status_code)
                return
            raise AssistantError(f"No se pudo leer el índice de manuales de OneDrive ({res.status_code}).")
        item = res.json()
        etag = item.get("eTag")
        if have and etag == _index["etag"]:
            return
        dl = item.get("@microsoft.graph.downloadUrl")
        tmp_gz = INDEX_LOCAL + ".gz.part"
        with requests.get(dl, stream=True, timeout=300) as r:
            r.raise_for_status()
            with open(tmp_gz, "wb") as f:
                for block in r.iter_content(1 << 20):
                    f.write(block)
        tmp_db = INDEX_LOCAL + ".part"
        with gzip.open(tmp_gz, "rb") as src, open(tmp_db, "wb") as dst:
            shutil.copyfileobj(src, dst, 1 << 20)
        os.remove(tmp_gz)
        os.replace(tmp_db, INDEX_LOCAL)
        _index["etag"] = etag
        db = sqlite3.connect(INDEX_LOCAL)
        try:
            meta = dict(db.execute("SELECT k, v FROM meta").fetchall())
        finally:
            db.close()
        _index["built_at"], _index["docs"] = meta.get("built_at"), meta.get("docs")
        print(f"Índice de manuales cargado: {_index['docs']} manuales, hecho el {_index['built_at']}")


_WORD = re.compile(r"[\w][\w\-./]*", re.UNICODE)
_STOP = set("""de la el los las un una unos unas y o a en por para con sin que como cual cuál qué que es son
del al se su sus lo le les me mi mis tu te ya no si sí hay está esta este esto estos estas ese esa
the a an of to in on for and or is are how what which with from by at be it this that do does""".split())


def _fts_query(terms):
    parts = []
    for t in terms:
        words = [w for w in _WORD.findall(t.lower()) if w not in _STOP and len(w) > 1]
        if not words:
            continue
        phrase = " ".join(words)
        parts.append('"' + phrase.replace('"', "") + '"')
        if len(words) > 1:  # además las palabras sueltas, por si no aparece la frase exacta
            parts.extend('"' + w.replace('"', "") + '"' for w in words)
    seen, out = set(), []
    for p in parts:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return " OR ".join(out[:40])


def search(terms):
    q = _fts_query(terms)
    if not q:
        return []
    db = sqlite3.connect(INDEX_LOCAL)
    try:
        rows = db.execute(
            "SELECT title, path, page, body, bm25(chunks, 6.0, 0, 0, 1.0) AS score "
            "FROM chunks WHERE chunks MATCH ? ORDER BY score LIMIT 80", (q,)).fetchall()
    except sqlite3.OperationalError as e:
        print("WARN: búsqueda FTS:", e, q)
        return []
    finally:
        db.close()
    out, per_doc, total = [], {}, 0
    for title, path, page, body, _score in rows:
        if per_doc.get(path, 0) >= MAX_PER_DOC:
            continue
        if total + len(body) > MAX_CONTEXT_CHARS and out:
            break
        per_doc[path] = per_doc.get(path, 0) + 1
        total += len(body)
        out.append({"title": title, "path": path, "page": int(page), "body": body})
        if len(out) >= MAX_FRAGMENTS:
            break
    return out


# ---------------------------------------------------------------- Gemini
def _gemini(prompt, system=None, want_json=False, temperature=0.2):
    key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        raise AssistantError("Falta la clave de Gemini (GEMINI_API_KEY) en Render.")
    body = {"contents": [{"role": "user", "parts": [{"text": prompt}]}],
            "generationConfig": {"temperature": temperature}}
    if system:
        body["systemInstruction"] = {"parts": [{"text": system}]}
    if want_json:
        body["generationConfig"]["responseMimeType"] = "application/json"
    models = ([_model_ok["name"]] if _model_ok["name"] else []) + \
        [m for m in GEMINI_MODELS + GEMINI_BACKUP_MODELS if m != _model_ok["name"]]
    last, busy = None, False
    for model in models:
        res = None
        for attempt in range(2):  # 503/500 = modelo saturado: un reintento y, si no, el siguiente modelo
            res = requests.post(GEMINI_URL.format(model=model), json=body, timeout=90,
                                headers={"x-goog-api-key": key, "Content-Type": "application/json"})
            if res.status_code not in (500, 503):
                break
            print(f"WARN: Gemini {model} saturado ({res.status_code}), intento {attempt + 1}")
            time.sleep(2)
        if res.status_code in (500, 503):
            busy = True
            continue
        if res.status_code == 404:
            last = res
            continue
        if res.status_code == 429:
            raise AssistantError("Se ha alcanzado el límite gratuito de Gemini. Espera un minuto "
                                 "(o hasta mañana si es el límite diario) y vuelve a preguntar.")
        if res.status_code in (400, 401, 403) and "API key" in res.text:
            raise AssistantError("La clave de Gemini (GEMINI_API_KEY) no es válida.")
        if res.status_code >= 400:
            raise AssistantError(f"Gemini ha dado un error ({res.status_code}). Prueba otra vez en un rato.")
        if model not in GEMINI_BACKUP_MODELS:
            _model_ok["name"] = model
        data = res.json()
        try:
            return "".join(p.get("text", "") for p in data["candidates"][0]["content"]["parts"])
        except (KeyError, IndexError):
            raise AssistantError("Gemini no ha devuelto respuesta (puede que la pregunta se haya bloqueado).")
    if busy:
        raise AssistantError("Los servidores gratuitos de Gemini están saturados ahora mismo. "
                             "Prueba otra vez en unos minutos.")
    if not _model_ok.get("discovered"):
        _model_ok["discovered"] = True
        found = _discover_model(key)
        if found:
            _model_ok["name"] = found
            return _gemini(prompt, system=system, want_json=want_json, temperature=temperature)
    raise AssistantError(f"Ningún modelo de Gemini disponible ({last.status_code if last else '?'}). "
                         "Pon GEMINI_MODEL en Render con un modelo válido.")


def _discover_model(key):
    """Si los nombres conocidos ya no existen, pregunta a Google qué modelos hay y elige un 'flash'."""
    try:
        res = requests.get("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200",
                           headers={"x-goog-api-key": key}, timeout=30)
        models = [m for m in res.json().get("models", [])
                  if "generateContent" in m.get("supportedGenerationMethods", [])]
    except Exception as e:
        print("WARN: no se pudo listar modelos de Gemini:", e)
        return None
    names = [m["name"].split("/", 1)[-1] for m in models]
    def rank(n):
        return ("flash" not in n, "lite" in n, any(x in n for x in ("preview", "exp", "tts", "image", "live")), n)
    names.sort(key=rank)
    print("Modelos Gemini disponibles:", names[:10])
    return names[0] if names else None


def _history_text(history):
    lines = []
    for h in (history or [])[-6:]:
        who = "Técnico" if h.get("role") == "user" else "Asistente"
        lines.append(f"{who}: {str(h.get('text', ''))[:800]}")
    return "\n".join(lines)


def _search_terms(question, history):
    prompt = (
        "Eres el buscador de una biblioteca de manuales técnicos de servicio de ecógrafos "
        "(Philips, GE, Siemens, Aloka, Alpinion...). Casi todos están en inglés, algunos en español.\n"
        "Devuelve JSON {\"terminos\": [...]} con 4 a 10 términos de búsqueda para encontrar la respuesta: "
        "modelo de equipo, códigos de error, nombres de piezas y procedimientos, en inglés y, si ayuda, en español. "
        "Términos cortos (1-3 palabras).\n\n"
        f"Conversación previa:\n{_history_text(history) or '(ninguna)'}\n\nPregunta: {question}")
    try:
        data = json.loads(_gemini(prompt, want_json=True, temperature=0))
        terms = [str(t) for t in data.get("terminos", []) if str(t).strip()]
    except AssistantError as e:
        if "clave" in str(e).lower():
            raise
        print("WARN: términos de búsqueda sin Gemini:", e)
        terms = []
    except Exception:
        terms = []
    return terms + [question]


SYSTEM = (
    "Eres el asistente técnico de un ingeniero de servicio de ecógrafos de Comercial Centro Médico. "
    "Responde en español, claro y práctico, con pasos numerados cuando sea un procedimiento. "
    "Básate en los fragmentos de manual que se te dan y cita la fuente con [n] tras cada dato. "
    "Si los fragmentos no contienen la respuesta, dilo claramente; puedes añadir conocimiento general "
    "solo si lo marcas como 'Fuera de los manuales:'. No inventes valores, códigos ni referencias de piezas. "
    "Recuerda las precauciones de seguridad eléctrica cuando el procedimiento lo requiera."
)


def ask(question, history=None):
    question = (question or "").strip()
    if not question:
        raise AssistantError("Escribe una pregunta.")
    _refresh_index()
    frags = search(_search_terms(question, history))
    if frags:
        ctx = "\n\n".join(f"[{i}] {f['title']} — pág. {f['page']}\n{f['body']}" for i, f in enumerate(frags, 1))
    else:
        ctx = "(No se ha encontrado nada relacionado en los manuales indexados.)"
    prompt = (f"Conversación previa:\n{_history_text(history) or '(ninguna)'}\n\n"
              f"Fragmentos de manuales:\n{ctx}\n\nPregunta del técnico: {question}")
    answer = _gemini(prompt, system=SYSTEM)
    sources = [{"n": i, "title": f["title"], "page": f["page"],
                "file": os.path.basename(f["path"].replace("\\", "/"))} for i, f in enumerate(frags, 1)]
    return {"answer": answer.strip(), "sources": sources,
            "index": {"docs": _index["docs"], "built_at": _index["built_at"]}}
