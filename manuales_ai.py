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


# ---------------------------------------------------------------- palabras clave
def _norm(t):
    import unicodedata
    t = unicodedata.normalize("NFD", (t or "").lower())
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    # "hd 11" -> "hd11", "cx 50" -> "cx50", "logiq e9"...
    return re.sub(r"\b([a-z]{1,4})[\s\-]+(\d{1,4})\b", r"\1\2", t)


# Marcas/familias sin números (con números se detectan solos desde los títulos de los manuales).
BRANDS = {"epiq", "affiniti", "clearvue", "envisor", "lumify", "sparq", "logiq", "sonosite", "aloka",
          "prosound", "alpinion", "voluson", "vivid", "acuson", "xporte", "porte", "qlab", "sonoline"}
ALIASES = {"epic": "epiq", "epik": "epiq", "afiniti": "affiniti", "affinity": "affiniti", "afinity": "affiniti",
           "logic": "logiq", "clearview": "clearvue", "clear vue": "clearvue", "envizor": "envisor",
           "sonosyte": "sonosite", "esparq": "sparq", "spark": "sparq"}

# Acción en español -> cómo lo dicen los manuales (casi todos en inglés).
ACTIONS = [
    (("recarga", "recargar", "reinstal", "instalar", "instalacion", "cargar software", "carga de software"),
     ["software installation", "software reload", "reinstall", "software loading", "install software"]),
    (("actualiz", "upgrade", "update"), ["software upgrade", "software update", "upgrade"]),
    (("software", "programa"), ["software"]),
    (("disco", "dvd", "cd "), ["disc", "discs", "dvd", "cd", "media"]),
    (("orden", "secuencia", "pasos", "procedimiento"), ["order", "sequence", "procedure", "steps"]),
    (("backup", "copia de seguridad", "copia seguridad", "salvar config", "guardar config"),
     ["backup", "back up", "presets", "system configuration", "save configuration"]),
    (("restaur", "recuperar"), ["restore", "recovery"]),
    (("calibr",), ["calibration", "calibrate"]),
    (("error", "fallo", "codigo", "avería", "averia", "falla"), ["error", "error code", "fault", "failure"]),
    (("sonda", "transductor"), ["transducer", "probe"]),
    (("bateria",), ["battery"]),
    (("fuente", "alimentacion"), ["power supply"]),
    (("pantalla", "monitor"), ["monitor", "display"]),
    (("tactil",), ["touch screen", "touchscreen"]),
    (("seguridad electrica", "fugas", "esa612", "esa 612"), ["electrical safety", "leakage", "safety test"]),
    (("red", "dicom", "ip "), ["network", "dicom", "ip address"]),
    (("licencia", "opciones", "option"), ["license", "options", "option key"]),
    (("pieza", "repuesto", "referencia", "recambio"), ["part number", "replacement parts", "fru"]),
    (("desmont", "sustitu", "cambiar", "reemplaz", "quitar"), ["removal", "replacement", "remove", "replace"]),
    (("arranc", "encend", "inicia", "boot"), ["boot", "startup", "power on", "start up"]),
    (("disco duro", "hdd", "ssd"), ["hard drive", "hard disk", "hdd"]),
    (("impresora",), ["printer"]),
    (("mantenimiento", " pm", "preventivo"), ["preventive maintenance", "pm procedure"]),
    (("test", "prueba", "diagnost"), ["test", "diagnostics"]),
    (("log", "registro"), ["log files", "logs"]),
    (("contrasena", "password", "clave"), ["password"]),
    (("export", "usb"), ["export", "usb"]),
    (("ventilador",), ["fan"]),
    (("compatib",), ["compatibility", "compatibility matrix"]),
    (("version",), ["version", "software version"]),
]

# Glosario palabra a palabra (raíz en español sin tildes -> términos en inglés de manual de servicio).
# Complementa a ACTIONS para que la búsqueda funcione aunque Gemini no responda.
GLOSSARY = {
    "temperatur": ["temperature", "thermal", "overtemperature"], "calor": ["temperature", "thermal", "overheat"],
    "calent": ["overheat", "temperature"], "sobrecalent": ["overheat", "overtemperature"], "termic": ["thermal"],
    "ventila": ["fan", "airflow", "cooling"], "refriger": ["cooling", "airflow", "fan"], "aire": ["airflow", "air filter"],
    "filtro": ["filter", "air filter"], "polvo": ["dust", "air filter"], "voltaj": ["voltage"], "tension": ["voltage"],
    "corriente": ["current", "ac power"], "fusible": ["fuse"], "enchufe": ["power cord", "outlet"],
    "cable": ["cable", "cabling"], "conector": ["connector"], "placa": ["board", "pcb"], "tarjeta": ["board", "card"],
    "modulo": ["module"], "ebox": ["e-box"], "caja": ["e-box", "enclosure"], "carro": ["cart"], "rueda": ["caster", "wheel"],
    "freno": ["brake", "caster lock"], "teclado": ["keyboard", "control panel"], "panel": ["control panel"],
    "boton": ["button", "key"], "tecla": ["key", "button"], "trackball": ["trackball"], "raton": ["trackball", "mouse"],
    "altavoz": ["speaker", "audio"], "sonido": ["audio", "sound"], "ruido": ["noise", "acoustic noise"],
    "imagen": ["image", "imaging", "image quality"], "artefact": ["artifact", "artifacts"], "ruidos": ["noise"],
    "rayas": ["lines", "artifacts", "streaks"], "lineas": ["lines", "artifacts"], "negra": ["black screen", "no image"],
    "congel": ["freeze", "frozen", "hang"], "colg": ["hang", "freeze", "lockup"], "bloque": ["lockup", "hang", "locked"],
    "reinici": ["reboot", "restart"], "apag": ["shutdown", "power off"], "lento": ["slow", "performance"],
    "doppler": ["doppler"], "color": ["color", "color flow"], "modo": ["mode"], "ganancia": ["gain"],
    "profundidad": ["depth"], "medida": ["measurement"], "medicion": ["measurement"], "informe": ["report"],
    "paciente": ["patient"], "estudio": ["exam", "study"], "exportar": ["export"], "importar": ["import"],
    "almacen": ["storage", "store"], "archivo": ["file", "archive"], "borrar": ["delete", "erase"],
    "disco": ["disc", "disk"], "memoria": ["memory", "usb"], "pendrive": ["usb"], "grabar": ["burn", "record"],
    "imprim": ["print", "printer"], "papel": ["paper", "printer"], "red": ["network"], "wifi": ["wireless", "wifi"],
    "inalambr": ["wireless"], "conexion": ["connection", "network"], "servidor": ["server", "pacs"],
    "worklist": ["worklist", "modality worklist"], "pacs": ["pacs", "dicom"], "remot": ["remote services", "remote"],
    "monitoriz": ["monitoring", "system monitor"], "estado": ["status"], "sensor": ["sensor"],
    "alarma": ["alarm", "warning"], "aviso": ["warning", "message"], "mensaje": ["message", "error message"],
    "pitido": ["beep"], "luz": ["led", "indicator"], "led": ["led", "indicator"], "parpade": ["blinking", "flashing"],
    "diagnost": ["diagnostics", "diagnostic test"], "comprob": ["check", "verify", "test"], "verific": ["verify", "check"],
    "ver ": ["view", "display"], "mirar": ["view", "check", "display"], "consultar": ["view", "check"],
    "ajust": ["adjust", "adjustment", "setup"], "configur": ["configuration", "setup", "settings"],
    "preset": ["presets"], "fecha": ["date", "time"], "hora": ["time", "date"], "idioma": ["language"],
    "usuario": ["user", "login"], "servicio": ["service", "service mode"], "acceso": ["access", "login"],
    "sonda": ["transducer", "probe"], "transduct": ["transducer"], "cristal": ["crystal", "element"],
    "elemento": ["element", "dead elements"], "lente": ["lens"], "conector de sonda": ["transducer connector"],
    "bateri": ["battery"], "carga": ["charge", "charging"], "cargador": ["charger"], "fuente": ["power supply"],
    "ups": ["ups"], "monitor": ["monitor", "display"], "pantalla": ["display", "monitor", "screen"],
    "tactil": ["touch screen"], "brillo": ["brightness"], "contraste": ["contrast"], "disco duro": ["hard drive"],
    "sistema operativo": ["operating system", "windows"], "windows": ["windows"], "bios": ["bios"],
    "version": ["version", "software version"], "licencia": ["license", "option"], "opcion": ["option", "options"],
    "actualiz": ["upgrade", "update"], "instal": ["installation", "install"], "recarg": ["reload", "reinstall"],
    "copia": ["backup", "copy"], "restaur": ["restore"], "calibr": ["calibration"], "limpi": ["cleaning", "clean"],
    "desinfect": ["disinfection", "disinfectant"], "mantenimiento": ["maintenance", "preventive maintenance"],
    "revision": ["inspection", "maintenance check"], "seguridad": ["safety"], "fuga": ["leakage current"],
    "tierra": ["ground", "earth", "protective earth"], "aislamiento": ["insulation"], "pieza": ["part", "fru"],
    "repuesto": ["replacement part", "fru"], "referencia": ["part number", "12nc"], "numero de serie": ["serial number"],
    "desmont": ["removal", "disassembly"], "montar": ["installation", "assembly"], "sustitu": ["replacement", "replace"],
    "cambiar": ["replace", "replacement"], "tornillo": ["screw"], "tapa": ["cover"], "cubierta": ["cover"],
    "error": ["error", "error code"], "fallo": ["failure", "fault"], "averia": ["failure", "fault"],
    "codigo": ["code", "error code"], "log": ["log", "log files"], "registro": ["log", "event log"],
    "arranc": ["boot", "startup"], "encend": ["power on", "boot"], "orden": ["order", "sequence"],
    "paso": ["step", "procedure"], "procedimiento": ["procedure"], "esquema": ["schematic", "diagram"],
    "diagrama": ["diagram", "block diagram"], "compatib": ["compatibility"], "especificacion": ["specifications"],
    "peso": ["weight"], "dimension": ["dimensions"],
}

_vocab = {"etag": None, "models": set()}


def _model_vocab():
    """Nombres de equipos sacados de los títulos de los manuales (hd11, cx50, hdi4000, epiq...)."""
    if _vocab["etag"] == _index["etag"] and _vocab["models"]:
        return _vocab["models"]
    db = sqlite3.connect(INDEX_LOCAL)
    try:
        titles = [t for (t,) in db.execute("SELECT title FROM docs WHERE status = 'ok'")]
    finally:
        db.close()
    models = set()
    for t in titles:
        for tok in re.split(r"[^a-z0-9]+", _norm(t)):
            if tok in BRANDS or (re.search(r"\d", tok) and re.search(r"[a-z]", tok) and 2 <= len(tok) <= 8
                                 and not re.match(r"^(fco|sr|v|rev|r)\d", tok)):
                models.add(tok)
            elif tok.isdigit() and len(tok) == 4 and tok.startswith(("3", "4", "5")) and tok in ("3300",):
                models.add(tok)
    models |= BRANDS
    _vocab.update(etag=_index["etag"], models=models)
    return models


def _detect_models(text):
    import difflib
    t = _norm(text)
    for wrong, right in ALIASES.items():
        t = re.sub(r"\b" + re.escape(wrong) + r"\b", right, t)
    vocab = _model_vocab()
    found = []
    for tok in re.split(r"[^a-z0-9]+", t):
        if len(tok) < 2:
            continue
        if tok in vocab:
            found.append(tok)
        elif len(tok) >= 4 and not tok.isdigit():
            close = difflib.get_close_matches(tok, [b for b in BRANDS if b in vocab], n=1, cutoff=0.8)
            found.extend(close)
    return list(dict.fromkeys(found))


def _action_terms(text):
    t = " " + _norm(text) + " "
    out = []
    for keys, terms in ACTIONS:
        if any(k in t for k in keys):
            out.extend(terms)
    words = re.findall(r"[a-z0-9]+", t)
    for key, terms in GLOSSARY.items():
        k = key.strip()
        if (" " in k and (" " + k) in t) or any(w.startswith(k) for w in words):
            out.extend(terms)
    return list(dict.fromkeys(out))


def _run_fts(q, limit=80):
    db = sqlite3.connect(INDEX_LOCAL)
    try:
        return db.execute(
            "SELECT title, path, page, body, bm25(chunks, 6.0, 0, 0, 1.0) AS score "
            "FROM chunks WHERE chunks MATCH ? ORDER BY score LIMIT ?", (q, limit)).fetchall()
    except sqlite3.OperationalError as e:
        print("WARN: búsqueda FTS:", e, q)
        return []
    finally:
        db.close()


def search(terms, models=None):
    """Si se sabe el equipo, primero busca en los manuales de ese equipo (título), luego en su texto,
    y solo si no sale nada, en todos."""
    tq = _fts_query(terms)
    if not tq:
        return []
    rows, seen = [], set()
    if models:
        mq = " OR ".join('"' + m + '"' for m in models)
        for q in (f"title : ({mq}) AND ({tq})", f"({mq}) AND ({tq})"):
            for r in _run_fts(q):
                if (r[1], r[2], r[3][:50]) not in seen:
                    seen.add((r[1], r[2], r[3][:50]))
                    rows.append(r)
            if len(rows) >= MAX_FRAGMENTS:
                break
    if len(rows) < 3:
        rows += [r for r in _run_fts(tq) if (r[1], r[2], r[3][:50]) not in seen]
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
# Los modelos nuevos "piensan" antes de responder y en el plan gratis eso puede tardar >90 s.
# Se pide pensar poco; cada modelo acepta una forma distinta, así que se prueba y se recuerda la que vale.
_THINKING_OPTIONS = [{"thinkingLevel": "low"}, {"thinkingBudget": 0}, None]
_thinking_ok = {}


def _post_gemini(model, body, key, timeout):
    opts = [_thinking_ok[model]] if model in _thinking_ok else _THINKING_OPTIONS
    res = None
    for opt in opts:
        b = json.loads(json.dumps(body))
        if opt:
            b["generationConfig"]["thinkingConfig"] = opt
        res = requests.post(GEMINI_URL.format(model=model), json=b, timeout=timeout,
                            headers={"x-goog-api-key": key, "Content-Type": "application/json"})
        if res.status_code == 400 and "thinking" in res.text.lower():
            continue  # este modelo no acepta esa opción: probar la siguiente
        if res.status_code < 400:
            _thinking_ok[model] = opt
        return res
    return res


def _gemini(prompt, system=None, want_json=False, temperature=0.2, timeout=40):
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
            try:
                res = _post_gemini(model, body, key, timeout)
            except (requests.Timeout, requests.ConnectionError) as e:
                print(f"WARN: Gemini {model} no responde a tiempo ({type(e).__name__})")
                res = None
                break
            if res.status_code not in (500, 503):
                break
            print(f"WARN: Gemini {model} saturado ({res.status_code}), intento {attempt + 1}")
            time.sleep(2)
        if res is None or res.status_code in (500, 503):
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
        raise AssistantError("Gemini (gratis) está saturado o tarda demasiado ahora mismo. "
                             "Prueba otra vez en unos minutos.")
    if not _model_ok.get("discovered"):
        _model_ok["discovered"] = True
        found = _discover_model(key)
        if found:
            _model_ok["name"] = found
            return _gemini(prompt, system=system, want_json=want_json, temperature=temperature, timeout=timeout)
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
    """Devuelve (términos, equipos). Palabras clave propias + las que proponga Gemini (si responde)."""
    prev = " ".join(str(h.get("text", "")) for h in (history or [])[-4:] if h.get("role") == "user")
    models = _detect_models(question) or _detect_models(prev)  # "¿y los discos?" sigue con el mismo equipo
    local = _action_terms(question)
    prompt = (
        "Eres el buscador de una biblioteca de manuales técnicos de servicio de ecógrafos "
        "(Philips, GE, Siemens, Aloka, Alpinion...). Casi todos están en inglés, algunos en español.\n"
        "Devuelve JSON {\"equipo\": \"modelo del equipo o vacío\", \"terminos\": [...]} con 4 a 8 palabras clave "
        "de la ACCIÓN o tema (no frases enteras): procedimiento, pieza, código de error... en inglés como "
        "las escribiría un manual de servicio (p. ej. software installation, reload, discs, sequence, backup, "
        "calibration). No pongas el modelo en terminos. Términos de 1-3 palabras.\n\n"
        f"Conversación previa:\n{_history_text(history) or '(ninguna)'}\n\nPregunta: {question}")
    try:
        data = json.loads(_gemini(prompt, want_json=True, temperature=0, timeout=20))
        terms = [str(t) for t in data.get("terminos", []) if str(t).strip()]
        if not models and data.get("equipo"):
            models = _detect_models(str(data["equipo"]))
    except AssistantError as e:
        if "clave" in str(e).lower():
            raise
        print("WARN: términos de búsqueda sin Gemini:", e)
        terms = []
    except Exception:
        terms = []
    terms = list(dict.fromkeys(local + terms))
    if not terms:  # ni diccionario ni Gemini: palabras sueltas de la pregunta (sin el modelo)
        skip = set(models) | set(ALIASES)
        terms = [w for w in _WORD.findall(_norm(question)) if w not in _STOP and w not in skip and len(w) > 2]
    return terms, models


SYSTEM = (
    "Eres el asistente técnico de un ingeniero de servicio de ecógrafos de Comercial Centro Médico. "
    "Responde en español, BREVE y directo: ve al grano desde la primera línea, sin introducciones, sin repetir "
    "la pregunta y sin despedidas. Unas 120-150 palabras como máximo, salvo que el procedimiento necesite más pasos. "
    "Da solo lo importante: pasos clave, discos/versiones/referencias, orden, valores y advertencias críticas. "
    "Formato: pasos numerados cortos (1., 2., ...) de una línea cada uno, o guiones (-) para listas; "
    "**negrita** solo para nombres clave (discos, menús, piezas). No uses títulos (#) ni tablas. "
    "Básate en los fragmentos de manual y cita la fuente con [n] al final de cada paso o dato. "
    "Si los fragmentos no contienen la respuesta, dilo en una línea; puedes añadir conocimiento general "
    "solo si lo marcas como 'Fuera de los manuales:'. No inventes valores, códigos ni referencias de piezas. "
    "Si hay riesgo eléctrico, añade una sola línea de precaución."
)


def ask(question, history=None):
    question = (question or "").strip()
    if not question:
        raise AssistantError("Escribe una pregunta.")
    _refresh_index()
    terms, models = _search_terms(question, history)
    print(f"Asistente: equipo={models} términos={terms[:12]}")
    frags = search(terms, models)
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
