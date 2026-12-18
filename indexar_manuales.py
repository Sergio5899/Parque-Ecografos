# -*- coding: utf-8 -*-
"""
Prepara el índice de búsqueda de manuales que usa el Asistente de Parque Ecos.

Se ejecuta en el PC (no en Render): lee el texto de los PDF de la carpeta de
manuales, lo guarda en una base SQLite con búsqueda de texto (FTS5) y deja una
copia comprimida en OneDrive (_app_data/manuales_index.db.gz). OneDrive la sube
sola y la app la descarga cuando cambia.

Uso:
    python indexar_manuales.py            # carpeta US por defecto
    python indexar_manuales.py "C:\\ruta\\a\\otra\\carpeta" "C:\\otra\\más"

Solo vuelve a leer los PDF nuevos o modificados, así que repetirlo es rápido.
Los PDF escaneados (imágenes sin texto) se saltan.
Necesita: pip install pymupdf
"""
import gzip
import os
import re
import shutil
import sqlite3
import sys
import time

try:
    import pymupdf
except ImportError:
    sys.exit("Falta PyMuPDF. Instálalo con:  python -m pip install pymupdf")

HOME = os.path.expanduser("~")
DEFAULT_FOLDERS = [
    os.path.join(HOME, "Comercial Centro Médico", "CCM Servicio - Documentos", "Manuales Técnicos", "US"),
]
ONEDRIVE_APP_DATA = os.path.join(HOME, "OneDrive - Comercial Centro Médico", "_app_data")
OUTPUT_GZ = os.path.join(ONEDRIVE_APP_DATA, "manuales_index.db.gz")
# Copia de trabajo fuera de OneDrive/SharePoint (si no, se sincronizaría a cada cambio).
LOCAL_DB = os.path.join(HOME, "manuales_index", "manuales_index.db")

CHUNK_CHARS = 2000      # tamaño de cada trozo de texto
MIN_DOC_CHARS = 200     # menos que esto = PDF escaneado o vacío


def _open_db():
    os.makedirs(os.path.dirname(LOCAL_DB), exist_ok=True)
    db = sqlite3.connect(LOCAL_DB)
    db.executescript("""
        CREATE TABLE IF NOT EXISTS docs(
            path TEXT PRIMARY KEY, title TEXT, mtime REAL, size INTEGER,
            pages INTEGER, chars INTEGER, status TEXT);
        CREATE VIRTUAL TABLE IF NOT EXISTS chunks USING fts5(
            title, path UNINDEXED, page UNINDEXED, body,
            tokenize = 'unicode61 remove_diacritics 2');
        CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
    """)
    return db


def _title(path, root):
    rel = os.path.relpath(path, os.path.dirname(root))
    parts = rel.replace("\\", "/").split("/")
    name = os.path.splitext(parts[-1])[0]
    folders = [p for p in parts[1:-1] if p.lower() not in ("manuales", "manual")]
    return " / ".join(folders + [name])


def _clean(text):
    text = text.replace("\u00ad", "")
    text = re.sub(r"[ \t\u00a0]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    return text.strip()


def _split(text):
    if len(text) <= CHUNK_CHARS * 1.25:
        return [text]
    out, start = [], 0
    while start < len(text):
        end = min(len(text), start + CHUNK_CHARS)
        if end < len(text):
            cut = text.rfind("\n", start + CHUNK_CHARS // 2, end)
            end = cut if cut > 0 else end
        out.append(text[start:end].strip())
        start = end
    return [c for c in out if c]


def _index_pdf(db, path, title):
    doc = pymupdf.open(path)
    try:
        if doc.needs_pass:
            return 0, 0, "protegido"
        rows, total = [], 0
        for i, page in enumerate(doc, start=1):
            text = _clean(page.get_text("text") or "")
            total += len(text)
            for piece in _split(text):
                rows.append((title, path, i, piece))
        if total < MIN_DOC_CHARS:
            return len(doc), total, "sin texto (escaneado)"
        db.executemany("INSERT INTO chunks(title, path, page, body) VALUES (?,?,?,?)", rows)
        return len(doc), total, "ok"
    finally:
        doc.close()


def main(folders):
    db = _open_db()
    known = {r[0]: (r[1], r[2]) for r in db.execute("SELECT path, mtime, size FROM docs")}
    seen, seen_keys = set(), set()
    stats = {"nuevos": 0, "sin_cambios": 0, "duplicados": 0, "sin_texto": 0, "errores": 0}
    t0 = time.time()

    pdfs = []
    for root in folders:
        if not os.path.isdir(root):
            print(f"AVISO: no existe la carpeta {root}")
            continue
        for dirpath, _dirs, files in os.walk(root):
            for f in files:
                if f.lower().endswith(".pdf"):
                    pdfs.append((root, os.path.join(dirpath, f)))
    print(f"{len(pdfs)} PDF encontrados.")

    for n, (root, path) in enumerate(sorted(pdfs, key=lambda x: x[1].lower()), start=1):
        try:
            st = os.stat(path)
        except OSError as e:
            print(f"  ERROR {path}: {e}")
            stats["errores"] += 1
            continue
        key = (os.path.basename(path).lower(), st.st_size)
        if key in seen_keys:  # el mismo manual copiado en dos sitios
            stats["duplicados"] += 1
            continue
        seen_keys.add(key)
        seen.add(path)
        if known.get(path) == (st.st_mtime, st.st_size):
            stats["sin_cambios"] += 1
            continue
        title = _title(path, root)
        print(f"[{n}/{len(pdfs)}] {title}  ({st.st_size // 1048576} MB)", flush=True)
        db.execute("DELETE FROM chunks WHERE path = ?", (path,))
        try:
            pages, chars, status = _index_pdf(db, path, title)
        except Exception as e:
            pages, chars, status = 0, 0, f"error: {e}"
            stats["errores"] += 1
        if status != "ok":
            print(f"    -> {status}")
            if status.startswith("sin texto"):
                stats["sin_texto"] += 1
        else:
            stats["nuevos"] += 1
        db.execute("INSERT OR REPLACE INTO docs VALUES (?,?,?,?,?,?,?)",
                   (path, title, st.st_mtime, st.st_size, pages, chars, status))
        db.commit()

    gone = [p for p in known if p not in seen]
    for p in gone:
        db.execute("DELETE FROM chunks WHERE path = ?", (p,))
        db.execute("DELETE FROM docs WHERE path = ?", (p,))
    ok_docs = db.execute("SELECT COUNT(*) FROM docs WHERE status='ok'").fetchone()[0]
    db.execute("INSERT OR REPLACE INTO meta VALUES ('built_at', ?)", (time.strftime("%Y-%m-%d %H:%M"),))
    db.execute("INSERT OR REPLACE INTO meta VALUES ('docs', ?)", (str(ok_docs),))
    db.commit()
    db.execute("INSERT INTO chunks(chunks) VALUES('optimize')")
    db.commit()
    db.execute("VACUUM")
    db.close()

    if not stats["nuevos"] and not gone and not stats["errores"] and os.path.exists(OUTPUT_GZ):
        print(f"\nSin manuales nuevos: el índice de OneDrive ya está al día. ({ok_docs} manuales, {int(time.time() - t0)} s)")
        return
    os.makedirs(ONEDRIVE_APP_DATA, exist_ok=True)
    tmp = OUTPUT_GZ + ".tmp"
    with open(LOCAL_DB, "rb") as src, gzip.open(tmp, "wb", compresslevel=6) as dst:
        shutil.copyfileobj(src, dst)
    os.replace(tmp, OUTPUT_GZ)

    print("\n=== Índice listo ===")
    print(f"Manuales con texto: {ok_docs}  | leídos ahora: {stats['nuevos']}  | sin cambios: {stats['sin_cambios']}")
    print(f"Duplicados saltados: {stats['duplicados']}  | escaneados sin texto: {stats['sin_texto']}"
          f"  | errores: {stats['errores']}  | quitados: {len(gone)}")
    print(f"Tamaño: {os.path.getsize(LOCAL_DB) // 1048576} MB  (comprimido {os.path.getsize(OUTPUT_GZ) // 1048576} MB)")
    print(f"Guardado en {OUTPUT_GZ}. OneDrive lo subirá solo; el Asistente lo usará en unos minutos.")
    print(f"Tiempo: {int(time.time() - t0)} s")


if __name__ == "__main__":
    if sys.stdout is None:  # lanzado con pythonw (tarea programada, sin ventana): salida a un log
        os.makedirs(os.path.dirname(LOCAL_DB), exist_ok=True)
        sys.stdout = sys.stderr = open(os.path.join(os.path.dirname(LOCAL_DB), "indexar.log"),
                                       "w", encoding="utf-8", buffering=1)
        print("Inicio:", time.strftime("%Y-%m-%d %H:%M"))
    main(sys.argv[1:] or DEFAULT_FOLDERS)
