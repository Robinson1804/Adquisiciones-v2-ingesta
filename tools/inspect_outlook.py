"""
Diagnostico SOLO LECTURA de Outlook local.
- Busca la carpeta 'Ejemplo-Adqui' en todos los buzones/stores configurados.
- Vuelca asunto, remitente, fecha, cuerpo (truncado) y adjuntos de los primeros N correos.
- NO modifica, NO mueve, NO borra, NO marca como leido. Solo lee propiedades.

Uso:  py -3.12 tools/inspect_outlook.py
Salida: tools/_out/dump_diagnostico.txt  (UTF-8)
"""
import os
import sys
import datetime

try:
    import win32com.client  # type: ignore
except ImportError:
    print("ERROR: falta pywin32. Instalar con: py -3.12 -m pip install pywin32")
    sys.exit(1)

# ---- configuracion ----
FOLDER_KEYWORDS = ["ejemplo", "adqui"]   # match parcial, case-insensitive (AND)
MAX_CORREOS = 3                          # cuantos correos volcar en detalle
BODY_MAXLEN = 5000                       # truncado de cuerpo por correo
OUT_DIR = os.path.join(os.path.dirname(__file__), "_out")
OUT_FILE = os.path.join(OUT_DIR, "dump_diagnostico.txt")

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def folder_matches(name: str) -> bool:
    low = (name or "").lower()
    return all(k in low for k in FOLDER_KEYWORDS)


def walk_folders(folder, path=""):
    """Generador recursivo de (path, folder)."""
    here = f"{path}/{folder.Name}"
    yield here, folder
    try:
        for sub in folder.Folders:
            yield from walk_folders(sub, here)
    except Exception:
        pass


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    lines = []

    def log(s=""):
        print(s)
        lines.append(s)

    log("=" * 70)
    log(f"Diagnostico Outlook (read-only) - {datetime.datetime.now():%Y-%m-%d %H:%M}")
    log("=" * 70)

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        ns = outlook.GetNamespace("MAPI")
    except Exception as e:
        log(f"ERROR conectando a Outlook: {e}")
        _flush(lines)
        sys.exit(1)

    # 1) Buscar la carpeta objetivo en todos los stores
    target = None
    all_paths = []
    for store_root in ns.Folders:
        for path, fld in walk_folders(store_root):
            all_paths.append(path)
            if target is None and folder_matches(fld.Name):
                target = (path, fld)

    if target is None:
        log("")
        log(f"NO se encontro carpeta que contenga {FOLDER_KEYWORDS}.")
        log("Carpetas disponibles (para identificar el nombre real):")
        for p in all_paths:
            log(f"  {p}")
        _flush(lines)
        return

    path, fld = target
    items = fld.Items
    try:
        items.Sort("[ReceivedTime]", True)  # mas recientes primero
    except Exception:
        pass

    total = len(items)
    log("")
    log(f"Carpeta encontrada: {path}")
    log(f"Total de elementos: {total}")
    log("")

    # ---- INDICE RESUMEN de TODOS los correos (asunto, fecha, remitente, #adj) ----
    import re as _re
    pat_doc = _re.compile(r"\b(O\.?F|OFICIO|INF|INFORME|EMAIL|CARTA|MEMO|NC|N\.?C)\s*N[°ºªo\.]*\s*[\w\-/]+", _re.IGNORECASE)
    pat_os = _re.compile(r"\bO\.?\s*S\.?\s*N[°ºªo\.]*\s*0*([0-9]{2,6})", _re.IGNORECASE)
    pat_siaf = _re.compile(r"\bSIAF\s*0*([0-9]{2,7})", _re.IGNORECASE)
    log("=" * 70)
    log("INDICE de los correos de la carpeta:")
    log("=" * 70)
    idx = 0
    for it in items:
        try:
            if getattr(it, "Class", None) != 43:
                continue
        except Exception:
            continue
        idx += 1
        subj = getattr(it, "Subject", "") or ""
        try:
            rec = str(it.ReceivedTime)[:16]
        except Exception:
            rec = "n/d"
        sender = getattr(it, "SenderName", "") or ""
        try:
            natt = it.Attachments.Count
        except Exception:
            natt = "?"
        # buscar marcadores de oficio/OS/SIAF en asunto + cuerpo
        body_quick = (getattr(it, "Body", "") or "")[:4000]
        blob = subj + "\n" + body_quick
        docs = sorted(set(m.group(0).strip() for m in pat_doc.finditer(blob)))[:5]
        oss = sorted(set(m.group(1) for m in pat_os.finditer(blob)))
        siaf = sorted(set(m.group(1) for m in pat_siaf.finditer(blob)))
        log(f"[{idx:02d}] {rec} | {sender[:22]:22} | adj:{natt}")
        log(f"     ASUNTO: {subj[:120]}")
        if oss:
            log(f"     O/S detectada: {oss}")
        if siaf:
            log(f"     SIAF: {siaf}")
        if docs:
            log(f"     Docs Nº (oficio/inf/email): {docs}")
    log("")
    log("=" * 70)
    log(f"Volcando los primeros {min(MAX_CORREOS, total)} en detalle...")
    log("")

    count = 0
    for item in items:
        if count >= MAX_CORREOS:
            break
        # Solo MailItem (Class 43); ignorar reuniones/otros
        try:
            if getattr(item, "Class", None) != 43:
                continue
        except Exception:
            continue
        count += 1
        log("-" * 70)
        log(f"CORREO #{count}")
        log(f"  Asunto    : {getattr(item, 'Subject', '')}")
        log(f"  Remitente : {getattr(item, 'SenderName', '')} <{getattr(item, 'SenderEmailAddress', '')}>")
        log(f"  Para      : {getattr(item, 'To', '')}")
        try:
            log(f"  Recibido  : {item.ReceivedTime}")
        except Exception:
            log("  Recibido  : (n/d)")
        # Adjuntos (solo nombres y tamano)
        try:
            atts = item.Attachments
            if atts.Count:
                log(f"  Adjuntos  : {atts.Count}")
                for i in range(1, atts.Count + 1):
                    a = atts.Item(i)
                    try:
                        size = a.Size
                    except Exception:
                        size = "?"
                    log(f"     - {a.FileName}  ({size} bytes)")
            else:
                log("  Adjuntos  : 0")
        except Exception as e:
            log(f"  Adjuntos  : (error: {e})")
        # Cuerpo (texto plano, truncado)
        body = getattr(item, "Body", "") or ""
        body = body.replace("\r\n", "\n").strip()
        if len(body) > BODY_MAXLEN:
            body = body[:BODY_MAXLEN] + f"\n... [TRUNCADO, cuerpo total {len(body)} chars]"
        log("  --- CUERPO ---")
        for bl in body.split("\n"):
            log(f"  | {bl}")
        log("")

    _flush(lines)


def _flush(lines):
    with open(OUT_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"\n[OK] Volcado escrito en: {OUT_FILE}")


if __name__ == "__main__":
    main()
