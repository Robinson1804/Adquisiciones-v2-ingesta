"""Lector Outlook read-only para ingesta de correos documental.

Reutiliza la lógica de Correo-MCP-Outlook/outlook_client.py (conexión COM,
walk_folders, resolución de email SMTP) y tools/inspect_outlook.py
(búsqueda por keywords, filtro Class==43, sort por ReceivedTime).

Módulo: tools/ingesta/outlook_reader.py

IMPORTANTE:
- SOLO LECTURA. No modifica, no mueve, no borra, no marca como leído.
- win32com se importa de forma lazy (try/except) para que los tests
  puedan inyectar stubs sin requerir Outlook instalado.
- Los adjuntos válidos se guardan en un directorio temporal local;
  el orquestador los lee, codifica en base64 y envía al backend.
"""
from __future__ import annotations

import os
import re
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

MAIL_ITEM_CLASS = 43  # olMailItem

# Máximo de caracteres del cuerpo que se pasa al extractor IA
BODY_MAX_CHARS = 8_000

# Extensiones de adjuntos considerados válidos (whitelist)
EXTENSIONES_VALIDAS = {
    ".pdf", ".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt",
    ".txt", ".csv", ".png", ".jpg", ".jpeg",
}

# Palabras en el nombre del archivo que indican adjunto de firma
_RE_BASURA_NOMBRE = re.compile(
    r"^(image\d+|logo|firma|signature|smime|winmail)",
    re.IGNORECASE,
)

# Extensiones siempre descartables (firmas digitales)
_EXT_SIEMPRE_BASURA = {".p7s", ".p7m", ".ics"}

# Separadores de thread (línea que indica el inicio de un mensaje previo)
_RE_SEPARADORES_THREAD = re.compile(
    r"^\s*(-{5,}|_{5,})\s*(?:mensaje original|original message|forwarded message)",
    re.IGNORECASE | re.MULTILINE,
)
_RE_FROM_BLOCK = re.compile(
    r"^\s*(?:De|From)\s*:",
    re.IGNORECASE | re.MULTILINE,
)
_RE_DISCLAIMER = re.compile(
    r"antes de imprimir este (correo|mensaje|email)",
    re.IGNORECASE,
)

# PR_SMTP_ADDRESS — propiedad MAPI para obtener email SMTP real de un remitente Exchange
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


# ---------------------------------------------------------------------------
# Clases de datos
# ---------------------------------------------------------------------------

@dataclass
class AttachmentRef:
    """Referencia a un adjunto guardado en directorio temporal."""
    file_name: str          # nombre original del archivo (sanitizado para display)
    size_bytes: int
    temp_path: str          # path absoluto en disco local (temporal)
    content_type: str | None = None


@dataclass
class RawEmail:
    """Correo leído de Outlook, listo para el extractor IA."""
    entry_id: str           # EntryID de Outlook — clave de dedup/idempotencia
    subject: str
    sender_name: str
    sender_email: str       # email SMTP real (resuelto para remitentes X.500)
    received_at: datetime
    body_clean: str         # cuerpo limpio (sin threads ni firmas)
    attachments: list[AttachmentRef] = field(default_factory=list)
    referencias: str = ""   # datos clave extraídos con regex sobre el cuerpo CRUDO


# ---------------------------------------------------------------------------
# Excepción tipada
# ---------------------------------------------------------------------------

class OutlookLectorError(Exception):
    """Lanzada cuando no se puede conectar a Outlook o leer la carpeta."""


# ---------------------------------------------------------------------------
# Resolución de email SMTP
# ---------------------------------------------------------------------------

def _resolver_email_smtp(item: Any) -> str:
    """Resuelve el email SMTP real de un remitente de Outlook.

    Para remitentes SMTP: devuelve SenderEmailAddress directamente.
    Para remitentes Exchange (tipo EX / X.500):
        1. Intenta GetExchangeUser().PrimarySmtpAddress.
        2. Fallback: PropertyAccessor.GetProperty(PR_SMTP_ADDRESS).
        3. Fallback final: cadena vacía (no es bloqueante).
    """
    tipo = (getattr(item, "SenderEmailType", "") or "").upper()
    if tipo != "EX":
        return str(getattr(item, "SenderEmailAddress", "") or "")

    # Intento 1: GetExchangeUser
    try:
        eu = item.Sender.GetExchangeUser()
        smtp = eu.PrimarySmtpAddress
        if smtp:
            return str(smtp)
    except Exception:
        pass

    # Intento 2: PropertyAccessor (MAPI PR_SMTP_ADDRESS)
    try:
        smtp = item.Sender.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        if smtp:
            return str(smtp)
    except Exception:
        pass

    # Fallback: cadena vacía
    return ""


# ---------------------------------------------------------------------------
# Filtrado de adjuntos
# ---------------------------------------------------------------------------

def _es_adjunto_basura(att: Any) -> bool:
    """Determina si un adjunto debe descartarse (logo, firma, imagen inline).

    Criterios (en orden):
    1. Extensión siempre basura (.p7s, .p7m, .ics).
    2. Nombre coincide con patrón de basura (imageNNN, logo, firma, signature,
       smime, winmail) → SIEMPRE basura, sin importar el tamaño. Un documento
       real tiene nombre descriptivo (no imageNNN).
    """
    nombre = str(getattr(att, "FileName", "") or "")
    ext = os.path.splitext(nombre)[1].lower()

    # 1. Extensiones siempre basura
    if ext in _EXT_SIEMPRE_BASURA:
        return True

    # 2. Patrón de nombre de basura (imageNNN, logo, firma, signature, smime, winmail)
    nombre_base = os.path.splitext(nombre)[0]
    if _RE_BASURA_NOMBRE.match(nombre_base):
        # Imágenes inline / firmas / logos de Outlook: SIEMPRE basura, sin importar
        # el tamaño. Las firmas institucionales del INEI superan los 50KB; un
        # documento real tiene nombre descriptivo (no imageNNN).
        return True

    return False


# ---------------------------------------------------------------------------
# Extracción de referencias clave sobre el cuerpo CRUDO (pre-limpieza)
# ---------------------------------------------------------------------------

# Oficio OTIN: captura la forma completa, ej. "OFICIO N°267-2026-INEI/OTIN"
# Admite variantes: N°, Nº, Nª, No., N ° (con espacio), ceros a la izquierda.
_RE_OFICIO_OTIN = re.compile(
    r"OFICIO\s+N[°ºªo\.\s]*0*(\d+[-–]\d{4}[-–]INEI/OTIN)",
    re.IGNORECASE,
)

# Orden de Servicio: "ORDEN DE SERVICIO N°3951" / "O.S. N° 3951" / "O/S N°3951"
_RE_OS = re.compile(
    r"(?:ORDEN\s+DE\s+SERVICIO|O\.?\s*S\.?)\s*N[°ºªo\.\s]*0*(\d+)",
    re.IGNORECASE,
)

# SIAF: número tras la palabra SIAF
_RE_SIAF = re.compile(
    r"SIAF\s+(\d+)",
    re.IGNORECASE,
)


def _extraer_referencias_crudo(body: str | None) -> str:
    """Extrae datos clave con regex sobre el cuerpo CRUDO (antes de limpiar).

    Busca:
    - Oficio OTIN: OFICIO N°<num>-<año>-INEI/OTIN
    - Orden de Servicio: ORDEN DE SERVICIO / O.S. N°<num>
    - SIAF: SIAF <num>

    Devuelve un string compacto con los valores detectados separados por " | ",
    o cadena vacía si no detecta nada relevante.

    Ejemplos de salida:
        "OFICIO N°267-2026-INEI/OTIN | O/S: 3951 | SIAF: 5059"
        "OFICIO N°267-2026-INEI/OTIN"
        ""
    """
    if not body:
        return ""

    partes: list[str] = []

    # Oficio OTIN
    m_oficio = _RE_OFICIO_OTIN.search(body)
    if m_oficio:
        # Reconstruir la forma completa con el prefijo normalizado
        num = m_oficio.group(1).replace("–", "-")
        partes.append(f"OFICIO N°{num}")

    # Orden de Servicio
    m_os = _RE_OS.search(body)
    if m_os:
        partes.append(f"O/S: {m_os.group(1)}")

    # SIAF
    m_siaf = _RE_SIAF.search(body)
    if m_siaf:
        partes.append(f"SIAF: {m_siaf.group(1)}")

    return " | ".join(partes)


# ---------------------------------------------------------------------------
# Limpieza del cuerpo del correo
# ---------------------------------------------------------------------------

def _limpiar_cuerpo(body: str) -> str:
    """Limpia el cuerpo de un correo eliminando threads, firmas y disclaimers.

    Estrategia:
    1. Cortar en el primer separador de thread (---- Mensaje original ---- / From:).
    2. Eliminar líneas con disclaimers conocidos ("Antes de imprimir...").
    3. Truncar a BODY_MAX_CHARS.
    """
    # Normalizar saltos de línea
    texto = body.replace("\r\n", "\n").replace("\r", "\n")

    # 1. Cortar en separador de mensaje anterior (guiones/underscores)
    match_sep = _RE_SEPARADORES_THREAD.search(texto)
    if match_sep:
        texto = texto[:match_sep.start()]

    # 2. Cortar en bloque "De: ..." que indica inicio de hilo (si hay contenido previo)
    #    Solo cortar si hay al menos 2 líneas antes (evitar falsos positivos en el 1er párrafo)
    lineas = texto.split("\n")
    corte = None
    for i, linea in enumerate(lineas):
        if i > 0 and _RE_FROM_BLOCK.match(linea):
            corte = i
            break
    if corte is not None:
        texto = "\n".join(lineas[:corte])

    # 3. Filtrar líneas con disclaimers
    texto = "\n".join(
        linea for linea in texto.split("\n")
        if not _RE_DISCLAIMER.search(linea)
    )

    # 4. Truncar
    texto = texto[:BODY_MAX_CHARS]

    return texto.strip()


# ---------------------------------------------------------------------------
# Acceso a Outlook (lazy import de win32com)
# ---------------------------------------------------------------------------

def _conectar_outlook():
    """Conecta a Outlook vía COM y devuelve el namespace MAPI.

    Raises:
        OutlookLectorError: si Outlook no está disponible o sin sesión MAPI.
    """
    try:
        import pythoncom  # noqa: PLC0415
        import win32com.client  # noqa: PLC0415
    except ImportError as e:
        raise OutlookLectorError(
            "pywin32 no está instalado. "
            "Instalalo con: pip install pywin32"
        ) from e

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass  # ya inicializado

    try:
        app = win32com.client.Dispatch("Outlook.Application")
    except Exception as e:
        raise OutlookLectorError(
            f"No se pudo conectar a Outlook: {e}. "
            "Verificá que Outlook esté instalado y abierto."
        ) from e

    try:
        ns = app.GetNamespace("MAPI")
        ns.Logon(ShowDialog=False, NewSession=False)
    except Exception:
        try:
            ns = app.GetNamespace("MAPI")
        except Exception as e:
            raise OutlookLectorError(
                f"Outlook conectado pero sin sesión MAPI: {e}. "
                "Iniciá sesión en Outlook."
            ) from e

    return ns


def _walk_folders(folder: Any, path: str = ""):
    """Generador recursivo de (path, folder). Reusa lógica de inspect_outlook.py."""
    here = f"{path}/{folder.Name}"
    yield here, folder
    try:
        for sub in folder.Folders:
            yield from _walk_folders(sub, here)
    except Exception:
        pass


def _folder_matches(name: str, keywords: list[str]) -> bool:
    """True si el nombre de carpeta contiene TODAS las keywords (AND, case-insensitive)."""
    low = (name or "").lower()
    return all(k.lower() in low for k in keywords)


def _get_target_folder(folder_keywords: list[str]):
    """Conecta a Outlook y busca la carpeta que coincida con todas las keywords.

    Raises:
        OutlookLectorError: si no se encuentra la carpeta.
    """
    ns = _conectar_outlook()
    for store_root in ns.Folders:
        for _path, fld in _walk_folders(store_root):
            if _folder_matches(fld.Name, folder_keywords):
                return fld

    raise OutlookLectorError(
        f"No se encontró carpeta que coincida con: {folder_keywords}. "
        "Verificá el nombre de la carpeta en Outlook."
    )


# ---------------------------------------------------------------------------
# Guardado de adjuntos en directorio temporal
# ---------------------------------------------------------------------------

def _guardar_adjunto(att: Any, temp_dir: str) -> AttachmentRef | None:
    """Guarda un adjunto en disco temporal y devuelve un AttachmentRef.

    Si es basura, devuelve None.
    Si la extensión no está en la whitelist, devuelve None.
    """
    if _es_adjunto_basura(att):
        return None

    nombre = str(att.FileName or "")
    ext = os.path.splitext(nombre)[1].lower()
    if ext not in EXTENSIONES_VALIDAS:
        return None

    # Inferir content_type básico
    content_type_map = {
        ".pdf": "application/pdf",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".doc": "application/msword",
        ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ".xls": "application/vnd.ms-excel",
        ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".ppt": "application/vnd.ms-powerpoint",
        ".txt": "text/plain",
        ".csv": "text/csv",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
    }
    content_type = content_type_map.get(ext)

    # Guardar en temp dir (SaveAsFile es la API estándar del MCP existente)
    ruta_temp = os.path.join(temp_dir, nombre)
    try:
        att.SaveAsFile(ruta_temp)
    except Exception:
        return None

    tamano = int(getattr(att, "Size", 0) or 0)
    return AttachmentRef(
        file_name=nombre,
        size_bytes=tamano,
        temp_path=ruta_temp,
        content_type=content_type,
    )


# ---------------------------------------------------------------------------
# Función principal pública
# ---------------------------------------------------------------------------

def read_folder(
    folder_keywords: list[str],
    since: datetime | None = None,
    seen_entry_ids: set[str] | None = None,
) -> list[RawEmail]:
    """Lee correos de la carpeta de Outlook que coincida con folder_keywords.

    Args:
        folder_keywords: Keywords (AND) para identificar la carpeta destino
                         (ej. ["ejemplo", "adqui"]).
        since: Solo correos recibidos a partir de esta fecha (opcional).
        seen_entry_ids: Conjunto de EntryIDs ya procesados → se omiten.
                        Ahorra llamadas al extractor IA.

    Returns:
        Lista de RawEmail ordenada por received_at descendente (más reciente primero).

    Raises:
        OutlookLectorError: Si Outlook no está disponible o la carpeta no existe.
    """
    if seen_entry_ids is None:
        seen_entry_ids = set()

    folder = _get_target_folder(folder_keywords)
    folder_items = folder.Items

    # Ordenar por fecha recibida descendente (más recientes primero)
    try:
        folder_items.Sort("[ReceivedTime]", True)
    except Exception:
        pass

    resultados: list[RawEmail] = []

    # Directorio temporal único para esta ejecución
    temp_dir = tempfile.mkdtemp(prefix="ingesta_outlook_")

    for item in folder_items:
        # Filtro: solo MailItem (Class==43)
        try:
            clase = item.Class
        except Exception:
            continue
        if clase != MAIL_ITEM_CLASS:
            continue

        # Dedup: saltar EntryIDs ya vistos
        try:
            entry_id = str(item.EntryID or "")
        except Exception:
            continue
        if entry_id in seen_entry_ids:
            continue

        # Filtro por fecha
        if since is not None:
            try:
                rt = item.ReceivedTime
                # ReceivedTime puede ser un datetime de COM (pywintypes.datetime)
                # Convertir a datetime estándar si es necesario
                if hasattr(rt, "year"):
                    rt_dt = datetime(rt.year, rt.month, rt.day, rt.hour, rt.minute, rt.second)
                    if rt_dt < since.replace(tzinfo=None):
                        continue
            except Exception:
                pass

        # Extraer campos básicos
        try:
            subject = str(item.Subject or "(sin asunto)")
            sender_name = str(item.SenderName or "")
            sender_email = _resolver_email_smtp(item)
            try:
                rt_raw = item.ReceivedTime
                received_at = datetime(
                    rt_raw.year, rt_raw.month, rt_raw.day,
                    rt_raw.hour, rt_raw.minute, rt_raw.second,
                )
            except Exception:
                received_at = datetime.now()
            body_raw = str(item.Body or "")
            referencias = _extraer_referencias_crudo(body_raw)
            body_clean = _limpiar_cuerpo(body_raw)
        except Exception:
            continue

        # Procesar adjuntos
        attachments: list[AttachmentRef] = []
        try:
            count = item.Attachments.Count
            for i in range(1, count + 1):
                try:
                    att = item.Attachments.Item(i)
                    ref = _guardar_adjunto(att, temp_dir)
                    if ref is not None:
                        attachments.append(ref)
                except Exception:
                    continue
        except Exception:
            pass

        resultados.append(RawEmail(
            entry_id=entry_id,
            subject=subject,
            sender_name=sender_name,
            sender_email=sender_email,
            received_at=received_at,
            body_clean=body_clean,
            attachments=attachments,
            referencias=referencias,
        ))

    return resultados
