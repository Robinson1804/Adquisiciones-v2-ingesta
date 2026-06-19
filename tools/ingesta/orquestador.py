"""Orquestador CLI para ingesta de correos de Outlook al backend documental.

Flujo:
  1. Carga configuración desde .env (BACKEND_URL, BACKEND_TOKEN, FOLDER_KEYWORDS...).
  2. GET /ingesta/pendientes?solo_entry_ids=true → seen_entry_ids (dedup rápido).
  3. outlook_reader.read_folder(keywords, since, seen_entry_ids) → list[RawEmail].
  4. Por cada correo nuevo: ai_extractor.extraer_datos_correo(req) → dict.
  5. Construir payload CorreoIngestaIn (adjuntos → base64).
  6. POST /ingesta/correos con Bearer token.
  7. Reportar resumen (leídos, nuevos, ingestados, auto-vinculados, pendientes, errores).

Módulo: tools/ingesta/orquestador.py
"""
from __future__ import annotations

import base64
import logging
import os
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, TYPE_CHECKING

from tools.ingesta.ai_extractor import ExtractionRequest, ExtraccionError, extraer_datos_correo
from tools.ingesta.outlook_reader import RawEmail, read_folder

# requests se importa de forma lazy (no disponible en todos los entornos de test)
# El módulo se inyecta vía el parámetro `session` en producción y tests
if TYPE_CHECKING:
    import requests

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

MAX_REINTENTOS_POST = 3
TIMEOUT_GET = 15  # segundos
TIMEOUT_POST = 60  # segundos (adjuntos pueden ser pesados)


# ---------------------------------------------------------------------------
# Excepciones
# ---------------------------------------------------------------------------

class IngestaBatchError(Exception):
    """Lanzada cuando el batch debe abortarse (backend caído, auth persistente)."""


# ---------------------------------------------------------------------------
# Reporte
# ---------------------------------------------------------------------------

@dataclass
class IngestaReport:
    """Resumen de la ejecución del orquestador."""
    leidos: int = 0          # correos leídos de Outlook
    nuevos: int = 0          # correos que no estaban en backend (no deduplicados)
    ya_existentes: int = 0   # deduplicados (ya en backend o already_ingested)
    ingestados: int = 0      # POSTed al backend exitosamente
    auto_vinculados: int = 0 # auto-vinculados por el backend (APROBADO_AUTO)
    pendientes: int = 0      # ingresados como PENDIENTE
    errores: int = 0         # correos que no se pudieron procesar (error IA u otro)
    errores_detalle: list[dict] = field(default_factory=list)

    def __str__(self) -> str:
        return (
            f"\n{'='*50}\n"
            f"  REPORTE INGESTA CORREOS\n"
            f"{'='*50}\n"
            f"  Leídos de Outlook : {self.leidos}\n"
            f"  Correos nuevos    : {self.nuevos}\n"
            f"  Ya existentes     : {self.ya_existentes}\n"
            f"  Ingestados OK     : {self.ingestados}\n"
            f"    → Auto-vinculados  : {self.auto_vinculados}\n"
            f"    → Pendientes rev.  : {self.pendientes}\n"
            f"  Errores           : {self.errores}\n"
            f"{'='*50}"
        )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _get_config() -> dict[str, str]:
    """Lee la configuración desde variables de entorno.

    Primero carga .env si existe (python-dotenv). Luego lee las vars.
    """
    # Carga .env del directorio de tools/ si existe
    try:
        from dotenv import load_dotenv  # noqa: PLC0415
        # Buscar .env en el directorio de tools/
        env_path = os.path.join(os.path.dirname(__file__), "..", ".env")
        load_dotenv(dotenv_path=os.path.abspath(env_path), override=False)
    except ImportError:
        pass  # python-dotenv no instalado — usar vars de entorno directamente

    return {
        "backend_url": os.environ.get("BACKEND_URL", "").rstrip("/"),
        "backend_token": os.environ.get("BACKEND_TOKEN", ""),
        "folder_keywords": os.environ.get("FOLDER_KEYWORDS", "ejemplo,adqui"),
        "anthropic_model": os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-4-6"),
    }


def _dedup_backend(session: Any, backend_url: str) -> set[str]:
    """Obtiene los EntryIDs ya en el backend (dedup rápido).

    GET /ingesta/pendientes?solo_entry_ids=true
    Devuelve el conjunto de entry_ids ya registrados.

    Raises:
        IngestaBatchError: Si el GET falla (backend caído o auth).
    """
    url = f"{backend_url}/ingesta/pendientes"
    try:
        resp = session.get(
            url,
            params={"solo_entry_ids": "true"},
            timeout=TIMEOUT_GET,
        )
    except Exception as e:
        # Capturamos Exception genérico para compatibilidad con requests y httpx
        raise IngestaBatchError(f"Error al conectar con el backend: {e}") from e

    if resp.status_code == 401:
        raise IngestaBatchError(
            "Backend devolvió 401. Verificá BACKEND_TOKEN en .env."
        )
    if resp.status_code != 200:
        raise IngestaBatchError(
            f"Error al obtener entry_ids del backend: {resp.status_code} {resp.text[:200]}"
        )

    data = resp.json()
    # El backend devuelve list[str] de entry_ids. Aceptamos también un dict
    # {"entry_ids": [...]} por robustez ante cambios de contrato.
    if isinstance(data, dict):
        ids = data.get("entry_ids") or []
    else:
        ids = data or []
    return set(ids)


def _construir_payload(correo: RawEmail, extraccion: dict[str, Any]) -> dict[str, Any]:
    """Construye el payload de CorreoIngestaIn para el POST /ingesta/correos.

    Los adjuntos del correo se codifican en base64 y se fusionan con la
    clasificación que devolvió la IA (por nombre de archivo).
    """
    # Indexar adjuntos del correo por nombre para cruzar con clasificación IA
    adjuntos_por_nombre: dict[str, Any] = {
        att.file_name: att for att in correo.attachments
    }

    documentos_payload: list[dict] = []
    for doc in extraccion.get("documentos", []):
        nombre = doc.get("nombre", "")
        att = adjuntos_por_nombre.get(nombre)

        doc_entry: dict[str, Any] = {
            "nombre_original": nombre,
            "tipo_clasificado": doc.get("tipo_clasificado", "OTRO"),
            "confianza": doc.get("confianza", 0.5),
            "content_type": att.content_type if att else None,
            "tamano_bytes": att.size_bytes if att else 0,
            "contenido_b64": None,
        }

        # Codificar adjunto en base64 si existe en disco
        if att and att.temp_path and os.path.exists(att.temp_path):
            try:
                with open(att.temp_path, "rb") as f:
                    doc_entry["contenido_b64"] = base64.b64encode(f.read()).decode("ascii")
            except OSError:
                pass

        documentos_payload.append(doc_entry)

    # Adjuntos del correo que la IA no clasificó → incluirlos igual como OTRO
    nombres_clasificados = {d["nombre_original"] for d in documentos_payload}
    for nombre, att in adjuntos_por_nombre.items():
        if nombre not in nombres_clasificados:
            doc_entry = {
                "nombre_original": nombre,
                "tipo_clasificado": "OTRO",
                "confianza": 0.0,
                "content_type": att.content_type,
                "tamano_bytes": att.size_bytes,
                "contenido_b64": None,
            }
            if att.temp_path and os.path.exists(att.temp_path):
                try:
                    with open(att.temp_path, "rb") as f:
                        doc_entry["contenido_b64"] = base64.b64encode(f.read()).decode("ascii")
                except OSError:
                    pass
            documentos_payload.append(doc_entry)

    # received_at como ISO string
    received_at_str = (
        correo.received_at.isoformat()
        if correo.received_at
        else datetime.now().isoformat()
    )

    return {
        "entry_id": correo.entry_id,
        "subject": correo.subject,
        "sender_name": correo.sender_name,
        "sender_email": correo.sender_email,
        "received_at": received_at_str,
        "body_clean": correo.body_clean,
        "nombre_servicio": extraccion.get("nombre_servicio", ""),
        "nombre_servicio_normalizado": extraccion.get("nombre_servicio_normalizado", ""),
        "numero_oficio_raw": extraccion.get("numero_oficio_raw"),
        "oss": extraccion.get("oss", []),
        "siaf": extraccion.get("siaf"),
        "proveedor": extraccion.get("proveedor"),
        "tipo": extraccion.get("tipo", "SERVICIO"),
        "fecha_documento": (extraccion.get("fechas") or {}).get("fecha_documento"),
        "fecha_recepcion": (extraccion.get("fechas") or {}).get("fecha_recepcion"),
        "documentos": documentos_payload,
    }


def _post_correo(
    session: Any,
    backend_url: str,
    payload: dict[str, Any],
) -> dict[str, Any]:
    """Envía el payload al backend vía POST /ingesta/correos.

    Manejo de errores:
    - 200 already_ingested → ok, devuelve el JSON.
    - 201 created/auto_linked → ok.
    - 422 → error de validación, loggea y devuelve None.
    - 5xx → reintenta MAX_REINTENTOS_POST; si agota, lanza IngestaBatchError.
    - Red → lanza IngestaBatchError.

    Returns:
        dict con la respuesta del backend, o dict con "status": "error" si
        hay error no fatal.
    """
    url = f"{backend_url}/ingesta/correos"

    ultimo_status = None
    for intento in range(1, MAX_REINTENTOS_POST + 1):
        try:
            resp = session.post(url, json=payload, timeout=TIMEOUT_POST)
        except Exception as e:
            # Capturamos Exception genérico para compatibilidad con requests y httpx
            if intento == MAX_REINTENTOS_POST:
                raise IngestaBatchError(
                    f"Error de red al postear correo al backend: {e}"
                ) from e
            continue

        ultimo_status = resp.status_code

        if resp.status_code in (200, 201):
            return resp.json()

        if resp.status_code == 422:
            # Error de validación — no reintentable
            logger.warning(
                "Backend rechazó el correo con 422: %s",
                resp.text[:500],
            )
            return {"status": "error", "detalle": resp.text[:500]}

        if resp.status_code >= 500:
            # Error del servidor — reintentable
            logger.warning(
                "Backend devolvió %s, intento %d/%d",
                resp.status_code, intento, MAX_REINTENTOS_POST,
            )
            if intento == MAX_REINTENTOS_POST:
                raise IngestaBatchError(
                    f"El backend no está disponible (HTTP {ultimo_status}). "
                    "Intentá de nuevo más tarde."
                )
            continue

        # Otro error (ej. 400 bad request) — no reintentable
        logger.error("Error inesperado del backend: %s %s", resp.status_code, resp.text[:200])
        return {"status": "error", "detalle": f"HTTP {resp.status_code}: {resp.text[:200]}"}

    raise IngestaBatchError(
        f"El backend no respondió correctamente tras {MAX_REINTENTOS_POST} intentos."
    )


# ---------------------------------------------------------------------------
# Función principal
# ---------------------------------------------------------------------------

def ejecutar_ingesta(
    session: Any | None = None,
    dry_run: bool = False,
    since: datetime | None = None,
    folder_keywords: list[str] | None = None,
) -> IngestaReport:
    """Ejecuta el pipeline completo de ingesta de correos.

    Args:
        session: Session HTTP pre-configurada (inyectable para tests).
                 Si es None, se crea una con el token de BACKEND_TOKEN.
        dry_run: Si es True, lee y extrae pero NO postea al backend.
                 Útil para verificar sin afectar el sistema.
        since: Solo procesar correos desde esta fecha.
        folder_keywords: Override de FOLDER_KEYWORDS del .env.

    Returns:
        IngestaReport con los conteos de la ejecución.

    Raises:
        IngestaBatchError: Si el backend está caído o la auth falla.
    """
    config = _get_config()
    backend_url = config["backend_url"]

    # Configurar sesión HTTP si no se inyectó
    if session is None:
        try:
            import requests as req_mod  # noqa: PLC0415
        except ImportError as e:
            raise IngestaBatchError(
                "El módulo 'requests' no está instalado. "
                "Instalalo con: pip install requests"
            ) from e
        session = req_mod.Session()
        token = config["backend_token"]
        if token:
            session.headers.update({"Authorization": f"Bearer {token}"})

    # Keywords de carpeta
    if folder_keywords is None:
        kw_str = config["folder_keywords"]
        folder_keywords = [k.strip() for k in kw_str.split(",") if k.strip()]

    report = IngestaReport()

    # Paso 1: obtener entry_ids ya en el backend (dedup)
    seen_entry_ids: set[str] = set()
    if not dry_run and backend_url:
        seen_entry_ids = _dedup_backend(session, backend_url)

    # Paso 2: leer correos de Outlook
    correos_leidos = read_folder(
        folder_keywords=folder_keywords,
        since=since,
        seen_entry_ids=seen_entry_ids,
    )

    # Segundo filtro de dedup: por si read_folder devolvió correos ya vistos.
    # (en producción el lector filtra internamente; este filtro es la capa
    # de defensa ante múltiples corridas o tests con mocks simples)
    correos_nuevos = [
        c for c in correos_leidos
        if c.entry_id not in seen_entry_ids
    ]
    correos_ya_vistos_local = len(correos_leidos) - len(correos_nuevos)

    # report.leidos: todos los correos procesados (nuevos + ya vistos localmente)
    report.leidos = len(correos_leidos)
    # report.ya_existentes: los que se saltaron en este run
    # (los que el backend ya tenía, detectados por el filtro local)
    report.ya_existentes = correos_ya_vistos_local

    # Paso 3: procesar correos nuevos
    for correo in correos_nuevos:
        report.nuevos += 1

        # Construir request al extractor IA
        req = ExtractionRequest(
            entry_id=correo.entry_id,
            subject=correo.subject,
            sender_name=correo.sender_name,
            sender_email=correo.sender_email,
            received_at=correo.received_at,
            body_clean=correo.body_clean,
            attachment_names=[a.file_name for a in correo.attachments],
            referencias=correo.referencias,
        )

        # Paso 4: extracción IA
        try:
            extraccion = extraer_datos_correo(req)
        except ExtraccionError as e:
            logger.error(
                "Error al extraer datos del correo %s (%s): %s",
                correo.entry_id, correo.subject, e,
            )
            report.errores += 1
            report.errores_detalle.append({
                "entry_id": correo.entry_id,
                "subject": correo.subject,
                "error": str(e),
            })
            continue  # continuar con los demás (no abortar el batch)

        # Paso 5: construir payload
        payload = _construir_payload(correo, extraccion)

        # Paso 6: postear al backend (saltar si dry_run)
        if dry_run:
            logger.info("[dry-run] Correo %s listo para ingestar (no posteado).", correo.entry_id)
            continue

        resultado = _post_correo(session, backend_url, payload)

        # Paso 7: contabilizar según respuesta
        status = resultado.get("status")
        if status == "already_ingested":
            report.ya_existentes += 1
        elif status in ("created", "auto_linked", None):
            report.ingestados += 1
            estado = resultado.get("estado_revision", "PENDIENTE")
            if estado == "APROBADO_AUTO":
                report.auto_vinculados += 1
            else:
                report.pendientes += 1
        elif status == "error":
            report.errores += 1
            report.errores_detalle.append({
                "entry_id": correo.entry_id,
                "subject": correo.subject,
                "error": resultado.get("detalle", "Error desconocido"),
            })

    return report
