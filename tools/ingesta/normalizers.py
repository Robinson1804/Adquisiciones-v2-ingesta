"""Normalizadores para la ingesta de correos documental.

Funciones puras, sin I/O, sin dependencias externas.
Usadas tanto por el orquestador local (tools/) como por el backend (importación).

Módulo: tools/ingesta/normalizers.py
"""
from __future__ import annotations

import difflib
import re
import unicodedata

# ---------------------------------------------------------------------------
# Constantes de umbral (ADR-5)
# ---------------------------------------------------------------------------

AUTO_LINK_THRESHOLD: float = 0.90   # auto-vinculación condicionada
SUGGESTION_THRESHOLD: float = 0.80  # sugerencias al revisor humano


# ---------------------------------------------------------------------------
# Patrones de oficio (reutiliza la lógica de inspect_outlook.py)
# ---------------------------------------------------------------------------

# Prefijo "OFICIO" y variantes de N° (°, º, ª, o, .)
_PAT_PREFIJO = re.compile(
    r"^\s*(?:oficio\s+)?n[°ºªo\.]*\s*",
    re.IGNORECASE,
)

# Ceros a la izquierda del número base (antes del primer guion o fin)
_PAT_CEROS_IZQ = re.compile(r"^0+(?=\d)")

# Placeholder de oficio sin numerar: solo ceros (ej. "0000", "00000")
_PAT_SOLO_CEROS = re.compile(r"^0+$")


def normalizar_oficio(raw: str | None) -> str | None:
    """Normaliza el número de oficio a una forma canónica.

    Reglas:
    - None / vacío / solo ceros / solo espacios → None.
    - Strip del prefijo "OFICIO N°", "N°", "Nº", "Nª", "No.", etc.
    - Strip de ceros a la izquierda del número base (antes del primer guion).
    - Preservar año y sufijo institucional cuando existen (ej. "2026-INEI/OTIN").
    - Normalizar espacios alrededor de guiones.

    Ejemplos:
        None          → None
        ""            → None
        "0000"        → None
        "267"         → "267"
        "000267"      → "267"
        "267-2026"    → "267-2026"
        "N°267-2026-INEI/OTIN"         → "267-2026-INEI/OTIN"
        "OFICIO N° 267-2026-INEI/OTIN" → "267-2026-INEI/OTIN"
        "OFICIO N° 000267-2026-INEI/OTIN" → "267-2026-INEI/OTIN"
    """
    if raw is None:
        return None

    # Strip espacios extremos
    s = raw.strip()

    if not s:
        return None

    # Remover prefijo "OFICIO" (opcional) + "N°/Nº/Nª/No./N."
    s = _PAT_PREFIJO.sub("", s).strip()

    if not s:
        return None

    # Normalizar espacios alrededor de guiones (ej. "267 - 2026" → "267-2026")
    s = re.sub(r"\s*-\s*", "-", s)

    # Placeholder: solo ceros (ej. "0000", "00000")
    if _PAT_SOLO_CEROS.match(s):
        return None

    # Strip ceros a la izquierda del número base (la parte antes del 1er guion)
    parts = s.split("-", 1)
    numero_base = _PAT_CEROS_IZQ.sub("", parts[0])

    if not numero_base:
        return None

    # Reconstruir con el resto si existe
    if len(parts) == 2:
        resultado = f"{numero_base}-{parts[1]}"
    else:
        resultado = numero_base

    # Validación final: si queda solo ceros (raro), devolver None
    if _PAT_SOLO_CEROS.match(resultado):
        return None

    return resultado


# ---------------------------------------------------------------------------
# Normalización de nombre de servicio
# ---------------------------------------------------------------------------

_STOPWORDS = (
    "servicio de ",
    "servicios de ",
    "contratacion de ",
    "contratación de ",
    "suscripcion a ",
    "suscripción a ",
    "adquisicion de ",
    "adquisición de ",
)

_PAT_PUNTUACION = re.compile(r"[^\w\s\-]")
_PAT_ESPACIOS_EXTRA = re.compile(r"\s+")


def _quitar_acentos(texto: str) -> str:
    """NFD → ASCII: elimina diacríticos (á→a, é→e, ñ→n, etc.)."""
    nfd = unicodedata.normalize("NFD", texto)
    return "".join(c for c in nfd if unicodedata.category(c) != "Mn")


def normalizar_nombre_servicio(nombre: str | None) -> str:
    """Normaliza un nombre de servicio para comparación difusa.

    - lowercase
    - elimina acentos (NFD + ASCII)
    - remueve stopwords de adquisición ("servicio de", "contratación de", etc.)
    - elimina puntuación no esencial
    - colapsa espacios múltiples
    """
    if not nombre:
        return ""

    s = nombre.lower()
    s = _quitar_acentos(s)

    # Remover stopwords (en orden de longitud descendente para evitar solapamientos)
    stopwords_norm = sorted(
        (_quitar_acentos(sw.lower()) for sw in _STOPWORDS),
        key=len,
        reverse=True,
    )
    for sw in stopwords_norm:
        s = s.replace(sw, " ")

    # Eliminar puntuación (mantener guiones y alfanuméricos)
    s = _PAT_PUNTUACION.sub(" ", s)

    # Colapsar espacios y trim
    s = _PAT_ESPACIOS_EXTRA.sub(" ", s).strip()

    return s


# ---------------------------------------------------------------------------
# Matching difuso de nombre de servicio (T11)
# ---------------------------------------------------------------------------

def evaluar_similitud_nombre(a: str, b: str) -> float:
    """Evalúa la similitud entre dos nombres de servicio normalizados.

    Usa difflib.SequenceMatcher (stdlib) sobre las cadenas tal como se reciben
    (ya normalizadas externamente). Retorna un float en [0.0, 1.0].

    Para uso con constantes de umbral:
        ratio >= AUTO_LINK_THRESHOLD (0.90) → auto-vinculación
        ratio >= SUGGESTION_THRESHOLD (0.80) → sugerencia al revisor

    Args:
        a: nombre de servicio normalizado (ej. de la IA).
        b: nombre de servicio normalizado (ej. del proceso en DB).

    Returns:
        float en [0.0, 1.0]. Simétrico: evaluar_similitud_nombre(a, b) == evaluar_similitud_nombre(b, a).
    """
    return difflib.SequenceMatcher(None, a, b).ratio()
