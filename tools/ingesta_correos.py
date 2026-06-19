"""Entrypoint CLI del orquestador de ingesta de correos documental.

Uso:
    py -3.12 tools/ingesta_correos.py
    py -3.12 tools/ingesta_correos.py --folder "Ejemplo-Adqui"
    py -3.12 tools/ingesta_correos.py --since 2026-01-01
    py -3.12 tools/ingesta_correos.py --dry-run

Configuración (.env en tools/):
    ANTHROPIC_API_KEY   — API key de Anthropic (solo local, nunca en Railway)
    ANTHROPIC_MODEL     — modelo a usar (default: claude-sonnet-4-6)
    BACKEND_URL         — URL del backend (ej. https://mi-app.railway.app)
    BACKEND_TOKEN       — JWT del usuario EDITOR de servicio
    FOLDER_KEYWORDS     — palabras clave para identificar la carpeta (ej. ejemplo,adqui)

Para obtener el BACKEND_TOKEN:
    Hacé POST /auth/login con las credenciales del usuario EDITOR en el backend
    y copiá el access_token al .env.
"""
from __future__ import annotations

import argparse
import logging
import os
import sys
from datetime import datetime

# En Windows la consola usa cp1252 y truena al imprimir caracteres como "→" o
# tildes (UnicodeEncodeError). Forzamos UTF-8 en stdout/stderr para que el
# reporte y los asuntos de los correos se impriman sin reventar.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Asegurar que el directorio raíz del proyecto esté en PYTHONPATH
# para que los imports tools.ingesta.* funcionen
_proyecto_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _proyecto_root not in sys.path:
    sys.path.insert(0, _proyecto_root)

# Cargar .env antes de cualquier otra importación
try:
    from dotenv import load_dotenv
    _env_path = os.path.join(os.path.dirname(__file__), ".env")
    if os.path.exists(_env_path):
        load_dotenv(dotenv_path=_env_path, override=False)
        print(f"[OK] Configuración cargada desde: {_env_path}")
    else:
        print(
            f"[AVISO] No se encontró {_env_path}. "
            "Copiá tools/.env.example a tools/.env y completá los valores."
        )
except ImportError:
    print("[AVISO] python-dotenv no instalado. Usando variables de entorno del sistema.")

from tools.ingesta.orquestador import IngestaBatchError, ejecutar_ingesta


# ---------------------------------------------------------------------------
# Configuración de logging
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Orquestador de ingesta de correos de Outlook al sistema documental.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument(
        "--folder",
        dest="folder",
        type=str,
        default="",
        help=(
            "Keywords para identificar la carpeta de Outlook (separadas por coma). "
            "Ej: 'Ejemplo-Adqui' o 'ejemplo,adqui'. "
            "Override de la env var FOLDER_KEYWORDS."
        ),
    )
    parser.add_argument(
        "--since",
        dest="since",
        type=str,
        default="",
        help="Solo procesar correos recibidos desde esta fecha (YYYY-MM-DD). Ej: 2026-01-01.",
    )
    parser.add_argument(
        "--dry-run",
        dest="dry_run",
        action="store_true",
        help="Lee y extrae pero NO envía al backend. Útil para probar.",
    )
    return parser.parse_args()


def main() -> int:
    args = _parse_args()

    # Parsear --since
    since: datetime | None = None
    if args.since:
        try:
            since = datetime.strptime(args.since, "%Y-%m-%d")
        except ValueError:
            logger.error("Formato de --since inválido: %s. Usar YYYY-MM-DD.", args.since)
            return 1

    # Parsear --folder
    folder_keywords: list[str] | None = None
    if args.folder:
        folder_keywords = [k.strip() for k in args.folder.replace("/", ",").split(",") if k.strip()]

    # Validar configuración mínima
    backend_url = os.environ.get("BACKEND_URL", "").strip()
    if not backend_url and not args.dry_run:
        logger.error(
            "BACKEND_URL no está configurado. "
            "Completá tools/.env con la URL del backend."
        )
        return 1

    if not os.environ.get("ANTHROPIC_API_KEY", "").strip():
        logger.warning(
            "ANTHROPIC_API_KEY no está configurado. "
            "La extracción IA fallará. Completá tools/.env."
        )

    if args.dry_run:
        logger.info("[DRY-RUN] Modo simulación activo — no se enviará nada al backend.")

    # Ejecutar
    try:
        report = ejecutar_ingesta(
            dry_run=args.dry_run,
            since=since,
            folder_keywords=folder_keywords,
        )
    except IngestaBatchError as e:
        logger.error("Error crítico: %s", e)
        return 1
    except KeyboardInterrupt:
        logger.info("Interrumpido por el usuario.")
        return 130

    # Imprimir reporte
    print(report)

    if report.errores_detalle:
        print("\nDetalle de errores:")
        for err in report.errores_detalle:
            print(f"  - [{err['entry_id']}] {err['subject']}: {err['error']}")

    return 0 if report.errores == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
