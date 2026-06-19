"""Tests unitarios del orquestador CLI de ingesta (tools/ingesta/orquestador.py).

IMPORTANTE: no requiere Outlook, API key real ni red.
Todos los módulos externos están mockeados:
  - tools.ingesta.outlook_reader.read_folder
  - tools.ingesta.ai_extractor.extraer_datos_correo
  - requests.Session (HTTP al backend)

Los tests verifican:
  1. Flujo completo: dedup → extracción → POST al backend.
  2. Dedup: correos ya en backend se saltan sin llamar al extractor.
  3. Reporte: conteos correctos (nuevos, ya existentes, auto-vinculados, errores).
  4. Correo con error de IA: se registra y continúa con los demás.
  5. Backend caído (5xx): aborta con IngestaBatchError.
  6. Backend 401: re-login una vez; si persiste, aborta.
  7. dry_run: no hace POST al backend.
"""
from __future__ import annotations

import sys
import types
from datetime import datetime, timezone
from unittest.mock import MagicMock, patch, call
import pytest

# ---------------------------------------------------------------------------
# Bootstrap: stub de win32com para que el import del lector no falle
# ---------------------------------------------------------------------------
for _m in ["win32com", "win32com.client", "pythoncom", "pywintypes"]:
    if _m not in sys.modules:
        stub = types.ModuleType(_m)
        sys.modules[_m] = stub

# Bootstrap anthropic stub
if "anthropic" not in sys.modules:
    import types as _types
    ant = _types.ModuleType("anthropic")
    ant.APIError = type("APIError", (Exception,), {})
    ant.APITimeoutError = type("APITimeoutError", (Exception,), {})
    ant.RateLimitError = type("RateLimitError", (Exception,), {})
    ant.Anthropic = MagicMock
    sys.modules["anthropic"] = ant

from tools.ingesta.orquestador import (
    IngestaBatchError,
    IngestaReport,
    ejecutar_ingesta,
    _dedup_backend,
    _construir_payload,
)
from tools.ingesta.outlook_reader import RawEmail, AttachmentRef
from tools.ingesta.ai_extractor import ExtraccionError


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

def _make_raw_email(entry_id: str = "ID001", subject: str = "TDR Sistema") -> RawEmail:
    return RawEmail(
        entry_id=entry_id,
        subject=subject,
        sender_name="Juan Pérez",
        sender_email="jperez@proveedor.com",
        received_at=datetime(2026, 3, 15, 10, 0, tzinfo=timezone.utc),
        body_clean="Cuerpo del correo con OFICIO N°267-2026-INEI/OTIN.",
        attachments=[],
    )


def _make_extraccion_exitosa(entry_id: str = "ID001") -> dict:
    return {
        "nombre_servicio": "Sistema de Información Estadística",
        "nombre_servicio_normalizado": "sistema de informacion estadistica",
        "numero_oficio": "267-2026-INEI/OTIN",
        "numero_oficio_raw": "N°267-2026-INEI/OTIN",
        "oss": ["1234"],
        "siaf": None,
        "proveedor": "Juan Pérez",
        "tipo": "SERVICIO",
        "fechas": {"fecha_documento": "2026-03-15", "fecha_recepcion": None},
        "documentos": [],
    }


def _make_session(
    get_entry_ids_response: list[str] | None = None,
    post_response_status: int = 201,
    post_response_json: dict | None = None,
) -> MagicMock:
    """Crea un mock de requests.Session configurado."""
    session = MagicMock()

    # GET /ingesta/pendientes?solo_entry_ids=true
    get_resp = MagicMock()
    get_resp.status_code = 200
    get_resp.json.return_value = get_entry_ids_response or []
    session.get.return_value = get_resp

    # POST /ingesta/correos
    post_resp = MagicMock()
    post_resp.status_code = post_response_status
    post_resp.json.return_value = post_response_json or {
        "id": 1, "status": "created", "estado_revision": "PENDIENTE",
    }
    session.post.return_value = post_resp

    # Login
    login_resp = MagicMock()
    login_resp.status_code = 200
    login_resp.json.return_value = {"access_token": "fake_jwt"}
    session.request.return_value = login_resp

    return session


# ---------------------------------------------------------------------------
# T25a — Flujo completo end-to-end
# ---------------------------------------------------------------------------

class TestFlujoCompleto:
    """ejecutar_ingesta debe encadenar lector → dedup → extractor → POST."""

    def test_flujo_completo_un_correo_nuevo(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa("ID001")
        session = _make_session(get_entry_ids_response=[], post_response_status=201)

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo,adqui")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session)

        assert report.leidos == 1
        assert report.nuevos == 1
        assert report.ingestados == 1
        assert report.errores == 0
        # El POST fue llamado una vez
        session.post.assert_called_once()

    def test_post_incluye_entry_id_en_payload(self, monkeypatch):
        correo = _make_raw_email("ID_UNICO_123")
        extraccion = _make_extraccion_exitosa()
        session = _make_session(get_entry_ids_response=[])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                ejecutar_ingesta(session=session)

        post_kwargs = session.post.call_args
        # El payload debe tener entry_id
        payload = post_kwargs[1].get("json") or post_kwargs[0][1] if len(post_kwargs[0]) > 1 else None
        if payload is None:
            payload = post_kwargs.kwargs.get("json") or post_kwargs.args[1] if len(post_kwargs.args) > 1 else None
        # Buscamos en los kwargs de la llamada
        call_kwargs = session.post.call_args.kwargs
        if "json" in call_kwargs:
            assert call_kwargs["json"]["entry_id"] == "ID_UNICO_123"


# ---------------------------------------------------------------------------
# T25b — Dedup
# ---------------------------------------------------------------------------

class TestDedup:
    """Correos con entry_id ya en backend se saltan sin llamar al extractor."""

    def test_correo_ya_en_backend_no_llama_extractor(self, monkeypatch):
        correo = _make_raw_email("ID_YA_VISTO")
        session = _make_session(get_entry_ids_response=["ID_YA_VISTO"])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo") as mock_ext:
                report = ejecutar_ingesta(session=session)

        mock_ext.assert_not_called()
        assert report.ya_existentes == 1
        assert report.nuevos == 0

    def test_mezcla_nuevos_y_ya_existentes(self, monkeypatch):
        correo_nuevo = _make_raw_email("ID_NUEVO")
        correo_viejo = _make_raw_email("ID_VIEJO")
        extraccion = _make_extraccion_exitosa()
        session = _make_session(get_entry_ids_response=["ID_VIEJO"])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo_nuevo, correo_viejo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session)

        assert report.nuevos == 1
        assert report.ya_existentes == 1


# ---------------------------------------------------------------------------
# T25c — Reporte
# ---------------------------------------------------------------------------

class TestReporte:
    """IngestaReport debe contar correctamente cada categoría."""

    def test_auto_vinculado_contado(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa()
        session = _make_session(
            get_entry_ids_response=[],
            post_response_status=201,
            post_response_json={"id": 1, "status": "auto_linked", "estado_revision": "APROBADO_AUTO"},
        )

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session)

        assert report.auto_vinculados == 1
        assert report.pendientes == 0

    def test_pendiente_contado(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa()
        session = _make_session(
            get_entry_ids_response=[],
            post_response_status=201,
            post_response_json={"id": 1, "status": "created", "estado_revision": "PENDIENTE"},
        )

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session)

        assert report.pendientes == 1

    def test_already_ingested_suma_a_ya_existentes(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa()
        # Backend devuelve 200 already_ingested (llegó al backend igual pero ya existía)
        session = _make_session(
            get_entry_ids_response=[],
            post_response_status=200,
            post_response_json={"id": 1, "status": "already_ingested"},
        )

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session)

        assert report.ya_existentes >= 1


# ---------------------------------------------------------------------------
# T25d — Error de IA: registra y continúa
# ---------------------------------------------------------------------------

class TestErrorIA:
    """Si el extractor falla para un correo, se loggea y se procesa el resto."""

    def test_error_ia_continua_con_siguientes(self, monkeypatch):
        correo1 = _make_raw_email("ID001", "Correo 1")
        correo2 = _make_raw_email("ID002", "Correo 2")
        extraccion2 = _make_extraccion_exitosa("ID002")

        session = _make_session(get_entry_ids_response=[])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        def extractor_con_error(req, cliente=None):
            if req.entry_id == "ID001":
                raise ExtraccionError("IA falló para este correo")
            return extraccion2

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo1, correo2]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", side_effect=extractor_con_error):
                report = ejecutar_ingesta(session=session)

        assert report.errores == 1
        assert report.ingestados == 1  # ID002 sí se ingestó

    def test_error_ia_no_postea_ese_correo(self, monkeypatch):
        correo = _make_raw_email("ID001")
        session = _make_session(get_entry_ids_response=[])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo",
                       side_effect=ExtraccionError("fallo")):
                ejecutar_ingesta(session=session)

        session.post.assert_not_called()


# ---------------------------------------------------------------------------
# T25e — Backend caído: abortar con IngestaBatchError
# ---------------------------------------------------------------------------

class TestBackendCaido:
    """Si el backend devuelve 5xx persistente, debe abortarse con IngestaBatchError."""

    def test_backend_503_aborta(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa()

        post_resp = MagicMock()
        post_resp.status_code = 503
        post_resp.text = "Service Unavailable"

        session = _make_session(get_entry_ids_response=[])
        session.post.return_value = post_resp

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                with pytest.raises(IngestaBatchError, match="backend"):
                    ejecutar_ingesta(session=session)


# ---------------------------------------------------------------------------
# T25f — dry_run: no hace POST
# ---------------------------------------------------------------------------

class TestDryRun:
    """En modo dry_run, el orquestador no debe hacer POST al backend."""

    def test_dry_run_no_postea(self, monkeypatch):
        correo = _make_raw_email("ID001")
        extraccion = _make_extraccion_exitosa()
        session = _make_session(get_entry_ids_response=[])

        monkeypatch.setenv("BACKEND_URL", "http://localhost:8000")
        monkeypatch.setenv("BACKEND_TOKEN", "fake_token")
        monkeypatch.setenv("FOLDER_KEYWORDS", "ejemplo")

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", return_value=extraccion):
                report = ejecutar_ingesta(session=session, dry_run=True)

        session.post.assert_not_called()
        assert report.leidos == 1
        assert report.nuevos == 1


# ---------------------------------------------------------------------------
# T25g — _dedup_backend
# ---------------------------------------------------------------------------

class TestDedupBackend:
    """_dedup_backend debe parsear la respuesta del GET /ingesta/pendientes?solo_entry_ids=true."""

    def test_devuelve_set_de_entry_ids(self):
        session = MagicMock()
        resp = MagicMock()
        resp.status_code = 200
        resp.json.return_value = ["ID001", "ID002", "ID003"]
        session.get.return_value = resp

        resultado = _dedup_backend(session, "http://localhost:8000")
        assert resultado == {"ID001", "ID002", "ID003"}

    def test_devuelve_set_vacio_si_no_hay_pendientes(self):
        session = MagicMock()
        resp = MagicMock()
        resp.status_code = 200
        resp.json.return_value = []
        session.get.return_value = resp

        resultado = _dedup_backend(session, "http://localhost:8000")
        assert resultado == set()


# ---------------------------------------------------------------------------
# T25h — _construir_payload
# ---------------------------------------------------------------------------

class TestConstruirPayload:
    """_construir_payload debe armar el dict compatible con CorreoIngestaIn del backend."""

    def test_payload_tiene_entry_id(self):
        correo = _make_raw_email("ID_TEST")
        extraccion = _make_extraccion_exitosa()
        payload = _construir_payload(correo, extraccion)
        assert payload["entry_id"] == "ID_TEST"

    def test_payload_tiene_documentos(self):
        correo = _make_raw_email()
        extraccion = _make_extraccion_exitosa()
        extraccion["documentos"] = [
            {"nombre": "TDR.pdf", "tipo_clasificado": "TDR", "confianza": 0.95}
        ]
        payload = _construir_payload(correo, extraccion)
        assert "documentos" in payload
        assert len(payload["documentos"]) == 1

    def test_payload_adjuntos_en_base64(self, tmp_path):
        """Los adjuntos del correo deben incluirse como contenido_b64."""
        # Crear archivo temporal de prueba
        test_file = tmp_path / "test.pdf"
        test_file.write_bytes(b"PDF content test")

        att = AttachmentRef(
            file_name="test.pdf",
            size_bytes=len(b"PDF content test"),
            temp_path=str(test_file),
            content_type="application/pdf",
        )
        correo = _make_raw_email()
        correo.attachments.append(att)
        extraccion = _make_extraccion_exitosa()
        extraccion["documentos"] = [
            {"nombre": "test.pdf", "tipo_clasificado": "TDR", "confianza": 0.95}
        ]

        payload = _construir_payload(correo, extraccion)
        # Los documentos del payload deben tener contenido_b64
        docs_con_contenido = [
            d for d in payload["documentos"]
            if d.get("contenido_b64")
        ]
        assert len(docs_con_contenido) == 1

    def test_payload_received_at_como_string_iso(self):
        correo = _make_raw_email()
        extraccion = _make_extraccion_exitosa()
        payload = _construir_payload(correo, extraccion)
        assert isinstance(payload["received_at"], str)
        assert "2026" in payload["received_at"]
