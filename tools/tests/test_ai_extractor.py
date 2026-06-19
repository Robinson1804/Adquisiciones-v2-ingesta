"""Tests unitarios del extractor IA (tools/ingesta/ai_extractor.py).

IMPORTANTE: no llama a la API real de Anthropic.
Todo el SDK anthropic está mockeado via unittest.mock.
Los tests verifican:
  1. Construcción correcta del request al SDK (tool_name, input_schema, tool_choice).
  2. Parseo correcto de la respuesta tool_use → dict.
  3. Normalización aplicada al resultado (oficio, nombre_servicio_normalizado).
  4. Manejo de errores: timeout, APIError, respuesta sin tool_use.
  5. Raise de ExtraccionError tras agotar reintentos.
"""
from __future__ import annotations

import sys
import types
import importlib
from datetime import datetime, timezone
from unittest.mock import MagicMock, patch, call
import pytest

# ---------------------------------------------------------------------------
# Bootstrap: inyectar stub del módulo 'anthropic' si no está instalado.
# Esto permite que los tests corran sin el SDK real.
# ---------------------------------------------------------------------------

def _make_anthropic_stub():
    """Crea un módulo stub mínimo de anthropic para los tests."""
    stub = types.ModuleType("anthropic")

    # Clases de excepción que el código de producción captura
    class APIError(Exception):
        pass

    class APITimeoutError(APIError):
        pass

    class RateLimitError(APIError):
        pass

    stub.APIError = APIError
    stub.APITimeoutError = APITimeoutError
    stub.RateLimitError = RateLimitError

    # Anthropic client stub
    stub.Anthropic = MagicMock

    return stub


# Inyectar el stub ANTES de importar el módulo bajo test
if "anthropic" not in sys.modules:
    sys.modules["anthropic"] = _make_anthropic_stub()
else:
    # Ya está instalado — aseguramos que las excepciones existan en el stub
    anthropic_mod = sys.modules["anthropic"]
    if not hasattr(anthropic_mod, "APITimeoutError"):
        anthropic_mod.APITimeoutError = type("APITimeoutError", (Exception,), {})
    if not hasattr(anthropic_mod, "RateLimitError"):
        anthropic_mod.RateLimitError = type("RateLimitError", (Exception,), {})


# Importar el módulo bajo test (debe ser después del bootstrap)
from tools.ingesta import ai_extractor as modulo
from tools.ingesta.ai_extractor import (
    ExtraccionError,
    ExtractionRequest,
    extraer_datos_correo,
    _construir_mensajes,
    TOOL_NAME,
    INPUT_SCHEMA,
)


# ---------------------------------------------------------------------------
# Fixtures
# ---------------------------------------------------------------------------

@pytest.fixture()
def raw_email_dict() -> dict:
    """Correo de prueba mínimo (no usa RawEmail para no depender del lector)."""
    return {
        "subject": "TDR Sistema de Información Estadística 2026",
        "sender_name": "Juan Pérez",
        "sender_email": "jperez@proveedor.com",
        "received_at": datetime(2026, 3, 15, 10, 30, tzinfo=timezone.utc),
        "body_clean": (
            "Adjunto TDR para el servicio de desarrollo del Sistema de Información Estadística. "
            "OFICIO N° 267-2026-INEI/OTIN. OS N° 1234. SIAF 56789."
        ),
        "attachment_names": ["TDR-SIE-2026.pdf", "Cotizacion-SIE.xlsx"],
    }


@pytest.fixture()
def respuesta_tool_use() -> MagicMock:
    """Simula respuesta exitosa de la API con content_block de tipo tool_use."""
    bloque = MagicMock()
    bloque.type = "tool_use"
    bloque.name = TOOL_NAME
    bloque.input = {
        "nombre_servicio": "Servicio de desarrollo del Sistema de Información Estadística",
        "nombre_servicio_normalizado": "desarrollo del sistema de informacion estadistica",
        "numero_oficio_principal": "N°267-2026-INEI/OTIN",
        "oss": ["1234"],
        "siaf": "56789",
        "proveedor": "Juan Pérez",
        "tipo": "SERVICIO",
        "fechas": {
            "fecha_documento": "2026-03-15",
            "fecha_recepcion": None,
        },
        "documentos": [
            {"nombre": "TDR-SIE-2026.pdf", "tipo_clasificado": "TDR", "confianza": 0.97},
            {"nombre": "Cotizacion-SIE.xlsx", "tipo_clasificado": "COTIZACION", "confianza": 0.91},
        ],
    }

    response = MagicMock()
    response.content = [bloque]
    response.stop_reason = "tool_use"
    return response


@pytest.fixture()
def mock_client(respuesta_tool_use) -> MagicMock:
    """Stub del cliente Anthropic que devuelve una respuesta exitosa."""
    cliente = MagicMock()
    cliente.messages.create.return_value = respuesta_tool_use
    return cliente


# ---------------------------------------------------------------------------
# T21a — Construcción correcta del request al SDK
# ---------------------------------------------------------------------------

class TestConstruccionRequest:
    """El extractor debe construir el request con los campos exactos que exige Anthropic."""

    def test_mensajes_contienen_subject_y_cuerpo(self, raw_email_dict):
        mensajes = _construir_mensajes(ExtractionRequest(**raw_email_dict))
        contenido_user = mensajes[-1]["content"]
        assert raw_email_dict["subject"] in contenido_user
        assert raw_email_dict["body_clean"] in contenido_user

    def test_mensajes_incluyen_nombres_adjuntos(self, raw_email_dict):
        mensajes = _construir_mensajes(ExtractionRequest(**raw_email_dict))
        contenido_user = mensajes[-1]["content"]
        for nombre in raw_email_dict["attachment_names"]:
            assert nombre in contenido_user

    def test_tool_name_constante(self):
        """El nombre de la herramienta debe ser exactamente TOOL_NAME."""
        assert TOOL_NAME == "extraer_datos_correo"

    def test_input_schema_tiene_required(self):
        """El schema debe tener required: nombre_servicio, tipo, documentos."""
        requeridos = INPUT_SCHEMA.get("required", [])
        assert "nombre_servicio" in requeridos
        assert "tipo" in requeridos
        assert "documentos" in requeridos

    def test_input_schema_tipo_enum(self):
        """tipo debe ser enum [BIEN, SERVICIO]."""
        tipo_prop = INPUT_SCHEMA["properties"]["tipo"]
        assert set(tipo_prop["enum"]) == {"BIEN", "SERVICIO"}

    def test_client_llamado_con_tool_choice(self, raw_email_dict, mock_client):
        """messages.create debe recibir tool_choice={"type": "tool", "name": TOOL_NAME}."""
        extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        kwargs = mock_client.messages.create.call_args.kwargs
        assert kwargs.get("tool_choice") == {"type": "tool", "name": TOOL_NAME}

    def test_client_llamado_con_tools_lista(self, raw_email_dict, mock_client):
        """messages.create debe recibir una lista de tools con el schema correcto."""
        extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        kwargs = mock_client.messages.create.call_args.kwargs
        tools = kwargs.get("tools", [])
        assert len(tools) == 1
        assert tools[0]["name"] == TOOL_NAME
        assert "input_schema" in tools[0]

    def test_client_usa_modelo_configurable(self, raw_email_dict, mock_client, monkeypatch):
        """El modelo debe venir de ANTHROPIC_MODEL o default a claude-sonnet-4-6."""
        monkeypatch.setenv("ANTHROPIC_MODEL", "claude-opus-4-5")
        extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        kwargs = mock_client.messages.create.call_args.kwargs
        assert kwargs.get("model") == "claude-opus-4-5"

    def test_client_usa_modelo_default(self, raw_email_dict, mock_client, monkeypatch):
        """Si no hay env var, usa claude-sonnet-4-6 por defecto."""
        monkeypatch.delenv("ANTHROPIC_MODEL", raising=False)
        extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        kwargs = mock_client.messages.create.call_args.kwargs
        assert kwargs.get("model") == "claude-sonnet-4-6"


# ---------------------------------------------------------------------------
# T21b — Parseo de respuesta tool_use
# ---------------------------------------------------------------------------

class TestParseoRespuesta:
    """El extractor debe parsear correctamente el bloque tool_use de la respuesta."""

    def test_retorna_dict_con_nombre_servicio(self, raw_email_dict, mock_client):
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["nombre_servicio"] == (
            "Servicio de desarrollo del Sistema de Información Estadística"
        )

    def test_retorna_dict_con_tipo(self, raw_email_dict, mock_client):
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["tipo"] == "SERVICIO"

    def test_retorna_lista_documentos(self, raw_email_dict, mock_client):
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert len(resultado["documentos"]) == 2
        assert resultado["documentos"][0]["tipo_clasificado"] == "TDR"

    def test_retorna_oss_como_lista(self, raw_email_dict, mock_client):
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert isinstance(resultado["oss"], list)
        assert "1234" in resultado["oss"]


# ---------------------------------------------------------------------------
# T21c — Normalización aplicada al resultado
# ---------------------------------------------------------------------------

class TestNormalizacion:
    """El extractor aplica normalizar_oficio y normalizar_nombre_servicio al resultado."""

    def test_oficio_normalizado_correctamente(self, raw_email_dict, mock_client):
        """N°267-2026-INEI/OTIN → 267-2026-INEI/OTIN."""
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["numero_oficio"] == "267-2026-INEI/OTIN"

    def test_oficio_raw_preservado(self, raw_email_dict, mock_client):
        """El raw debe quedar en numero_oficio_raw."""
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["numero_oficio_raw"] == "N°267-2026-INEI/OTIN"

    def test_oficio_placeholder_ceros_normaliza_a_none(self, raw_email_dict, mock_client, respuesta_tool_use):
        """'0000' como oficio debe normalizarse a None."""
        respuesta_tool_use.content[0].input["numero_oficio_principal"] = "0000"
        mock_client.messages.create.return_value = respuesta_tool_use
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["numero_oficio"] is None

    def test_oficio_none_queda_none(self, raw_email_dict, mock_client, respuesta_tool_use):
        """Si la IA devuelve null, oficio queda None."""
        respuesta_tool_use.content[0].input["numero_oficio_principal"] = None
        mock_client.messages.create.return_value = respuesta_tool_use
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        assert resultado["numero_oficio"] is None

    def test_nombre_servicio_normalizado_aplicado(self, raw_email_dict, mock_client, respuesta_tool_use):
        """nombre_servicio_normalizado en el resultado usa la función del módulo normalizers."""
        # La IA puede devolver cualquier string; el extractor lo re-normaliza igual
        respuesta_tool_use.content[0].input["nombre_servicio_normalizado"] = "SERVICIO DE ALGO"
        mock_client.messages.create.return_value = respuesta_tool_use
        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_client)
        # normalizar_nombre_servicio("SERVICIO DE ALGO") quita "servicio de " → "algo"
        assert resultado["nombre_servicio_normalizado"] == "algo"


# ---------------------------------------------------------------------------
# T21d — Manejo de errores y reintentos
# ---------------------------------------------------------------------------

class TestManejoErrores:
    """Verifica retry con backoff y raise de ExtraccionError tras agotar intentos."""

    def test_timeout_reintenta_3_veces(self, raw_email_dict, monkeypatch):
        """APITimeoutError debe disparar reintentos (3 intentos totales)."""
        import anthropic as ant_mod
        TimeoutError = ant_mod.APITimeoutError

        mock_cliente = MagicMock()
        mock_cliente.messages.create.side_effect = TimeoutError("timeout")

        # Monkeypatch sleep para que los tests sean rápidos
        monkeypatch.setattr(modulo, "_sleep", lambda s: None)

        with pytest.raises(ExtraccionError) as exc_info:
            extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_cliente)

        assert mock_cliente.messages.create.call_count == 3
        assert "timeout" in str(exc_info.value).lower() or "reintentos" in str(exc_info.value).lower()

    def test_rate_limit_reintenta_3_veces(self, raw_email_dict, monkeypatch):
        """RateLimitError debe disparar reintentos."""
        import anthropic as ant_mod
        RateLimit = ant_mod.RateLimitError

        mock_cliente = MagicMock()
        mock_cliente.messages.create.side_effect = RateLimit("rate limit")

        monkeypatch.setattr(modulo, "_sleep", lambda s: None)

        with pytest.raises(ExtraccionError):
            extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_cliente)

        assert mock_cliente.messages.create.call_count == 3

    def test_api_error_no_retriable_falla_directo(self, raw_email_dict, monkeypatch):
        """APIError genérico (no timeout ni rate limit) falla en el primer intento."""
        import anthropic as ant_mod

        mock_cliente = MagicMock()
        # APIError base (no timeout) — no debe reintentar
        mock_cliente.messages.create.side_effect = ant_mod.APIError("auth error")

        monkeypatch.setattr(modulo, "_sleep", lambda s: None)

        with pytest.raises(ExtraccionError):
            extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_cliente)

        # No reintenta — solo 1 llamada
        assert mock_cliente.messages.create.call_count == 1

    def test_respuesta_sin_bloque_tool_use_lanza_error(self, raw_email_dict):
        """Si la respuesta no tiene content_block de tipo tool_use, lanza ExtraccionError."""
        respuesta_vacia = MagicMock()
        respuesta_vacia.content = []
        respuesta_vacia.stop_reason = "end_turn"

        mock_cliente = MagicMock()
        mock_cliente.messages.create.return_value = respuesta_vacia

        with pytest.raises(ExtraccionError, match="tool_use"):
            extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_cliente)

    def test_reintenta_luego_exito(self, raw_email_dict, respuesta_tool_use, monkeypatch):
        """Si el 1er intento falla por timeout pero el 2do tiene éxito, devuelve el resultado."""
        import anthropic as ant_mod

        mock_cliente = MagicMock()
        mock_cliente.messages.create.side_effect = [
            ant_mod.APITimeoutError("timeout"),
            respuesta_tool_use,
        ]

        monkeypatch.setattr(modulo, "_sleep", lambda s: None)

        resultado = extraer_datos_correo(ExtractionRequest(**raw_email_dict), cliente=mock_cliente)
        assert mock_cliente.messages.create.call_count == 2
        assert "nombre_servicio" in resultado


# ---------------------------------------------------------------------------
# T-HYB-3 — ExtractionRequest.referencias + _construir_mensajes con referencias
# ---------------------------------------------------------------------------

class TestReferenciasEnPrompt:
    """_construir_mensajes incluye sección de referencias cuando el campo no está vacío."""

    def test_extraction_request_tiene_campo_referencias(self, raw_email_dict):
        """ExtractionRequest acepta el campo referencias (str, default '')."""
        req = ExtractionRequest(**raw_email_dict)
        assert hasattr(req, "referencias")
        assert req.referencias == ""

    def test_extraction_request_acepta_referencias_con_valor(self, raw_email_dict):
        req = ExtractionRequest(**raw_email_dict, referencias="267-2026-INEI/OTIN | O/S: 3951")
        assert req.referencias == "267-2026-INEI/OTIN | O/S: 3951"

    def test_prompt_incluye_seccion_referencias_cuando_hay_datos(self, raw_email_dict):
        req = ExtractionRequest(
            **raw_email_dict,
            referencias="OFICIO N°267-2026-INEI/OTIN | O/S: 3951 | SIAF: 5059",
        )
        mensajes = _construir_mensajes(req)
        contenido = mensajes[-1]["content"]
        assert "267-2026-INEI/OTIN" in contenido
        assert "DATOS DETECTADOS" in contenido.upper() or "detectados" in contenido.lower()

    def test_prompt_no_incluye_seccion_cuando_referencias_vacias(self, raw_email_dict):
        req = ExtractionRequest(**raw_email_dict, referencias="")
        mensajes = _construir_mensajes(req)
        contenido = mensajes[-1]["content"]
        # Sin datos detectados, no debe haber sección extra de referencias
        assert "DATOS DETECTADOS" not in contenido.upper()

    def test_prompt_menciona_numero_oficio_otin_en_seccion_referencias(self, raw_email_dict):
        """La sección de referencias debe ser clara sobre el número de oficio."""
        req = ExtractionRequest(
            **raw_email_dict,
            referencias="OFICIO N°267-2026-INEI/OTIN",
        )
        mensajes = _construir_mensajes(req)
        contenido = mensajes[-1]["content"]
        assert "267-2026-INEI/OTIN" in contenido


# ---------------------------------------------------------------------------
# T-HYB-4 — Orquestador propaga referencias de RawEmail a ExtractionRequest
# ---------------------------------------------------------------------------

class TestOrquestadorPropagaReferencias:
    """ejecutar_ingesta construye ExtractionRequest con referencias=raw.referencias."""

    def test_extraction_request_incluye_referencias_del_raw_email(self):
        """El orquestador pasa raw.referencias al ExtractionRequest."""
        from tools.ingesta.orquestador import ejecutar_ingesta
        from tools.ingesta.outlook_reader import RawEmail, AttachmentRef

        correo_mock = RawEmail(
            entry_id="ID-REF-001",
            subject="Cotización OTIN",
            sender_name="Proveedor SA",
            sender_email="proveedor@sa.com",
            received_at=datetime(2026, 3, 15, 10, 0),
            body_clean="Adjunto cotización.",
            referencias="OFICIO N°267-2026-INEI/OTIN | O/S: 3951",
        )

        respuesta_ia = {
            "nombre_servicio": "Servicio X",
            "nombre_servicio_normalizado": "servicio x",
            "numero_oficio_principal": "OFICIO N°267-2026-INEI/OTIN",
            "oss": ["3951"],
            "siaf": None,
            "proveedor": "Proveedor SA",
            "tipo": "SERVICIO",
            "fechas": {},
            "documentos": [],
        }

        extraction_requests_capturados = []

        def mock_extraer(req, cliente=None):
            extraction_requests_capturados.append(req)
            from tools.ingesta.normalizers import normalizar_oficio, normalizar_nombre_servicio
            datos = dict(respuesta_ia)
            datos["numero_oficio_raw"] = datos.get("numero_oficio_principal")
            datos["numero_oficio"] = normalizar_oficio(datos.get("numero_oficio_principal"))
            datos["nombre_servicio_normalizado"] = normalizar_nombre_servicio(
                datos.get("nombre_servicio_normalizado", "")
            )
            return datos

        session_mock = MagicMock()
        session_mock.get.return_value = MagicMock(
            status_code=200, json=lambda: {"entry_ids": []}
        )
        session_mock.post.return_value = MagicMock(
            status_code=201, json=lambda: {"status": "created", "estado_revision": "PENDIENTE"}
        )

        with patch("tools.ingesta.orquestador.read_folder", return_value=[correo_mock]):
            with patch("tools.ingesta.orquestador.extraer_datos_correo", side_effect=mock_extraer):
                ejecutar_ingesta(session=session_mock, folder_keywords=["ejemplo"])

        assert len(extraction_requests_capturados) == 1
        req_capturado = extraction_requests_capturados[0]
        assert req_capturado.referencias == "OFICIO N°267-2026-INEI/OTIN | O/S: 3951"
