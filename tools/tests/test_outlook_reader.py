"""Tests unitarios del lector Outlook (tools/ingesta/outlook_reader.py).

IMPORTANTE: no requiere Outlook instalado ni win32com real.
win32com y pythoncom están mockeados antes de importar el módulo.

Los tests verifican:
  1. read_folder devuelve RawEmail con todos los campos.
  2. Resolución de email SMTP para remitentes Exchange X.500.
  3. Dedup por EntryID: correos ya vistos se saltan.
  4. Filtrado de adjuntos basura (image00x pequeños, logos, firmas).
  5. Conservación de adjuntos válidos (PDF, docx, imágenes grandes).
  6. Limpieza de cuerpo: corte de threads/firmas.
  7. Filtro Class==43 (solo MailItem).
"""
from __future__ import annotations

import sys
import types
import base64
from datetime import datetime, timezone
from unittest.mock import MagicMock, patch, PropertyMock
import pytest

# ---------------------------------------------------------------------------
# Bootstrap: stub de win32com y pythoncom antes de importar el módulo
# ---------------------------------------------------------------------------

def _make_win32com_stub():
    """Crea el stub mínimo de win32com.client para tests."""
    win32com = types.ModuleType("win32com")
    win32com.client = types.ModuleType("win32com.client")
    win32com.client.Dispatch = MagicMock()
    return win32com


def _make_pythoncom_stub():
    stub = types.ModuleType("pythoncom")
    stub.CoInitialize = MagicMock()
    return stub


def _make_pywintypes_stub():
    stub = types.ModuleType("pywintypes")
    stub.com_error = type("com_error", (Exception,), {})
    return stub


# Inyectar stubs antes de importar el módulo bajo test
for _mod_name, _factory in [
    ("win32com", _make_win32com_stub),
    ("win32com.client", lambda: _make_win32com_stub().client),
    ("pythoncom", _make_pythoncom_stub),
    ("pywintypes", _make_pywintypes_stub),
]:
    if _mod_name not in sys.modules:
        sys.modules[_mod_name] = _factory()


from tools.ingesta.outlook_reader import (
    RawEmail,
    AttachmentRef,
    read_folder,
    _es_adjunto_basura,
    _extraer_referencias_crudo,
    _limpiar_cuerpo,
    _resolver_email_smtp,
    OutlookLectorError,
)


# ---------------------------------------------------------------------------
# Helpers para construir mocks de items de Outlook
# ---------------------------------------------------------------------------

def _make_attachment(
    filename: str,
    size: int = 50_000,
    tipo: int = 1,  # 1=archivo, 4=item adjunto
    content_id: str = "",
) -> MagicMock:
    """Crea un mock de un adjunto de Outlook."""
    att = MagicMock()
    att.FileName = filename
    att.Size = size
    att.Type = tipo
    # PR_ATTACH_CONTENT_ID vía PropertyAccessor — solo si es inline
    pa = MagicMock()
    pa.GetProperty.return_value = content_id if content_id else None
    att.PropertyAccessor = pa
    return att


def _make_mail_item(
    entry_id: str = "ABC123",
    subject: str = "TDR Sistema",
    sender_name: str = "Juan Pérez",
    sender_email: str = "jperez@proveedor.com",
    sender_email_type: str = "SMTP",
    received_at: datetime | None = None,
    body: str = "Cuerpo del correo.",
    attachments: list | None = None,
    mail_class: int = 43,
) -> MagicMock:
    """Crea un mock de un MailItem de Outlook."""
    if received_at is None:
        received_at = datetime(2026, 3, 15, 10, 0, tzinfo=timezone.utc)
    if attachments is None:
        attachments = []

    item = MagicMock()
    item.EntryID = entry_id
    item.Subject = subject
    item.SenderName = sender_name
    item.SenderEmailAddress = sender_email
    item.SenderEmailType = sender_email_type
    item.ReceivedTime = received_at
    item.Body = body
    item.Class = mail_class

    # Adjuntos
    atts = MagicMock()
    atts.Count = len(attachments)
    atts.Item.side_effect = lambda i: attachments[i - 1]
    item.Attachments = atts

    return item


def _make_folder_with_items(items: list[MagicMock]) -> MagicMock:
    """Crea un mock de una carpeta de Outlook con los items dados."""
    folder = MagicMock()
    folder.Name = "Ejemplo-Adqui"
    folder_items = MagicMock()
    folder_items.Count = len(items)
    folder_items.__iter__ = lambda self: iter(items)

    # .Sort() no falla
    folder_items.Sort = MagicMock()
    folder.Items = folder_items
    folder.Folders = MagicMock()
    folder.Folders.__iter__ = lambda self: iter([])
    return folder


# ---------------------------------------------------------------------------
# T23a — read_folder devuelve RawEmail con los campos correctos
# ---------------------------------------------------------------------------

class TestReadFolderBasico:
    """read_folder debe devolver una lista de RawEmail con todos los campos."""

    def test_devuelve_lista(self, tmp_path):
        item = _make_mail_item()
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto") as mock_guardar:
                mock_guardar.return_value = None
                resultado = read_folder(folder_keywords=["ejemplo", "adqui"])

        assert isinstance(resultado, list)

    def test_campos_entry_id_subject(self, tmp_path):
        item = _make_mail_item(entry_id="ID001", subject="Mi asunto")
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert len(resultado) == 1
        correo = resultado[0]
        assert correo.entry_id == "ID001"
        assert correo.subject == "Mi asunto"

    def test_campo_sender_email_smtp(self):
        """Para remitentes SMTP, sender_email es la dirección directa."""
        item = _make_mail_item(
            sender_email="jperez@proveedor.com",
            sender_email_type="SMTP",
        )
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert resultado[0].sender_email == "jperez@proveedor.com"

    def test_campo_received_at_es_datetime(self):
        dt = datetime(2026, 3, 15, 10, 30, tzinfo=timezone.utc)
        item = _make_mail_item(received_at=dt)
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert isinstance(resultado[0].received_at, datetime)

    def test_campo_body_clean_no_vacio(self):
        item = _make_mail_item(body="Texto del correo.\nSegunda línea.")
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert resultado[0].body_clean != ""


# ---------------------------------------------------------------------------
# T23b — Resolución de email SMTP para remitentes Exchange X.500
# ---------------------------------------------------------------------------

class TestResolverEmailSMTP:
    """Para remitentes EX (Exchange), debe resolverse el SMTP real."""

    def test_smtp_directo_retorna_sin_cambio(self):
        item = _make_mail_item(
            sender_email="user@empresa.com",
            sender_email_type="SMTP",
        )
        resultado = _resolver_email_smtp(item)
        assert resultado == "user@empresa.com"

    def test_ex_usa_exchange_user(self):
        """Tipo EX → GetExchangeUser().PrimarySmtpAddress."""
        item = MagicMock()
        item.SenderEmailType = "EX"
        item.SenderEmailAddress = "/O=INEI/OU=Exchange/CN=Recipients/CN=jperez"

        exchange_user = MagicMock()
        exchange_user.PrimarySmtpAddress = "jperez@inei.gob.pe"
        item.Sender.GetExchangeUser.return_value = exchange_user

        resultado = _resolver_email_smtp(item)
        assert resultado == "jperez@inei.gob.pe"

    def test_ex_fallback_property_accessor_cuando_exchange_user_falla(self):
        """Si GetExchangeUser() lanza excepción, usa PropertyAccessor con PR_SMTP_ADDRESS."""
        item = MagicMock()
        item.SenderEmailType = "EX"
        item.SenderEmailAddress = "/O=INEI/OU=Exchange/CN=Recipients/CN=jperez"
        item.Sender.GetExchangeUser.side_effect = Exception("no exchange")

        pa = MagicMock()
        pa.GetProperty.return_value = "jperez@inei.gob.pe"
        item.Sender.PropertyAccessor = pa

        resultado = _resolver_email_smtp(item)
        assert resultado == "jperez@inei.gob.pe"

    def test_ex_fallback_vacio_si_todo_falla(self):
        """Si todo falla, devuelve cadena vacía (no es bloqueante)."""
        item = MagicMock()
        item.SenderEmailType = "EX"
        item.SenderEmailAddress = "/O=INEI/OU=Exchange/CN=Recipients/CN=jperez"
        item.Sender.GetExchangeUser.side_effect = Exception("fallo")
        item.Sender.PropertyAccessor.GetProperty.side_effect = Exception("fallo2")

        resultado = _resolver_email_smtp(item)
        assert resultado == ""


# ---------------------------------------------------------------------------
# T23c — Dedup por EntryID
# ---------------------------------------------------------------------------

class TestDedup:
    """Correos con EntryID ya en seen_entry_ids deben saltarse."""

    def test_seen_entry_ids_excluye_correos(self):
        item1 = _make_mail_item(entry_id="ID001", subject="Nuevo")
        item2 = _make_mail_item(entry_id="ID002", subject="Ya visto")
        folder = _make_folder_with_items([item1, item2])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(
                    folder_keywords=["ejemplo"],
                    seen_entry_ids={"ID002"},
                )

        ids = [r.entry_id for r in resultado]
        assert "ID001" in ids
        assert "ID002" not in ids

    def test_seen_entry_ids_vacio_devuelve_todos(self):
        items = [
            _make_mail_item(entry_id=f"ID{i}", subject=f"Correo {i}")
            for i in range(3)
        ]
        folder = _make_folder_with_items(items)

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"], seen_entry_ids=set())

        assert len(resultado) == 3


# ---------------------------------------------------------------------------
# T23d — Filtrado de adjuntos basura
# ---------------------------------------------------------------------------

class TestFiltradoAdjuntos:
    """_es_adjunto_basura debe identificar correctamente adjuntos de firma."""

    def test_imagen_pequena_con_nombre_imagen00x_es_basura(self):
        att = _make_attachment("image001.png", size=5_000)
        assert _es_adjunto_basura(att) is True

    def test_imagen_pequena_con_nombre_logo_es_basura(self):
        att = _make_attachment("logo_inei.png", size=8_000)
        assert _es_adjunto_basura(att) is True

    def test_imagen_pequena_con_nombre_firma_es_basura(self):
        att = _make_attachment("firma.jpg", size=10_000)
        assert _es_adjunto_basura(att) is True

    def test_p7s_firma_digital_es_basura(self):
        att = _make_attachment("smime.p7s", size=1_000)
        assert _es_adjunto_basura(att) is True

    def test_pdf_grande_no_es_basura(self):
        att = _make_attachment("TDR-SIE-2026.pdf", size=500_000)
        assert _es_adjunto_basura(att) is False

    def test_docx_es_valido(self):
        att = _make_attachment("Cotizacion.docx", size=80_000)
        assert _es_adjunto_basura(att) is False

    def test_xlsx_es_valido(self):
        att = _make_attachment("Presupuesto.xlsx", size=120_000)
        assert _es_adjunto_basura(att) is False

    def test_imagen_grande_es_valida_escaneo(self):
        """PNG de más de 50KB puede ser un escaner real."""
        att = _make_attachment("contrato_escaneado.png", size=200_000)
        assert _es_adjunto_basura(att) is False

    def test_imagen00x_grande_tambien_es_basura(self):
        """image001.png aunque sea grande → basura: el patrón imageNNN es una
        imagen inline/firma de Outlook. Un escaneo real tiene nombre descriptivo
        (ver test_imagen_grande_es_valida_escaneo). Las firmas del INEI superan 50KB."""
        att = _make_attachment("image001.png", size=500_000)
        assert _es_adjunto_basura(att) is True

    def test_imagen_descriptiva_grande_es_valida(self):
        """Documento con nombre descriptivo (jpeg de un cronograma) → válido."""
        att = _make_attachment("Cronograma de capacitaciones.jpeg", size=158_000)
        assert _es_adjunto_basura(att) is False


# ---------------------------------------------------------------------------
# T23e — Limpieza de cuerpo del correo
# ---------------------------------------------------------------------------

class TestLimpiezaCuerpo:
    """_limpiar_cuerpo debe cortar threads, firmas y truncar a BODY_MAX_CHARS."""

    def test_corte_de_thread_de(self):
        """Texto después de 'De:' en una nueva línea = inicio del mensaje previo."""
        cuerpo = (
            "Hola, adjunto el TDR.\n\n"
            "De: Alguien\n"
            "Fecha: lunes, 15 de marzo de 2026\n"
            "Para: otro@inei.gob.pe\n"
            "Asunto: Re: TDR\n"
        )
        limpio = _limpiar_cuerpo(cuerpo)
        assert "Hola, adjunto el TDR." in limpio
        # El thread anterior debe cortarse
        assert "De: Alguien" not in limpio

    def test_corte_mensaje_original(self):
        cuerpo = (
            "Enviamos el informe adjunto.\n"
            "-----Mensaje original-----\n"
            "Contenido anterior que no nos interesa."
        )
        limpio = _limpiar_cuerpo(cuerpo)
        assert "Enviamos el informe adjunto." in limpio
        assert "Contenido anterior" not in limpio

    def test_elimina_disclaimer_antes_de_imprimir(self):
        cuerpo = (
            "Adjunto TDR para revisión.\n"
            "Antes de imprimir este correo, piense en el medio ambiente.\n"
        )
        limpio = _limpiar_cuerpo(cuerpo)
        assert "Antes de imprimir" not in limpio

    def test_preserva_contenido_util(self):
        cuerpo = "OFICIO N°267-2026-INEI/OTIN. OS 1234. SIAF 56789."
        limpio = _limpiar_cuerpo(cuerpo)
        assert "267-2026" in limpio
        assert "1234" in limpio

    def test_trunca_a_8000_chars(self):
        cuerpo = "X" * 20_000
        from tools.ingesta.outlook_reader import BODY_MAX_CHARS
        limpio = _limpiar_cuerpo(cuerpo)
        assert len(limpio) <= BODY_MAX_CHARS


# ---------------------------------------------------------------------------
# T23f — Filtro Class == 43 (solo MailItem)
# ---------------------------------------------------------------------------

class TestFiltroClass:
    """Solo MailItem (Class==43) deben procesarse; reuniones y otros se ignoran."""

    def test_ignora_no_mail_item(self):
        mail = _make_mail_item(entry_id="MAIL", mail_class=43)
        reunion = _make_mail_item(entry_id="REUNION", mail_class=26)  # olAppointmentItem
        folder = _make_folder_with_items([mail, reunion])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        ids = [r.entry_id for r in resultado]
        assert "MAIL" in ids
        assert "REUNION" not in ids


# ---------------------------------------------------------------------------
# T23g — Adjuntos en RawEmail
# ---------------------------------------------------------------------------

class TestAdjuntosEnRawEmail:
    """Los adjuntos válidos deben aparecer en RawEmail.attachments."""

    def test_adjunto_pdf_incluido(self, tmp_path):
        pdf_att = _make_attachment("TDR-SIE.pdf", size=200_000)
        img_att = _make_attachment("image001.png", size=5_000)  # basura

        item = _make_mail_item(attachments=[pdf_att, img_att])
        folder = _make_folder_with_items([item])

        # _guardar_adjunto devuelve el path temporal simulado
        def mock_guardar(att, temp_dir):
            if _es_adjunto_basura(att):
                return None
            ref = AttachmentRef(
                file_name=att.FileName,
                size_bytes=att.Size,
                temp_path=str(tmp_path / att.FileName),
                content_type="application/pdf",
            )
            return ref

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", side_effect=mock_guardar):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert len(resultado) == 1
        nombres = [a.file_name for a in resultado[0].attachments]
        assert "TDR-SIE.pdf" in nombres
        assert "image001.png" not in nombres


# ---------------------------------------------------------------------------
# T-HYB-1 — _extraer_referencias_crudo
# ---------------------------------------------------------------------------

class TestExtraerReferenciasCrudo:
    """_extraer_referencias_crudo detecta oficio, O/S y SIAF en el cuerpo crudo."""

    def test_detecta_oficio_otin_con_grado(self):
        body = "Referencia:  OFICIO N°267-2026-INEI/OTIN\nAdjunto cotización."
        resultado = _extraer_referencias_crudo(body)
        assert "267-2026-INEI/OTIN" in resultado

    def test_detecta_oficio_con_ceros_izquierda(self):
        body = "Referencia: OFICIO N°000267-2026-INEI/OTIN\nCotización adjunta."
        resultado = _extraer_referencias_crudo(body)
        assert "267-2026-INEI/OTIN" in resultado

    def test_detecta_oficio_con_espacio_entre_n_y_numero(self):
        body = "Referencia: OFICIO N° 267-2026-INEI/OTIN\nDetalle de cotización."
        resultado = _extraer_referencias_crudo(body)
        assert "267-2026-INEI/OTIN" in resultado

    def test_detecta_oficio_con_numero_ordinal(self):
        body = "Ref: OFICIO Nº 267-2026-INEI/OTIN\nSolicitud de cotización."
        resultado = _extraer_referencias_crudo(body)
        assert "267-2026-INEI/OTIN" in resultado

    def test_sin_oficio_devuelve_cadena_vacia_o_sin_oficio(self):
        body = "Adjunto presupuesto para el servicio solicitado."
        resultado = _extraer_referencias_crudo(body)
        # No hay oficio de OTIN → el resultado no debe contener INEI/OTIN
        assert "INEI/OTIN" not in resultado

    def test_detecta_orden_servicio(self):
        body = "ORDEN DE SERVICIO N°3951\nDetalle del servicio."
        resultado = _extraer_referencias_crudo(body)
        assert "3951" in resultado

    def test_detecta_os_abreviado(self):
        body = "O.S. N° 3951 adjunto."
        resultado = _extraer_referencias_crudo(body)
        assert "3951" in resultado

    def test_detecta_siaf(self):
        body = "SIAF 5059 registrado."
        resultado = _extraer_referencias_crudo(body)
        assert "5059" in resultado

    def test_multiples_referencias_en_un_correo(self):
        body = (
            "Referencia: OFICIO N°267-2026-INEI/OTIN\n"
            "ORDEN DE SERVICIO N°3951\n"
            "SIAF 5059\n"
            "Se adjunta cotización."
        )
        resultado = _extraer_referencias_crudo(body)
        assert "267-2026-INEI/OTIN" in resultado
        assert "3951" in resultado
        assert "5059" in resultado

    def test_cuerpo_vacio_devuelve_cadena_vacia(self):
        assert _extraer_referencias_crudo("") == ""

    def test_cuerpo_none_devuelve_cadena_vacia(self):
        assert _extraer_referencias_crudo(None) == ""

    def test_oficio_no_otin_no_capturado(self):
        """Oficios de otras oficinas (no INEI/OTIN) no deben capturarse."""
        body = "OFICIO N°123-2026-INEI/OGA firmado."
        resultado = _extraer_referencias_crudo(body)
        # No es INEI/OTIN → oficio no en el resultado principal
        assert "INEI/OTIN" not in resultado

    def test_devuelve_str_siempre(self):
        resultado = _extraer_referencias_crudo("Sin datos relevantes aquí.")
        assert isinstance(resultado, str)


# ---------------------------------------------------------------------------
# T-HYB-2 — RawEmail.referencias se puebla en read_folder
# ---------------------------------------------------------------------------

class TestRawEmailReferencias:
    """RawEmail.referencias debe poblarse desde el cuerpo crudo antes de limpiar."""

    def test_rawmail_tiene_campo_referencias(self):
        """RawEmail tiene el campo referencias (str, default '')."""
        email = RawEmail(
            entry_id="X",
            subject="s",
            sender_name="n",
            sender_email="e@e.com",
            received_at=datetime(2026, 1, 1),
            body_clean="",
        )
        assert hasattr(email, "referencias")
        assert isinstance(email.referencias, str)

    def test_read_folder_popula_referencias_desde_crudo(self):
        """read_folder extrae referencias del cuerpo crudo y las pone en RawEmail.referencias.

        El cuerpo de cotización real contiene el oficio DESPUÉS de un "De:" que el
        limpiador corta. El cuerpo crudo tiene la referencia, el cuerpo limpio no.
        """
        # Escenario real: el hilo anterior (mensaje citado) empieza con "De:"
        # y la "Referencia:" con el oficio aparece más abajo en ese hilo citado.
        body_crudo = (
            "Estimados, adjunto cotización según lo solicitado.\n"
            "\n"
            "De: jperez@inei.gob.pe\n"  # _limpiar_cuerpo corta aquí
            "Para: proveedor@sa.com\n"
            "Asunto: Solicitud de cotización\n"
            "\n"
            "Referencia: OFICIO N°267-2026-INEI/OTIN\n"  # esto queda DESPUÉS del corte
            "Por medio del presente se solicita cotización.\n"
        )
        item = _make_mail_item(body=body_crudo)
        folder = _make_folder_with_items([item])

        with patch("tools.ingesta.outlook_reader._get_target_folder", return_value=folder):
            with patch("tools.ingesta.outlook_reader._guardar_adjunto", return_value=None):
                resultado = read_folder(folder_keywords=["ejemplo"])

        assert len(resultado) == 1
        correo = resultado[0]
        # Las referencias deben contener el oficio (extraído del cuerpo crudo)
        assert "267-2026-INEI/OTIN" in correo.referencias
        # El cuerpo limpio fue cortado en "De:" y NO contiene el oficio
        assert "267-2026-INEI/OTIN" not in correo.body_clean
