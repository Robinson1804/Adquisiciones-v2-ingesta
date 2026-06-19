"""
MCP Server - Outlook Email
Herramientas para leer, enviar y organizar correos desde Outlook (Exchange on-premise)
"""
import pythoncom
try:
    pythoncom.CoInitialize()  # STA — correcto para Outlook COM
except Exception:
    pass

from mcp.server.fastmcp import FastMCP
from outlook_client import OutlookClient, OutlookConnectionError

mcp    = FastMCP("outlook-mcp")
client = OutlookClient()


def _safe(result):
    """Convierte OutlookConnectionError en mensaje legible para el LLM."""
    return result


# ─────────────────────────────────────────────
#  ESTADO / DIAGNÓSTICO
# ─────────────────────────────────────────────

@mcp.tool()
def check_connection() -> dict:
    """
    Verifica si la conexión con Outlook está activa y funcional.
    Úsalo si otra herramienta devuelve un error de conexión.

    Returns:
        {"connected": True/False, "version": "...", "account": "...", "message": "..."}
    """
    try:
        client._connect(force=True)
        version = client._app.Version
        account = ""
        try:
            account = client._namespace.CurrentUser.Name
        except Exception:
            account = "desconocido"
        return {
            "connected": True,
            "version":   version,
            "account":   account,
            "message":   "Outlook conectado correctamente",
        }
    except OutlookConnectionError as e:
        return {"connected": False, "message": str(e)}
    except Exception as e:
        return {"connected": False, "message": f"Error inesperado: {e}"}


# ─────────────────────────────────────────────
#  BUZONES / CUENTAS
# ─────────────────────────────────────────────

@mcp.tool()
def list_mailboxes() -> list:
    """
    Lista los buzones/stores disponibles en el perfil de Outlook.
    Usa esta herramienta para saber si Outlook ve un PST local y/o una cuenta Exchange.
    """
    return client.list_mailboxes()


# ─────────────────────────────────────────────
#  LEER CORREOS
# ─────────────────────────────────────────────

@mcp.tool()
def list_emails(
    folder: str = "Inbox",
    limit: int = 20,
    unread_only: bool = False,
    mailbox: str = "",
) -> list:
    """
    Lista los correos de una carpeta ordenados del más reciente al más antiguo.

    Args:
        folder: Nombre de la carpeta (Inbox, Sent, Drafts, Deleted, o nombre personalizado).
        limit: Número máximo de correos a devolver (por defecto 20).
        unread_only: Si es True, devuelve solo correos no leídos.
        mailbox: Nombre parcial, correo o índice del buzón/store. Ej: "prac-otin1@inei.gob.pe" o "GAGUIRRE".

    Returns:
        Lista de correos con entry_id, subject, sender, sender_email, received, unread, has_attachments, size_kb.
    """
    return client.list_emails(folder, limit, unread_only, mailbox)


@mcp.tool()
def read_email(entry_id: str) -> dict:
    """
    Lee el contenido completo de un correo y lo marca como leído.

    Args:
        entry_id: Identificador único del correo (obtenido de list_emails o search_emails).

    Returns:
        Diccionario con subject, sender, to, cc, bcc, received, body, attachments.
    """
    return client.read_email(entry_id)


@mcp.tool()
def search_emails(
    query: str,
    folder: str = "Inbox",
    limit: int = 20,
    mailbox: str = "",
) -> list:
    """
    Busca correos que contengan el texto indicado en asunto, remitente o cuerpo.

    Args:
        query: Texto a buscar (nombre, asunto, palabra clave, etc.).
        folder: Carpeta donde buscar (por defecto Inbox).
        limit: Número máximo de resultados.
        mailbox: Nombre parcial, correo o índice del buzón/store. Ej: "prac-otin1@inei.gob.pe".

    Returns:
        Lista de correos coincidentes con entry_id, subject, sender, sender_email, received, unread.
    """
    return client.search_emails(query, folder, limit, mailbox)


# ─────────────────────────────────────────────
#  ENVIAR / RESPONDER / REENVIAR
# ─────────────────────────────────────────────

@mcp.tool()
def send_email(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    bcc: str = "",
    attachments: list = None,
    from_account: str = "",
) -> dict:
    """
    Envía un correo nuevo desde tu cuenta de Outlook, con adjuntos opcionales.

    Args:
        to: Destinatario(s) separados por punto y coma (ej: "persona@inst.gob.pe").
        subject: Asunto del correo.
        body: Cuerpo del correo en texto plano.
        cc: Con copia (opcional), separados por punto y coma.
        bcc: Con copia oculta (opcional), separados por punto y coma.
        attachments: Lista de rutas completas de archivos a adjuntar.
                     Ejemplo: ["C:\\Documentos\\informe.pdf", "C:\\Datos\\tabla.xlsx"]
        from_account: Cuenta remitente a usar. Ej: "prac-otin1@inei.gob.pe".

    Returns:
        {"success": True/False, "message": "..."} o {"success": False, "error": "..."}.
    """
    return client.send_email(to, subject, body, cc, bcc, attachments, from_account)


@mcp.tool()
def reply_email(
    entry_id: str,
    body: str,
    reply_all: bool = False,
) -> dict:
    """
    Responde a un correo existente.

    Args:
        entry_id: Identificador único del correo a responder.
        body: Texto de la respuesta (se agrega antes del hilo original).
        reply_all: Si es True, responde a todos los destinatarios.

    Returns:
        {"success": True/False, "message": "..."}.
    """
    return client.reply_email(entry_id, body, reply_all)


@mcp.tool()
def forward_email(
    entry_id: str,
    to: str,
    body: str = "",
) -> dict:
    """
    Reenvía un correo a otra dirección.

    Args:
        entry_id: Identificador único del correo a reenviar.
        to: Dirección(es) de destino separadas por punto y coma.
        body: Mensaje adicional antes del correo reenviado (opcional).

    Returns:
        {"success": True/False, "message": "..."}.
    """
    return client.forward_email(entry_id, to, body)


# ─────────────────────────────────────────────
#  ORGANIZAR CORREOS
# ─────────────────────────────────────────────

@mcp.tool()
def move_email(entry_id: str, destination_folder: str, mailbox: str = "") -> dict:
    """
    Mueve un correo a otra carpeta del buzón.

    Args:
        entry_id: Identificador único del correo.
        destination_folder: Nombre exacto de la carpeta destino (usa list_folders para ver las disponibles).
        mailbox: Buzón donde buscar la carpeta destino.

    Returns:
        {"success": True/False, "message": "..."}.
    """
    return client.move_email(entry_id, destination_folder, mailbox)


@mcp.tool()
def mark_as_read(entry_id: str, read: bool = True) -> dict:
    """
    Marca un correo como leído o no leído.

    Args:
        entry_id: Identificador único del correo.
        read: True para marcar como leído, False para marcar como no leído.

    Returns:
        {"success": True/False, "message": "..."}.
    """
    return client.mark_as_read(entry_id, read)


@mcp.tool()
def delete_email(entry_id: str) -> dict:
    """
    Elimina un correo moviéndolo a la carpeta Elementos eliminados.

    Args:
        entry_id: Identificador único del correo a eliminar.

    Returns:
        {"success": True/False, "message": "..."}.
    """
    return client.delete_email(entry_id)


@mcp.tool()
def list_folders(mailbox: str = "") -> list:
    """
    Lista las carpetas disponibles en el buzón indicado.

    Args:
        mailbox: Nombre parcial, correo o índice del buzón/store. Ej: "prac-otin1@inei.gob.pe".
                 Si se omite, usa el buzón predeterminado de Outlook.

    Returns:
        Lista de carpetas con nombre y cantidad de elementos.
    """
    return client.list_folders(mailbox)


# ─────────────────────────────────────────────
#  ADJUNTOS
# ─────────────────────────────────────────────

@mcp.tool()
def read_attachment_content(
    entry_id: str,
    attachment_name: str = "",
) -> list:
    """
    Lee y devuelve el CONTENIDO de los adjuntos de un correo para que Claude los analice.
    Útil para entender documentos sin tener que descargarlos manualmente.

    Formatos soportados:
        - PDF (.pdf)
        - Word (.docx)
        - Excel (.xlsx, .xls)
        - Texto plano (.txt, .csv, .json, .xml, .md, .py, .html, etc.)

    Args:
        entry_id: Identificador único del correo (de list_emails o search_emails).
        attachment_name: Nombre o parte del nombre del adjunto a leer.
                         Si se omite, lee TODOS los adjuntos del correo.

    Returns:
        Lista de {"filename": "...", "size_kb": ..., "content": "texto extraído..."}.
    """
    return client.read_attachment_content(entry_id, attachment_name)


@mcp.tool()
def save_attachments(
    entry_id: str,
    destination_folder: str,
    attachment_name: str = "",
) -> dict:
    """
    Guarda los adjuntos de un correo en una carpeta específica del PC.

    Args:
        entry_id: Identificador único del correo.
        destination_folder: Ruta completa de la carpeta donde guardar.
                            Ejemplos: "C:\\Descargas\\Correos"
                                      "D:\\Documentos\\Informes 2026"
                            Si la carpeta no existe, se crea automáticamente.
        attachment_name: Nombre o parte del nombre del adjunto a guardar.
                         Si se omite, guarda TODOS los adjuntos del correo.

    Returns:
        {"success": True, "count": N, "saved": [{"filename": "...", "saved_to": "...", "size_kb": ...}]}
    """
    return client.save_attachments(entry_id, destination_folder, attachment_name)


# ─────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────

if __name__ == "__main__":
    mcp.run()
