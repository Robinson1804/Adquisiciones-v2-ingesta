"""
Outlook COM Automation Client
Conecta con Outlook (Exchange on-premise) con reconexión automática.
Soporta: Outlook abierto, cerrado, o reiniciado mientras el MCP corre.
"""
import os
import re
import tempfile
import win32com.client
import pythoncom
import pywintypes

# Constantes de carpetas Outlook
FOLDER_INBOX    = 6
FOLDER_SENT     = 5
FOLDER_DELETED  = 3
FOLDER_OUTBOX   = 4
FOLDER_DRAFTS   = 23
MAIL_ITEM_CLASS = 43  # olMailItem

FOLDER_ALIASES = {
    "inbox":              FOLDER_INBOX,
    "bandeja":            FOLDER_INBOX,
    "bandeja de entrada": FOLDER_INBOX,
    "sent":               FOLDER_SENT,
    "enviados":           FOLDER_SENT,
    "elementos enviados": FOLDER_SENT,
    "deleted":            FOLDER_DELETED,
    "eliminados":         FOLDER_DELETED,
    "elementos eliminados": FOLDER_DELETED,
    "outbox":             FOLDER_OUTBOX,
    "salida":             FOLDER_OUTBOX,
    "bandeja de salida":  FOLDER_OUTBOX,
    "drafts":             FOLDER_DRAFTS,
    "borradores":         FOLDER_DRAFTS,
}

# Tipos de archivo soportados para lectura de contenido
READABLE_EXTENSIONS = {
    "texto":  [".txt", ".md", ".py", ".js", ".ts", ".json", ".xml",
               ".html", ".htm", ".css", ".csv", ".ini", ".cfg", ".log"],
    "word":   [".docx", ".doc"],
    "excel":  [".xlsx", ".xls"],
    "pdf":    [".pdf"],
}


class OutlookConnectionError(Exception):
    pass


class OutlookClient:
    def __init__(self):
        self._app = None
        self._namespace = None

    # ─────────────────────────────────────────────
    #  CONEXIÓN Y RECONEXIÓN
    # ─────────────────────────────────────────────

    def _is_alive(self) -> bool:
        if self._app is None:
            return False
        try:
            _ = self._app.Version
            return True
        except Exception:
            return False

    def _connect(self, force: bool = False) -> None:
        if force:
            self._app = None
            self._namespace = None

        if self._is_alive():
            return

        self._app = None
        self._namespace = None

        # Outlook es STA (Single-Threaded Apartment) — NUNCA usar MULTITHREADED
        try:
            pythoncom.CoInitialize()  # equivale a COINIT_APARTMENTTHREADED
        except pywintypes.com_error:
            pass

        try:
            self._app = win32com.client.Dispatch("Outlook.Application")
        except pywintypes.com_error as e:
            raise OutlookConnectionError(
                f"No se pudo conectar con Outlook: {e}. "
                "Verifique que Outlook esté instalado y abierto."
            ) from e

        try:
            self._namespace = self._app.GetNamespace("MAPI")
            self._namespace.Logon(ShowDialog=False, NewSession=False)
        except pywintypes.com_error:
            try:
                self._namespace = self._app.GetNamespace("MAPI")
            except pywintypes.com_error as e:
                self._app = None
                raise OutlookConnectionError(
                    f"Outlook encontrado pero sin sesión MAPI: {e}. "
                    "Inicie sesión en Outlook."
                ) from e

    def _execute(self, func, *args, **kwargs):
        try:
            self._connect()
            return func(*args, **kwargs)
        except OutlookConnectionError:
            raise
        except pywintypes.com_error:
            try:
                self._connect(force=True)
                return func(*args, **kwargs)
            except pywintypes.com_error as e:
                return {"error": f"Error de conexión con Outlook: {e}. Abra Outlook e intente de nuevo."}
        except Exception as e:
            return {"error": str(e)}

    # ─────────────────────────────────────────────
    #  CARPETAS
    # ─────────────────────────────────────────────

    def list_mailboxes(self) -> list:
        """Lista los buzones/stores disponibles en el perfil de Outlook."""
        def _do():
            mailboxes = []
            for i in range(1, self._namespace.Stores.Count + 1):
                try:
                    store = self._namespace.Stores.Item(i)
                    file_path = ""
                    try:
                        file_path = store.FilePath or ""
                    except Exception:
                        pass
                    mailboxes.append({
                        "index": i,
                        "name": store.DisplayName,
                        "file_path": file_path,
                        "is_pst": file_path.lower().endswith(".pst") if file_path else False,
                    })
                except Exception:
                    pass
            return mailboxes
        return self._execute(_do)

    def _find_store(self, mailbox: str = ""):
        """Busca un store/buzón por nombre parcial o índice. Si mailbox está vacío, usa el predeterminado."""
        self._connect()
        mailbox = str(mailbox or "").strip()
        if not mailbox:
            return None

        # Permite usar mailbox="1", "2", etc.
        if mailbox.isdigit():
            idx = int(mailbox)
            if 1 <= idx <= self._namespace.Stores.Count:
                return self._namespace.Stores.Item(idx)

        target = mailbox.lower()
        for i in range(1, self._namespace.Stores.Count + 1):
            store = self._namespace.Stores.Item(i)
            name = (store.DisplayName or "").lower()
            file_path = ""
            try:
                file_path = (store.FilePath or "").lower()
            except Exception:
                pass
            if target in name or target in file_path:
                return store
        return None

    def get_folder(self, folder_name: str = "Inbox", mailbox: str = ""):
        self._connect()
        name_lower = folder_name.lower().strip()
        store = self._find_store(mailbox) if mailbox else None

        # Carpetas especiales: Inbox, Sent, Deleted, etc.
        if name_lower in FOLDER_ALIASES:
            if store is not None:
                return store.GetDefaultFolder(FOLDER_ALIASES[name_lower])
            return self._namespace.GetDefaultFolder(FOLDER_ALIASES[name_lower])

        # Si se indicó buzón, buscar dentro de ese store.
        root = store.GetRootFolder() if store is not None else self._namespace.GetDefaultFolder(FOLDER_INBOX).Parent
        for i in range(1, root.Folders.Count + 1):
            f = root.Folders.Item(i)
            if f.Name.lower() == name_lower:
                return f
        return None

    def list_folders(self, mailbox: str = "") -> list:
        def _do():
            store = self._find_store(mailbox) if mailbox else None
            root = store.GetRootFolder() if store is not None else self._namespace.GetDefaultFolder(FOLDER_INBOX).Parent
            folders = []
            for i in range(1, root.Folders.Count + 1):
                try:
                    f = root.Folders.Item(i)
                    folders.append({"name": f.Name, "total_items": f.Items.Count})
                except Exception:
                    pass
            return folders
        return self._execute(_do)

    # ─────────────────────────────────────────────
    #  LEER CORREOS
    # ─────────────────────────────────────────────

    def list_emails(self, folder_name="Inbox", limit=20, unread_only=False, mailbox: str = "") -> list:
        def _do():
            folder = self.get_folder(folder_name, mailbox)
            if folder is None:
                return [{"error": f"Carpeta '{folder_name}' no encontrada."}]
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
            results = []
            for i in range(1, items.Count + 1):
                if len(results) >= limit:
                    break
                try:
                    item = items.Item(i)
                    if item.Class != MAIL_ITEM_CLASS:
                        continue
                    if unread_only and not item.UnRead:
                        continue
                    results.append({
                        "entry_id":        item.EntryID,
                        "subject":         item.Subject or "(sin asunto)",
                        "sender":          item.SenderName,
                        "sender_email":    item.SenderEmailAddress,
                        "received":        str(item.ReceivedTime),
                        "unread":          item.UnRead,
                        "has_attachments": item.Attachments.Count > 0,
                        "attachments":     [item.Attachments.Item(j).FileName
                                            for j in range(1, item.Attachments.Count + 1)],
                        "size_kb":         round(item.Size / 1024, 1),
                    })
                except Exception:
                    continue
            return results
        return self._execute(_do)

    def read_email(self, entry_id: str) -> dict:
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            attachments = [
                {"name": item.Attachments.Item(i).FileName,
                 "size_kb": round(item.Attachments.Item(i).Size / 1024, 1)}
                for i in range(1, item.Attachments.Count + 1)
            ]
            if item.UnRead:
                item.UnRead = False
                item.Save()
            return {
                "entry_id":     item.EntryID,
                "subject":      item.Subject or "(sin asunto)",
                "sender":       item.SenderName,
                "sender_email": item.SenderEmailAddress,
                "to":           item.To,
                "cc":           item.CC,
                "received":     str(item.ReceivedTime),
                "body":         item.Body,
                "attachments":  attachments,
            }
        return self._execute(_do)

    def search_emails(self, query: str, folder_name="Inbox", limit=20, mailbox: str = "") -> list:
        def _do():
            folder = self.get_folder(folder_name, mailbox)
            if folder is None:
                return [{"error": f"Carpeta '{folder_name}' no encontrada."}]
            q = query.lower()
            items = folder.Items
            items.Sort("[ReceivedTime]", True)
            results = []
            for i in range(1, items.Count + 1):
                if len(results) >= limit:
                    break
                try:
                    item = items.Item(i)
                    if item.Class != MAIL_ITEM_CLASS:
                        continue
                    if (q in (item.Subject or "").lower()
                            or q in (item.SenderName or "").lower()
                            or q in (item.SenderEmailAddress or "").lower()
                            or q in (item.Body or "").lower()):
                        results.append({
                            "entry_id":        item.EntryID,
                            "subject":         item.Subject or "(sin asunto)",
                            "sender":          item.SenderName,
                            "sender_email":    item.SenderEmailAddress,
                            "received":        str(item.ReceivedTime),
                            "unread":          item.UnRead,
                            "has_attachments": item.Attachments.Count > 0,
                        })
                except Exception:
                    continue
            return results
        return self._execute(_do)

    # ─────────────────────────────────────────────
    #  HELPERS DE FIRMA / HTML
    # ─────────────────────────────────────────────

    @staticmethod
    def _text_to_html(text: str) -> str:
        """Convierte texto plano a HTML seguro."""
        text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        text = text.replace("\n", "<br>")
        return f'<p style="font-family:Calibri,sans-serif;font-size:11pt;margin:0;">{text}</p>'

    @staticmethod
    def _prepend_to_html_body(html_body: str, content_html: str) -> str:
        """Inserta content_html justo después del tag <body>."""
        match = re.search(r'(<body[^>]*>)', html_body, re.IGNORECASE)
        if match:
            pos = match.end()
            return html_body[:pos] + content_html + html_body[pos:]
        return content_html + html_body

    @staticmethod
    def _load_signature_html(signature_name: str = "2026") -> str:
        """
        Lee una firma de Outlook desde disco y devuelve su HTML completo.
        Convierte las rutas relativas de imágenes a rutas absolutas para
        que Outlook las incruste correctamente al enviar.

        Args:
            signature_name: Parte del nombre de la firma a usar.
                            Si está vacío, usa la más reciente.
        """
        sig_dir = os.path.join(
            os.environ.get("APPDATA", ""),
            "Microsoft", "Signatures"
        )
        if not os.path.isdir(sig_dir):
            return ""

        htm_files = [
            f for f in os.listdir(sig_dir)
            if f.lower().endswith(".htm")
            and os.path.isfile(os.path.join(sig_dir, f))
        ]
        if not htm_files:
            return ""

        # Filtrar por nombre si se especificó
        if signature_name:
            matched = [f for f in htm_files
                       if signature_name.lower() in f.lower()]
            if matched:
                htm_files = matched

        # Ordenar por fecha de modificación (más reciente primero)
        htm_files.sort(
            key=lambda f: os.path.getmtime(os.path.join(sig_dir, f)),
            reverse=True,
        )

        sig_path = os.path.join(sig_dir, htm_files[0])

        try:
            with open(sig_path, "r", encoding="utf-8", errors="replace") as f:
                sig_html = f.read()

            # Convertir rutas relativas de imágenes a rutas absolutas
            # Outlook usa <img src="NombreFirma_archivos/imagen.png">
            sig_folder = os.path.splitext(sig_path)[0] + "_archivos"
            abs_folder  = sig_folder.replace("\\", "/")

            def _fix_img_src(match):
                prefix = match.group(1)   # src=" o src='
                src    = match.group(2)   # ruta relativa
                quote  = match.group(3)   # cierre " o '
                if src.startswith("http") or src.startswith("cid:") or os.path.isabs(src):
                    return f"{prefix}{src}{quote}"
                abs_path = f"file:///{abs_folder}/{src.split('/')[-1]}"
                return f"{prefix}{abs_path}{quote}"

            sig_html = re.sub(
                r'(src=["\'])([^"\']+)(["\'])',
                _fix_img_src,
                sig_html,
                flags=re.IGNORECASE,
            )

            return sig_html

        except Exception:
            return ""

    def _build_html_with_signature(self, body: str, signature_name: str = "2026") -> str:
        """
        Construye el HTML del correo: cuerpo del mensaje + firma completa.
        Lee la firma desde disco sin necesitar GetInspector.
        """
        body_html = self._text_to_html(body)
        sig_html  = self._load_signature_html(signature_name)

        if sig_html:
            # Insertar nuestro cuerpo dentro del <body> de la firma
            return self._prepend_to_html_body(sig_html, body_html + "<br>")
        else:
            # Sin firma: HTML mínimo
            return (
                "<html><body>"
                f'<p style="font-family:Calibri,sans-serif;font-size:11pt;">'
                f"{body_html}</p>"
                "</body></html>"
            )

    # ─────────────────────────────────────────────
    #  ADJUNTOS — LEER CONTENIDO
    # ─────────────────────────────────────────────

    def _extract_text(self, file_path: str, filename: str) -> str:
        """Extrae el texto de un archivo según su extensión."""
        ext = os.path.splitext(filename)[1].lower()

        # Archivos de texto plano
        if ext in READABLE_EXTENSIONS["texto"]:
            with open(file_path, "r", encoding="utf-8", errors="replace") as f:
                return f.read()

        # PDF
        if ext == ".pdf":
            try:
                import pdfplumber
                pages = []
                with pdfplumber.open(file_path) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text()
                        if text:
                            pages.append(text)
                return "\n\n".join(pages) if pages else "(PDF sin texto extraíble)"
            except Exception as e:
                return f"(Error al leer PDF: {e})"

        # Word .docx
        if ext == ".docx":
            try:
                from docx import Document
                doc = Document(file_path)
                paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
                # También tablas
                for table in doc.tables:
                    for row in table.rows:
                        row_text = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                        if row_text:
                            paragraphs.append(row_text)
                return "\n".join(paragraphs)
            except Exception as e:
                return f"(Error al leer Word: {e})"

        # Excel .xlsx
        if ext in [".xlsx", ".xls"]:
            try:
                import openpyxl
                wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
                result = []
                for sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    result.append(f"=== Hoja: {sheet_name} ===")
                    for row in ws.iter_rows(values_only=True):
                        row_str = "\t".join(str(c) if c is not None else "" for c in row)
                        if row_str.strip():
                            result.append(row_str)
                return "\n".join(result)
            except Exception as e:
                return f"(Error al leer Excel: {e})"

        return f"(Tipo '{ext}' no soportado para lectura de contenido)"

    def read_attachment_content(
        self,
        entry_id: str,
        attachment_name: str = "",
    ) -> list:
        """
        Extrae y devuelve el contenido de texto de los adjuntos de un correo.
        Soporta: PDF, Word (.docx), Excel (.xlsx), TXT, CSV, JSON, XML y más.
        """
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            if item.Attachments.Count == 0:
                return [{"error": "Este correo no tiene adjuntos"}]

            tmp_dir = tempfile.mkdtemp(prefix="mcp_outlook_")
            results = []

            for i in range(1, item.Attachments.Count + 1):
                att = item.Attachments.Item(i)
                fname = att.FileName

                # Filtrar por nombre si se especificó
                if attachment_name and attachment_name.lower() not in fname.lower():
                    continue

                ext = os.path.splitext(fname)[1].lower()
                all_exts = [e for exts in READABLE_EXTENSIONS.values() for e in exts]
                if ext not in all_exts:
                    results.append({
                        "filename": fname,
                        "size_kb":  round(att.Size / 1024, 1),
                        "content":  f"(Tipo '{ext}' no soportado para lectura. Usa save_attachments para descargarlo.)",
                    })
                    continue

                # Guardar en carpeta temporal y leer
                tmp_path = os.path.join(tmp_dir, fname)
                att.SaveAsFile(tmp_path)
                content = self._extract_text(tmp_path, fname)

                results.append({
                    "filename":  fname,
                    "size_kb":   round(att.Size / 1024, 1),
                    "content":   content,
                })

                # Limpiar temp
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass

            if not results:
                name_msg = f" '{attachment_name}'" if attachment_name else ""
                return [{"error": f"No se encontró el adjunto{name_msg}"}]

            return results

        return self._execute(_do)

    def save_attachments(
        self,
        entry_id: str,
        destination_folder: str,
        attachment_name: str = "",
    ) -> dict:
        """
        Guarda los adjuntos de un correo en una carpeta del PC.
        Si se especifica attachment_name, guarda solo ese archivo.
        """
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            if item.Attachments.Count == 0:
                return {"success": False, "error": "Este correo no tiene adjuntos"}

            # Crear carpeta destino si no existe
            os.makedirs(destination_folder, exist_ok=True)

            saved = []
            skipped = []

            for i in range(1, item.Attachments.Count + 1):
                att = item.Attachments.Item(i)
                fname = att.FileName

                # Filtrar por nombre si se especificó
                if attachment_name and attachment_name.lower() not in fname.lower():
                    continue

                dest_path = os.path.join(destination_folder, fname)

                # Si ya existe, agregar sufijo para no sobreescribir
                if os.path.exists(dest_path):
                    base, ext = os.path.splitext(fname)
                    counter = 1
                    while os.path.exists(dest_path):
                        dest_path = os.path.join(destination_folder, f"{base}_{counter}{ext}")
                        counter += 1

                att.SaveAsFile(dest_path)
                saved.append({
                    "filename":  fname,
                    "saved_to":  dest_path,
                    "size_kb":   round(att.Size / 1024, 1),
                })

            if not saved:
                name_msg = f" '{attachment_name}'" if attachment_name else ""
                return {"success": False, "error": f"No se encontró el adjunto{name_msg}"}

            return {
                "success":    True,
                "saved":      saved,
                "count":      len(saved),
                "folder":     destination_folder,
                "message":    f"{len(saved)} adjunto(s) guardado(s) en '{destination_folder}'",
            }

        return self._execute(_do)

    # ─────────────────────────────────────────────
    #  ENVIAR / RESPONDER / REENVIAR
    # ─────────────────────────────────────────────

    def send_email(
        self,
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        attachments: list = None,
        from_account: str = "",
    ) -> dict:
        """Envía un correo nuevo con la firma de Outlook y adjuntos opcionales."""
        def _do():
            mail         = self._app.CreateItem(0)
            mail.To      = to
            mail.Subject = subject
            if cc:
                mail.CC = cc
            if bcc:
                mail.BCC = bcc

            # Construir HTML con firma leída desde disco (sin GetInspector)
            mail.HTMLBody = self._build_html_with_signature(body)


            # Enviar usando una cuenta específica si se indicó.
            if from_account:
                target = from_account.lower().strip()
                selected_account = None
                for i in range(1, self._namespace.Accounts.Count + 1):
                    acc = self._namespace.Accounts.Item(i)
                    name = (getattr(acc, "DisplayName", "") or "").lower()
                    smtp = (getattr(acc, "SmtpAddress", "") or "").lower()
                    if target in name or target in smtp:
                        selected_account = acc
                        break
                if selected_account is None:
                    return {"success": False, "error": f"No se encontró la cuenta de envío: {from_account}"}
                mail.SendUsingAccount = selected_account

            # Adjuntar archivos
            att_names = []
            if attachments:
                for filepath in attachments:
                    if not os.path.exists(filepath):
                        return {"success": False, "error": f"Archivo no encontrado: {filepath}"}
                    mail.Attachments.Add(os.path.abspath(filepath))
                    att_names.append(os.path.basename(filepath))

            mail.Send()

            msg = f"Correo enviado a {to}"
            if att_names:
                msg += f" con {len(att_names)} adjunto(s): {', '.join(att_names)}"
            return {"success": True, "message": msg}

        return self._execute(_do)

    def reply_email(self, entry_id: str, body: str, reply_all: bool = False) -> dict:
        """Responde a un correo preservando el hilo original."""
        def _do():
            item  = self._namespace.GetItemFromID(entry_id)
            reply = item.ReplyAll() if reply_all else item.Reply()

            # reply.HTMLBody ya trae firma + hilo — preponer texto del usuario
            body_html    = self._text_to_html(body)
            sig_html     = self._load_signature_html()
            # Combinar: texto → firma → hilo original
            reply.HTMLBody = self._prepend_to_html_body(
                reply.HTMLBody,
                body_html + "<br>" + sig_html + "<br>",
            )
            reply.Send()
            return {"success": True, "message": "Respuesta a todos enviada" if reply_all else "Respuesta enviada"}

        return self._execute(_do)

    def forward_email(self, entry_id: str, to: str, body: str = "") -> dict:
        """Reenvía un correo preservando el mensaje original."""
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            fwd  = item.Forward()
            fwd.To = to

            if body:
                body_html = self._text_to_html(body)
                sig_html  = self._load_signature_html()
                fwd.HTMLBody = self._prepend_to_html_body(
                    fwd.HTMLBody,
                    body_html + "<br>" + sig_html + "<br>",
                )
            fwd.Send()
            return {"success": True, "message": f"Correo reenviado a {to}"}

        return self._execute(_do)

    # ─────────────────────────────────────────────
    #  ORGANIZAR
    # ─────────────────────────────────────────────

    def move_email(self, entry_id: str, destination_folder: str, mailbox: str = "") -> dict:
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            dest = self.get_folder(destination_folder, mailbox)
            if dest is None:
                return {"success": False, "error": f"Carpeta '{destination_folder}' no encontrada."}
            item.Move(dest)
            return {"success": True, "message": f"Correo movido a '{destination_folder}'"}
        return self._execute(_do)

    def mark_as_read(self, entry_id: str, read: bool = True) -> dict:
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            item.UnRead = not read
            item.Save()
            return {"success": True, "message": f"Marcado como {'leído' if read else 'no leído'}"}
        return self._execute(_do)

    def delete_email(self, entry_id: str) -> dict:
        def _do():
            item = self._namespace.GetItemFromID(entry_id)
            item.Delete()
            return {"success": True, "message": "Correo movido a Elementos eliminados"}
        return self._execute(_do)
