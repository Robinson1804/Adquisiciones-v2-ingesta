import os
from typing import Optional
from exchangelib import (
    Account, BASIC, Build, Configuration, Credentials, DELEGATE,
    FailFast, FileAttachment, NTLM, Version,
)
from exchangelib.errors import UnauthorizedError

class EWSClient:
    def __init__(self, settings):
        self.settings = settings
        self.account: Optional[Account] = None

    def connect(self) -> Account:
        # Este Exchange (IIS 7.5 / Exchange 2010) autentica por EWS con
        # Basic + DOMINIO\usuario; NTLM y el usuario pelado dan 401 aunque
        # OWA (auth de formulario) sí los acepte. Probamos candidatos y nos
        # quedamos con el primero que autentique de verdad.
        version = Version(build=Build(14, 3, 123, 2))
        user = (self.settings.ews_username or '').strip()
        domain = os.getenv('EWS_DOMAIN', 'INEI').strip()
        user_dom = user if ('\\' in user or '@' in user or not domain) else f'{domain}\\{user}'
        candidates = []
        for uname in (user_dom, user):
            for auth in (BASIC, NTLM):
                if (auth, uname) not in candidates:
                    candidates.append((auth, uname))

        last_exc = None
        for auth, uname in candidates:
            try:
                credentials = Credentials(username=uname, password=self.settings.ews_password)
                config = Configuration(
                    server=self.settings.ews_server, credentials=credentials,
                    auth_type=auth, version=version, retry_policy=FailFast(),
                )
                account = Account(
                    primary_smtp_address=self.settings.ews_email, config=config,
                    autodiscover=False, access_type=DELEGATE,
                )
                _ = account.inbox.total_count  # fuerza la autenticación real
                self.account = account
                return self.account
            except UnauthorizedError as exc:
                last_exc = exc
                continue
        raise RuntimeError(f'No se pudo autenticar en EWS: {last_exc}')

    def folder(self, folder_name: str):
        if self.account is None:
            raise RuntimeError('Primero debes llamar connect()')
        name = (folder_name or 'inbox').lower().strip()
        folders = {
            'inbox':self.account.inbox,'bandeja de entrada':self.account.inbox,
            'drafts':self.account.drafts,'borradores':self.account.drafts,
            'sent':self.account.sent,'sent items':self.account.sent,'elementos enviados':self.account.sent,
            'trash':self.account.trash,'deleted':self.account.trash,'elementos eliminados':self.account.trash,
        }
        if name in folders: return folders[name]
        for f in self.account.root.walk():
            if f.name and f.name.lower() == name:
                return f
        raise ValueError(f'No encontré la carpeta: {folder_name}')

    def list_messages(self, folder_name='inbox', limit=10, unread_only=False, has_attachments=False, sender=None):
        folder = self.folder(folder_name)
        qs = folder.all().order_by('-datetime_received')
        if unread_only: qs = qs.filter(is_read=False)
        if has_attachments: qs = qs.filter(has_attachments=True)
        fetch_limit = max(limit,1) * (5 if sender else 1)
        messages = list(qs[:fetch_limit])
        if sender:
            sender_low = sender.lower()
            filtered = []
            for msg in messages:
                candidates = [str(msg.sender or ''), str(getattr(msg,'to_recipients','') or ''), str(getattr(msg,'cc_recipients','') or '')]
                if sender_low in ' '.join(candidates).lower():
                    filtered.append(msg)
                if len(filtered) >= limit: break
            return filtered
        return messages[:limit]

    def file_attachments(self, message):
        return [a for a in message.attachments if isinstance(a, FileAttachment)]
