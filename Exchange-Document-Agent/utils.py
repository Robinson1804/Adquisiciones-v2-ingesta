import re, hashlib
from pathlib import Path
from datetime import datetime

FOLDER_ALIASES = {
    'inbox':'Bandeja_de_entrada','bandeja de entrada':'Bandeja_de_entrada',
    'drafts':'Borradores','borradores':'Borradores',
    'sent':'Elementos_enviados','sent items':'Elementos_enviados','elementos enviados':'Elementos_enviados',
    'trash':'Elementos_eliminados','deleted':'Elementos_eliminados','elementos eliminados':'Elementos_eliminados',
}

def normalize_folder_name(folder_name: str) -> str:
    name = (folder_name or 'Bandeja de entrada').strip()
    return FOLDER_ALIASES.get(name.lower(), safe_part(name, 80))

def safe_part(text: str, max_len: int = 80) -> str:
    text = text or 'sin_dato'
    text = re.sub(r'[<>:"/\\|?*\x00-\x1F]+', '_', text)
    text = re.sub(r'\s+', ' ', text).strip()
    text = text.replace('@','_at_').replace('.','_').replace(' ','_')
    return text[:max_len] or 'sin_dato'

def safe_filename(filename: str, max_len: int = 180) -> str:
    filename = filename or 'archivo_sin_nombre'
    p = Path(filename)
    suffix = p.suffix
    stem = filename[:-len(suffix)] if suffix else filename
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1F]+', '_', stem)
    stem = re.sub(r'\s+', ' ', stem).strip()
    stem = stem[: max_len - len(suffix)] or 'archivo'
    suffix = re.sub(r'[^A-Za-z0-9.]+', '', suffix)[:30]
    return f'{stem}{suffix}'

def short_hash(text: str, length: int = 8) -> str:
    return hashlib.sha1((text or '').encode('utf-8', errors='ignore')).hexdigest()[:length]

def msg_datetime_str(message) -> str:
    dt = getattr(message, 'datetime_received', None) or getattr(message, 'datetime_sent', None)
    if not dt: return datetime.now().strftime('%Y%m%d_%H%M')
    try: return dt.strftime('%Y%m%d_%H%M')
    except Exception: return datetime.now().strftime('%Y%m%d_%H%M')

def sender_email(message) -> str:
    sender = getattr(message, 'sender', None)
    if not sender: return 'sin_remitente'
    return getattr(sender, 'email_address', None) or str(sender)

def recipient_hint(message) -> str:
    try:
        tos = getattr(message, 'to_recipients', None) or []
        if tos:
            return getattr(tos[0], 'email_address', None) or str(tos[0])
    except Exception:
        pass
    return sender_email(message)

def actor_for_folder(message, folder_name: str) -> str:
    low = (folder_name or '').lower()
    if 'enviado' in low or low in ['sent','sent items']:
        return recipient_hint(message)
    return sender_email(message)

def body_preview(message, max_len=1500) -> str:
    for attr in ['text_body','body']:
        try:
            value = getattr(message, attr, None)
            if value:
                text = re.sub(r'\s+', ' ', str(value)).strip()
                return text[:max_len]
        except Exception:
            pass
    return ''
