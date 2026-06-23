import json
from pathlib import Path
from datetime import datetime
from typing import Dict, Any, List
from utils import safe_part, safe_filename, short_hash, msg_datetime_str, sender_email, actor_for_folder, body_preview, normalize_folder_name

class CaseManager:
    def __init__(self, cases_dir: Path):
        self.cases_dir = Path(cases_dir)
        self.cases_dir.mkdir(parents=True, exist_ok=True)

    def message_key(self, message, source_folder: str) -> str:
        raw = '|'.join([getattr(message,'id','') or '', source_folder or '', message.subject or '', str(getattr(message,'datetime_received','') or ''), sender_email(message)])
        return short_hash(raw, 24)

    def build_case_id(self, message, source_folder: str) -> str:
        return f"{msg_datetime_str(message)}_{safe_part(message.subject or 'sin_asunto',60)}_{self.message_key(message, source_folder)[:8]}"

    def case_path_for_message(self, message, source_folder: str) -> Path:
        return self.cases_dir / normalize_folder_name(source_folder) / safe_part(actor_for_folder(message, source_folder),80) / self.build_case_id(message, source_folder)

    def create_case(self, message, source_folder: str, attachment_names: List[str]) -> Dict[str, Any]:
        case_dir = self.case_path_for_message(message, source_folder)
        attachments_dir = case_dir / 'adjuntos'
        attachments_dir.mkdir(parents=True, exist_ok=True)
        now = datetime.now().isoformat(timespec='seconds')
        metadata = {
            'case_id': case_dir.name,
            'message_key': self.message_key(message, source_folder),
            'source_folder': source_folder,
            'normalized_folder': normalize_folder_name(source_folder),
            'subject': message.subject or '(sin asunto)',
            'sender': sender_email(message),
            'actor_folder': actor_for_folder(message, source_folder),
            'received': str(getattr(message,'datetime_received','') or ''),
            'sent': str(getattr(message,'datetime_sent','') or ''),
            'message_id': getattr(message,'id','') or '',
            'has_attachments': bool(getattr(message,'has_attachments',False)),
            'attachment_names': attachment_names,
            'body_preview': body_preview(message),
            'local_case_dir': str(case_dir),
            'local_attachments_dir': str(attachments_dir),
            'updated_at': now,
        }
        meta_path = case_dir / 'metadata.json'
        if meta_path.exists():
            try:
                metadata['created_at'] = json.loads(meta_path.read_text(encoding='utf-8')).get('created_at', now)
            except Exception:
                metadata['created_at'] = now
        else:
            metadata['created_at'] = now
        meta_path.write_text(json.dumps(metadata, ensure_ascii=False, indent=2), encoding='utf-8')
        return metadata

    def save_attachment(self, case_dir: Path, attachment) -> Path:
        attachments_dir = case_dir / 'adjuntos'
        attachments_dir.mkdir(parents=True, exist_ok=True)
        path = attachments_dir / safe_filename(attachment.name, 180)
        if path.exists(): return path
        with open(path, 'wb') as f:
            f.write(attachment.content)
        return path

    def list_cases(self, limit:int=50, folder:str='', sender:str='', pending_only:bool=False) -> List[Dict[str,Any]]:
        items=[]
        folder_norm = normalize_folder_name(folder).lower() if folder else ''
        sender_low = sender.lower().strip() if sender else ''
        for meta_path in self.cases_dir.rglob('metadata.json'):
            try:
                data = json.loads(meta_path.read_text(encoding='utf-8'))
                data['_metadata_path'] = str(meta_path)
            except Exception:
                continue
            if folder_norm and data.get('normalized_folder','').lower() != folder_norm: continue
            if sender_low:
                haystack = ' '.join([data.get('sender',''), data.get('actor_folder',''), data.get('subject','')]).lower()
                if sender_low not in haystack: continue
            if pending_only and (Path(data.get('local_case_dir','')) / 'clasificacion.json').exists(): continue
            items.append(data)
        items.sort(key=lambda x: x.get('updated_at', x.get('created_at','')), reverse=True)
        return items[:limit]

    def get_case(self, case_id: str) -> Dict[str,Any]:
        for meta_path in self.cases_dir.rglob('metadata.json'):
            if meta_path.parent.name == case_id:
                data = json.loads(meta_path.read_text(encoding='utf-8'))
                data['_metadata_path'] = str(meta_path)
                return data
        raise FileNotFoundError(f'No encontré case_id: {case_id}')

    def list_attachments(self, case_id: str) -> List[Dict[str,Any]]:
        case = self.get_case(case_id)
        adir = Path(case['local_attachments_dir'])
        result=[]
        for p in adir.glob('*'):
            if p.is_file():
                result.append({'filename':p.name,'path':str(p),'extension':p.suffix.lower(),'size_bytes':p.stat().st_size})
        return result

    def save_classification(self, case_id: str, classification: Dict[str,Any]) -> Path:
        case = self.get_case(case_id)
        path = Path(case['local_case_dir']) / 'clasificacion.json'
        classification = dict(classification)
        classification['case_id'] = case_id
        classification['saved_at'] = datetime.now().isoformat(timespec='seconds')
        path.write_text(json.dumps(classification, ensure_ascii=False, indent=2), encoding='utf-8')
        return path

    def get_classification(self, case_id: str) -> Dict[str,Any]:
        case = self.get_case(case_id)
        path = Path(case['local_case_dir']) / 'clasificacion.json'
        if not path.exists(): return {'exists':False,'case_id':case_id}
        data = json.loads(path.read_text(encoding='utf-8'))
        data['exists'] = True
        return data
