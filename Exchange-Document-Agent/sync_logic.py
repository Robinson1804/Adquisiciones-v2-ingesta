from pathlib import Path
from typing import Optional, Dict, Any
from case_manager import CaseManager
from storage.database import AgentDB

def sync_messages(client, settings, folder: str, limit: int, sender: Optional[str]=None, unread_only: bool=False) -> Dict[str,Any]:
    cm = CaseManager(settings.cases_dir)
    db = AgentDB(settings.db_path)
    messages = client.list_messages(folder_name=folder, limit=limit, unread_only=unread_only, has_attachments=True, sender=sender)
    summary = {'folder':folder, 'sender_filter':sender or '', 'unread_only':unread_only, 'messages_found':len(messages), 'cases':[], 'attachments_saved_or_verified':0}
    for msg in messages:
        attachments = client.file_attachments(msg)
        metadata = cm.create_case(message=msg, source_folder=folder, attachment_names=[a.name for a in attachments])
        db.upsert_case(metadata)
        case_dir = Path(metadata['local_case_dir'])
        case_info = {'case_id':metadata['case_id'], 'source_folder':metadata['source_folder'], 'normalized_folder':metadata['normalized_folder'], 'subject':metadata['subject'], 'sender':metadata['sender'], 'local_case_dir':metadata['local_case_dir'], 'attachments':[]}
        for att in attachments:
            saved = cm.save_attachment(case_dir, att)
            size = saved.stat().st_size if saved.exists() else 0
            db.add_attachment(metadata['case_id'], saved.name, str(saved), size)
            case_info['attachments'].append(str(saved))
            summary['attachments_saved_or_verified'] += 1
        summary['cases'].append(case_info)
    return summary
