import argparse, time
from config import load_settings
from mail_client.ews_client import EWSClient
from case_manager import CaseManager
from sync_logic import sync_messages

def connect():
    settings = load_settings()
    client = EWSClient(settings)
    account = client.connect()
    return settings, client, account

def cmd_test(args):
    settings, client, account = connect()
    print(f'Conectado correctamente a: {account.primary_smtp_address}')
    print(f'Bandeja de entrada: {account.inbox.total_count} elementos')

def cmd_list(args):
    settings, client, account = connect()
    messages = client.list_messages(folder_name=args.folder, limit=args.limit, unread_only=args.unread_only, has_attachments=args.has_attachments, sender=args.sender)
    if not messages:
        print('No se encontraron correos con esos filtros.')
        return
    for i,msg in enumerate(messages,1):
        print(f"\n[{i}] {msg.subject or '(sin asunto)'}")
        print(f'    De: {msg.sender}')
        print(f'    Fecha: {msg.datetime_received}')
        print(f"    Adjuntos: {'Sí' if msg.has_attachments else 'No'}")
        print(f"    Leído: {'No' if msg.is_read is False else 'Sí'}")

def cmd_sync(args):
    settings, client, account = connect()
    folder = args.folder or settings.default_sync_folder
    limit = args.limit or settings.default_sync_limit
    sender = args.sender if args.sender is not None else (settings.default_sync_sender or None)
    summary = sync_messages(client, settings, folder=folder, limit=limit, sender=sender, unread_only=args.unread_only)
    print(f"Carpeta: {summary['folder']}")
    print(f"Filtro remitente: {summary['sender_filter'] or '(ninguno)'}")
    print(f"Correos con adjuntos encontrados: {summary['messages_found']}")
    print(f"Adjuntos guardados/revisados: {summary['attachments_saved_or_verified']}")
    for c in summary['cases']:
        print(f"\nCaso: {c['case_id']}")
        print(f"Asunto: {c['subject']}")
        print(f"Remitente: {c['sender']}")
        print(f"Carpeta local: {c['local_case_dir']}")
        for a in c['attachments']:
            print(f'  - {a}')
    print('\nSincronización terminada.')

def cmd_watch(args):
    print('Modo automático iniciado. Presiona Ctrl+C para detener.')
    while True:
        try:
            settings, client, account = connect()
            folder = args.folder or settings.default_sync_folder
            limit = args.limit or settings.default_sync_limit
            sender = args.sender if args.sender is not None else (settings.default_sync_sender or None)
            summary = sync_messages(client, settings, folder=folder, limit=limit, sender=sender, unread_only=args.unread_only)
            print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] Sync OK | Carpeta: {summary['folder']} | Correos: {summary['messages_found']} | Adjuntos: {summary['attachments_saved_or_verified']}")
        except KeyboardInterrupt:
            print('\nModo automático detenido.')
            break
        except Exception as e:
            print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] Error en sync: {e}")
        time.sleep(args.interval)

def cmd_cases(args):
    settings = load_settings(require_password=False)
    cm = CaseManager(settings.cases_dir)
    cases = cm.list_cases(limit=args.limit, folder=args.folder or '', sender=args.sender or '', pending_only=args.pending_only)
    if not cases:
        print('No hay casos con esos filtros.')
        return
    for i,c in enumerate(cases,1):
        print(f"\n[{i}] {c['case_id']}")
        print(f"    Carpeta: {c.get('source_folder')}")
        print(f"    Asunto: {c.get('subject')}")
        print(f"    Remitente: {c.get('sender')}")
        print(f"    Fecha: {c.get('received')}")
        print(f"    Adjuntos: {len(c.get('attachment_names', []))}")

def cmd_case(args):
    settings = load_settings(require_password=False)
    cm = CaseManager(settings.cases_dir)
    case = cm.get_case(args.case_id)
    print(f"Case ID: {case['case_id']}")
    print(f"Carpeta origen: {case.get('source_folder')}")
    print(f"Asunto: {case.get('subject')}")
    print(f"Remitente: {case.get('sender')}")
    print(f"Fecha: {case.get('received')}")
    print(f"Carpeta local: {case.get('local_case_dir')}")
    print('\nAdjuntos:')
    for att in cm.list_attachments(args.case_id):
        print(f"- {att['filename']} ({att['extension']}, {att['size_bytes']} bytes)")

def build_parser():
    parser = argparse.ArgumentParser(description='Exchange Document Agent')
    sub = parser.add_subparsers(dest='command', required=True)
    p = sub.add_parser('test'); p.set_defaults(func=cmd_test)
    p = sub.add_parser('list'); p.add_argument('--folder',default='Bandeja de entrada'); p.add_argument('--limit',type=int,default=10); p.add_argument('--unread-only',action='store_true'); p.add_argument('--has-attachments',action='store_true'); p.add_argument('--sender',default=None); p.set_defaults(func=cmd_list)
    p = sub.add_parser('sync'); p.add_argument('--folder',default=None); p.add_argument('--limit',type=int,default=None); p.add_argument('--unread-only',action='store_true'); p.add_argument('--sender',default=None); p.set_defaults(func=cmd_sync)
    p = sub.add_parser('watch'); p.add_argument('--folder',default=None); p.add_argument('--limit',type=int,default=None); p.add_argument('--interval',type=int,default=300); p.add_argument('--unread-only',action='store_true'); p.add_argument('--sender',default=None); p.set_defaults(func=cmd_watch)
    p = sub.add_parser('cases'); p.add_argument('--limit',type=int,default=50); p.add_argument('--folder',default=''); p.add_argument('--sender',default=''); p.add_argument('--pending-only',action='store_true'); p.set_defaults(func=cmd_cases)
    p = sub.add_parser('case'); p.add_argument('--case-id',required=True); p.set_defaults(func=cmd_case)
    return parser

def main():
    args = build_parser().parse_args()
    args.func(args)
if __name__ == '__main__':
    main()
