import os
from dataclasses import dataclass
from getpass import getpass
from pathlib import Path
from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent

def project_path(value: str) -> Path:
    p = Path(value)
    return p if p.is_absolute() else PROJECT_ROOT / p

@dataclass
class Settings:
    ews_server: str
    ews_email: str
    ews_username: str
    ews_password: str
    cases_dir: Path
    db_path: Path
    default_sync_folder: str
    default_sync_limit: int
    default_sync_sender: str
    app_api_url: str
    app_api_token: str

def load_settings(require_password: bool = True) -> Settings:
    load_dotenv(PROJECT_ROOT / '.env')
    if os.getenv('EWS_DISABLE_PROXY_BYPASS','true').lower() == 'true':
        server = os.getenv('EWS_SERVER','').strip()
        parts = [p.strip() for p in os.getenv('NO_PROXY','').split(',') if p.strip()]
        for value in [server, '.inei.gob.pe', 'inei.gob.pe']:
            if value and value not in parts:
                parts.append(value)
        os.environ['NO_PROXY'] = ','.join(parts)
        os.environ['no_proxy'] = os.environ['NO_PROXY']
        for key in ['HTTPS_PROXY','HTTP_PROXY','https_proxy','http_proxy']:
            os.environ.pop(key, None)
    ews_server = os.getenv('EWS_SERVER','').strip()
    ews_email = os.getenv('EWS_EMAIL','').strip()
    ews_username = os.getenv('EWS_USERNAME','').strip()
    ews_password = os.getenv('EWS_PASSWORD','')
    if not ews_server: raise ValueError('Falta EWS_SERVER en .env')
    if not ews_email: raise ValueError('Falta EWS_EMAIL en .env')
    if not ews_username: raise ValueError('Falta EWS_USERNAME en .env')
    if require_password and not ews_password:
        ews_password = getpass('Contraseña Exchange/EWS: ')
    cases_dir = project_path(os.getenv('CASES_DIR','cases'))
    db_path = project_path(os.getenv('DB_PATH','storage/agent.db'))
    cases_dir.mkdir(parents=True, exist_ok=True)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    return Settings(
        ews_server=ews_server,
        ews_email=ews_email,
        ews_username=ews_username,
        ews_password=ews_password,
        cases_dir=cases_dir,
        db_path=db_path,
        default_sync_folder=os.getenv('DEFAULT_SYNC_FOLDER','Bandeja de entrada').strip() or 'Bandeja de entrada',
        default_sync_limit=int(os.getenv('DEFAULT_SYNC_LIMIT','20')),
        default_sync_sender=os.getenv('DEFAULT_SYNC_SENDER','').strip(),
        app_api_url=os.getenv('APP_API_URL','http://localhost:8000').strip().rstrip('/'),
        app_api_token=os.getenv('APP_API_TOKEN','').strip(),
    )
