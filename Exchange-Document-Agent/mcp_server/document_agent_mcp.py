import sys, os
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parents[1]
os.chdir(PROJECT_ROOT)
sys.path.insert(0, str(PROJECT_ROOT))
from mcp.server.fastmcp import FastMCP
from config import load_settings
from backend_client import BackendClient
from case_manager import CaseManager
from document_tools.readers import read_file_text
from mail_client.ews_client import EWSClient
from sync_logic import sync_messages

mcp = FastMCP('exchange-document-agent')

def _settings(require_password=False): return load_settings(require_password=require_password)
def _cm(): return CaseManager(_settings(require_password=False).cases_dir)
def _backend(): return BackendClient(_settings(require_password=False))
def _downloads_dir(): return PROJECT_ROOT / 'app_downloads'

def _none_if_blank(value):
    if value is None:
        return None
    if isinstance(value, str) and not value.strip():
        return None
    return value

def _find_doc(correo: dict, documento_id: int) -> dict:
    for doc in correo.get('documentos', []):
        if int(doc.get('id')) == int(documento_id):
            return doc
    raise ValueError(f'Documento {documento_id} no pertenece a este correo o no existe.')

@mcp.tool()
def sincronizar_correos(carpeta: str = '', limite: int = 0, remitente: str = '', solo_no_leidos: bool = False) -> dict:
    'Sincroniza correos con adjuntos. Permite carpeta, límite, remitente y solo no leídos.'
    settings = _settings(require_password=True)
    client = EWSClient(settings)
    client.connect()
    folder = carpeta or settings.default_sync_folder
    real_limit = limite or settings.default_sync_limit
    sender = remitente or (settings.default_sync_sender or None)
    return sync_messages(client=client, settings=settings, folder=folder, limit=real_limit, sender=sender, unread_only=solo_no_leidos)

@mcp.tool()
def listar_casos(limite: int = 20, carpeta: str = '', remitente: str = '', solo_pendientes: bool = False) -> list:
    'Lista casos descargados. Puede filtrar por carpeta, remitente y pendientes.'
    return _cm().list_cases(limit=limite, folder=carpeta, sender=remitente, pending_only=solo_pendientes)

@mcp.tool()
def listar_pendientes_clasificacion(limite: int = 20, carpeta: str = '', remitente: str = '') -> list:
    'Lista casos que todavía no tienen clasificacion.json.'
    return _cm().list_cases(limit=limite, folder=carpeta, sender=remitente, pending_only=True)

@mcp.tool()
def buscar_casos(texto: str, limite: int = 20, carpeta: str = '') -> list:
    'Busca casos por asunto, remitente, adjuntos o vista previa.'
    texto_low = texto.lower(); results=[]
    for c in _cm().list_cases(limit=500, folder=carpeta):
        haystack = ' '.join([c.get('case_id',''), c.get('source_folder',''), c.get('subject',''), c.get('sender',''), c.get('actor_folder',''), ' '.join(c.get('attachment_names',[])), c.get('body_preview','')]).lower()
        if texto_low in haystack:
            results.append(c)
            if len(results) >= limite: break
    return results

@mcp.tool()
def ver_caso(case_id: str) -> dict:
    'Devuelve metadata completa de un caso.'
    return _cm().get_case(case_id)

@mcp.tool()
def listar_adjuntos(case_id: str) -> list:
    'Lista adjuntos de un caso.'
    return _cm().list_attachments(case_id)

@mcp.tool()
def leer_archivo(ruta_archivo: str, max_chars: int = 30000) -> dict:
    'Lee PDF, DOCX, XLSX/XLSM, TXT/CSV/LOG.'
    return read_file_text(ruta_archivo, max_chars=max_chars)

@mcp.tool()
def ver_clasificacion(case_id: str) -> dict:
    'Muestra clasificación guardada, si existe.'
    return _cm().get_classification(case_id)

@mcp.tool()
def guardar_clasificacion(case_id: str, fase_proyecto: str, confianza: str, motivo: str, archivo_base: str = '', tipo_documento: str = '', accion_recomendada: str = '') -> dict:
    'Guarda clasificación inferida por Claude.'
    data = {'fase_proyecto':fase_proyecto,'confianza':confianza,'motivo':motivo,'archivo_base':archivo_base,'tipo_documento':tipo_documento,'accion_recomendada':accion_recomendada,'clasificado_por':'Claude'}
    path = _cm().save_classification(case_id, data)
    return {'success':True,'saved_to':str(path),'classification':data}

@mcp.tool()
def listar_correos_ingesta(estado: str = 'PENDIENTE', limite: int = 20) -> dict:
    'Lista correos de ingesta de la app. Estados: PENDIENTE, APROBADO, APROBADO_AUTO, RECHAZADO.'
    return _backend().listar_ingesta(estado=estado, limite=limite)

@mcp.tool()
def ver_correo_ingesta(ingesta_id: int) -> dict:
    'Devuelve un correo de ingesta con metadatos y documentos adjuntos.'
    return _backend().ver_correo(ingesta_id)

@mcp.tool()
def listar_documentos_ingesta(ingesta_id: int) -> list:
    'Lista documentos adjuntos asociados a un correo de ingesta.'
    correo = _backend().ver_correo(ingesta_id)
    return correo.get('documentos', [])

@mcp.tool()
def leer_documento_ingesta(ingesta_id: int, documento_id: int, max_chars: int = 30000) -> dict:
    'Descarga temporalmente y lee un PDF, DOCX, XLSX/XLSM, TXT/CSV/LOG de la app.'
    client = _backend()
    correo = client.ver_correo(ingesta_id)
    doc = _find_doc(correo, documento_id)
    path = client.descargar_documento(
        doc_id=documento_id,
        nombre_original=doc.get('nombre_original') or f'documento_{documento_id}',
        dest_dir=_downloads_dir(),
    )
    result = read_file_text(str(path), max_chars=max_chars)
    result['documento_id'] = documento_id
    result['nombre_original'] = doc.get('nombre_original')
    result['ruta_temporal'] = str(path)
    return result

@mcp.tool()
def leer_documentos_correo_ingesta(ingesta_id: int, max_chars_por_doc: int = 12000) -> dict:
    'Lee todos los documentos de un correo de ingesta y devuelve texto resumible para analisis.'
    client = _backend()
    correo = client.ver_correo(ingesta_id)
    documentos = []
    for doc in correo.get('documentos', []):
        path = client.descargar_documento(
            doc_id=int(doc['id']),
            nombre_original=doc.get('nombre_original') or f"documento_{doc['id']}",
            dest_dir=_downloads_dir(),
        )
        texto = read_file_text(str(path), max_chars=max_chars_por_doc)
        documentos.append({
            'documento_id': doc.get('id'),
            'nombre_original': doc.get('nombre_original'),
            'tipo_clasificado': doc.get('tipo_clasificado'),
            'confianza': doc.get('confianza'),
            'lectura': texto,
        })
    return {'correo': correo, 'documentos_leidos': documentos}

@mcp.tool()
def buscar_procesos_app(texto: str, limite: int = 10) -> dict:
    'Busca procesos de adquisiciones por ID o requerimiento en la app.'
    return _backend().buscar_procesos(texto=texto, limite=limite)

@mcp.tool()
def ver_proceso_app(proceso_id: int) -> dict:
    'Devuelve detalle del proceso para validar si corresponde al correo.'
    return _backend().ver_proceso(proceso_id)

@mcp.tool()
def guardar_propuesta_ingesta(
    ingesta_id: int,
    proceso_sugerido_id: int = 0,
    proceso_sugerido_codigo: str = '',
    etapa_sugerida: str = '',
    fase_sugerida: str = '',
    resumen_sugerido: str = '',
    relevancia_motivos: str = '',
    relevancia_score: float = -1.0,
    fecha_documento: str = '',
    numero_oficio: str = '',
) -> dict:
    '''Guarda propuesta para prellenar la aprobacion humana en la app.

    No aprueba ni vincula el correo. Usa proceso_sugerido_id con el id interno
    de la API o proceso_sugerido_codigo con el codigo visible, por ejemplo
    2026-900. Usa fecha_documento en formato YYYY-MM-DD si hay certeza.
    '''
    payload = {}
    if proceso_sugerido_id:
        payload['proceso_sugerido_id'] = proceso_sugerido_id
    for key, value in {
        'proceso_sugerido_codigo': proceso_sugerido_codigo,
        'etapa_sugerida': etapa_sugerida,
        'fase_sugerida': fase_sugerida,
        'resumen_sugerido': resumen_sugerido,
        'relevancia_motivos': relevancia_motivos,
        'fecha_documento': fecha_documento,
        'numero_oficio': numero_oficio,
    }.items():
        cleaned = _none_if_blank(value)
        if cleaned is not None:
            payload[key] = cleaned
    if relevancia_score >= 0:
        payload['relevancia_score'] = max(0.0, min(1.0, float(relevancia_score)))
    return _backend().guardar_propuesta(ingesta_id, payload)

if __name__ == '__main__':
    mcp.run()
