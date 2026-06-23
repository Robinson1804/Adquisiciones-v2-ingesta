from pathlib import Path
from pypdf import PdfReader
from docx import Document
import openpyxl

def read_file_text(path: str, max_chars: int = 30000) -> dict:
    p = Path(path)
    if not p.exists():
        return {'success':False,'error':f'No existe el archivo: {path}'}
    suffix = p.suffix.lower()
    try:
        if suffix == '.pdf': text, method = read_pdf(p), 'pdf'
        elif suffix == '.docx': text, method = read_docx(p), 'docx'
        elif suffix in ['.xlsx','.xlsm']: text, method = read_excel(p), 'excel'
        elif suffix in ['.txt','.csv','.log']: text, method = read_text(p), 'text'
        else:
            return {'success':False,'error':f'Tipo de archivo no soportado para lectura directa: {suffix}','filename':p.name,'path':str(p)}
        text = text.strip()
        return {'success':True,'filename':p.name,'path':str(p),'method':method,'char_count':len(text),'text':text[:max_chars],'truncated':len(text)>max_chars}
    except Exception as e:
        return {'success':False,'error':str(e),'filename':p.name,'path':str(p)}

def read_pdf(path: Path) -> str:
    reader = PdfReader(str(path))
    parts=[]
    for i,page in enumerate(reader.pages):
        try: txt = page.extract_text() or ''
        except Exception: txt = ''
        if txt.strip(): parts.append(f'\n--- Página {i+1} ---\n{txt}')
    return '\n'.join(parts) if parts else 'No se pudo extraer texto del PDF. Puede ser escaneado y requerir OCR.'

def read_docx(path: Path) -> str:
    doc = Document(str(path)); parts=[]
    for p in doc.paragraphs:
        if p.text.strip(): parts.append(p.text.strip())
    for table in doc.tables:
        for row in table.rows:
            cells=[cell.text.strip() for cell in row.cells]
            if any(cells): parts.append(' | '.join(cells))
    return '\n'.join(parts)

def read_excel(path: Path) -> str:
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    parts=[]
    for ws in wb.worksheets:
        parts.append(f'\n--- Hoja: {ws.title} ---')
        max_rows=min(ws.max_row or 0,120); max_cols=min(ws.max_column or 0,40)
        for row in ws.iter_rows(min_row=1,max_row=max_rows,min_col=1,max_col=max_cols,values_only=True):
            values=[str(v).strip() if v is not None else '' for v in row]
            if any(values): parts.append(' | '.join(values))
    return '\n'.join(parts)

def read_text(path: Path) -> str:
    for enc in ['utf-8','latin-1','cp1252']:
        try: return path.read_text(encoding=enc, errors='ignore')
        except Exception: continue
    return ''
