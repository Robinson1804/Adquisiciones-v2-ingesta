# Adquisiciones v2 — Agente de Ingesta (LOCAL)

Pipeline **local** que lee correos de adquisiciones desde **Outlook** (`win32com`/COM), extrae los datos con la **IA de Anthropic** y los envía al backend para construir el índice documental y la inferencia de etapas.

> ⚠️ **Corre en una PC Windows con Outlook** — NO se despliega en la nube (Railway es Linux y no puede usar COM). La API key vive **solo acá**, nunca en el backend.

## Estructura
- `tools/` — orquestador, lector de Outlook, extractor IA, normalizers.
- `Correo-MCP-Outlook/` — servidor MCP de Outlook (acceso local al buzón).

## Uso
```bash
pip install -r tools/requirements.txt   # proxy INEI si aplica: --proxy http://mikasa.inei.gob.pe:3128
cp tools/env.example tools/.env          # completar ANTHROPIC_API_KEY, BACKEND_URL, BACKEND_TOKEN
py -3.12 tools/ingesta_correos.py --since 2026-01-01
```

## Configuración (`tools/.env`)
- `ANTHROPIC_API_KEY` — solo local.
- `BACKEND_URL` — URL del backend (Railway o local).
- `BACKEND_TOKEN` — JWT de un usuario EDITOR de servicio.
- `FOLDER_KEYWORDS` — palabras clave de la carpeta de Outlook.
