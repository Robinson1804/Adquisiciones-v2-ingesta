EXCHANGE DOCUMENT AGENT
=======================

Agente local para sincronizar correos de Exchange/EWS, descargar adjuntos, organizarlos por carpeta/remitente/correo y permitir que Claude los consulte mediante MCP.

Este proyecto NO usa Outlook de escritorio. NO usa OWA visual. Usa Exchange Web Services (EWS).

QUÉ HACE
--------
1. Se conecta a Exchange/EWS.
2. Sincroniza correos con adjuntos.
3. Permite filtrar por carpeta, remitente, últimos N correos y no leídos.
4. Guarda cada correo en una carpeta separada.
5. Separa por carpeta de correo: Bandeja de entrada, Elementos enviados, Elementos eliminados, Borradores u otra carpeta indicada.
6. Guarda los adjuntos originales sin cambiar su extensión.
7. Evita duplicados al sincronizar varias veces.
8. Guarda metadata.json por cada correo.
9. Permite que Claude consulte los casos mediante MCP.
10. Claude puede leer un archivo puntual y guardar la clasificación de fase del proyecto.

ESTRUCTURA
----------
cases/
  Bandeja_de_entrada/
    usuario_at_entidad_gob_pe/
      20260616_1533_asunto_ab12cd34/
        metadata.json
        adjuntos/
          documento.pdf
          cuadro.xlsx
        clasificacion.json

  Elementos_enviados/
    destinatario_o_remitente/
      correo/
        metadata.json
        adjuntos/

  Elementos_eliminados/
    remitente/
      correo/
        metadata.json
        adjuntos/

Un caso = un correo sincronizado. El sistema no mezcla adjuntos de correos diferentes.

INSTALACIÓN
-----------
1. Extrae la carpeta en:

   D:\MCP\Exchange-Document-Agent\

2. Abre CMD o Git Bash:

   cd /d D:\MCP\Exchange-Document-Agent

3. Instala dependencias:

   py -m pip install -r requirements.txt

4. Copia .env.example y renómbralo como .env.

5. Edita .env. Para tu caso probado:

   EWS_SERVER=economicas2.inei.gob.pe
   EWS_EMAIL=prac-otin1@inei.gob.pe
   EWS_USERNAME=prac-otin1
   EWS_PASSWORD=tu_contraseña

   CASES_DIR=D:\MCP\Exchange-Document-Agent\cases
   DB_PATH=D:\MCP\Exchange-Document-Agent\storage\agent.db

   EWS_DISABLE_PROXY_BYPASS=true
   DEFAULT_SYNC_FOLDER=Bandeja de entrada
   DEFAULT_SYNC_LIMIT=20
   DEFAULT_SYNC_SENDER=

   APP_API_URL=http://localhost:8000
   APP_API_TOKEN=token_jwt_de_la_app

No compartas tu .env si contiene contraseña.

COMANDOS
--------
Probar conexión:

   py agent.py test

Listar correos:

   py agent.py list --folder "Bandeja de entrada" --limit 10

Listar correos con adjuntos:

   py agent.py list --folder "Bandeja de entrada" --has-attachments --limit 10

Sincronizar últimos 20 correos con adjuntos:

   py agent.py sync --folder "Bandeja de entrada" --limit 20

Sincronizar últimos 5:

   py agent.py sync --folder "Bandeja de entrada" --limit 5

Sincronizar solo de un remitente:

   py agent.py sync --folder "Bandeja de entrada" --sender usuario@entidad.gob.pe --limit 20

Sincronizar solo no leídos:

   py agent.py sync --folder "Bandeja de entrada" --unread-only --limit 20

Listar casos:

   py agent.py cases

Listar casos de una carpeta:

   py agent.py cases --folder "Bandeja de entrada"

Listar pendientes de clasificación:

   py agent.py cases --pending-only

Ver caso:

   py agent.py case --case-id ID_DEL_CASO

DUPLICADOS
----------
Cuando sincronizas otra vez:
- No se crean casos duplicados.
- No se copian adjuntos duplicados.
- Si el caso ya existe, se actualiza metadata.
- Si falta un adjunto, se guarda.
- Cada caso se registra también en storage/agent.db.

SINCRONIZACIÓN AUTOMÁTICA
-------------------------
Ventana abierta:

   sincronizar_automatico.bat

O manualmente:

   py agent.py watch --folder "Bandeja de entrada" --interval 300 --limit 20

Tarea de Windows:

   instalar_tarea_windows.bat

Crea una tarea llamada ExchangeDocumentAgentSync que corre cada 5 minutos.
Para eliminarla:

   eliminar_tarea_windows.bat

CLAUDE DESKTOP / MCP
--------------------
Agrega esto a claude_desktop_config.json:

{
  "mcpServers": {
    "exchange-document-agent": {
      "command": "py",
      "args": [
        "D:\\MCP\\Exchange-Document-Agent\\mcp_server\\document_agent_mcp.py"
      ]
    }
  }
}

Cierra Claude Desktop completamente y vuelve a abrirlo.

Herramientas para Claude:
- sincronizar_correos
- listar_casos
- buscar_casos
- ver_caso
- listar_adjuntos
- leer_archivo
- guardar_clasificacion
- ver_clasificacion
- listar_pendientes_clasificacion
- listar_correos_ingesta
- ver_correo_ingesta
- listar_documentos_ingesta
- leer_documento_ingesta
- leer_documentos_correo_ingesta
- buscar_procesos_app
- ver_proceso_app
- guardar_propuesta_ingesta

Ejemplos:
- sincroniza correos de Bandeja de entrada
- sincroniza solo los 5 últimos correos de mi Bandeja de entrada
- sincroniza correos de Bandeja de entrada solo de usuario@entidad.gob.pe
- lista los casos descargados
- muéstrame los casos pendientes de clasificación
- lee el adjunto del caso X y dime en qué fase del proyecto está
- guarda la clasificación del caso X como fase revisión inicial
- lista correos pendientes de ingesta en la app
- lee los documentos del correo de ingesta 1 y sugiere proceso, etapa, oficio y observaciones
- busca procesos relacionados a "licencia de software"
- guarda una propuesta para el correo de ingesta 1, sin aprobarlo

INTEGRACIÓN CON LA APP WEB
--------------------------
El MCP puede consultar y actualizar propuestas en tu backend FastAPI.
Para ello agrega en .env:

   APP_API_URL=http://localhost:8000
   APP_API_TOKEN=token_jwt_de_la_app

El token debe pertenecer a un usuario ADMIN o EDITOR. Claude usa este token
solo para llamar herramientas de tu backend. La aprobacion final sigue siendo
manual en la app web: guardar_propuesta_ingesta no vincula ni aprueba correos.

Flujo recomendado:
1. Sincroniza Exchange desde la app web.
2. Pidele a Claude: "lista correos pendientes de ingesta".
3. Pidele: "lee los documentos del correo N y propon proceso, etapa y observaciones".
4. Claude puede usar buscar_procesos_app y leer_documentos_correo_ingesta.
5. Claude guarda la propuesta con guardar_propuesta_ingesta.
6. Abres Ingesta en la app y apruebas/rechazas manualmente.

LECTURA DE ARCHIVOS
-------------------
Claude puede leer archivos puntuales mediante leer_archivo.
Soporta PDF con texto seleccionable, DOCX, XLSX/XLSM, TXT/CSV/LOG.
Si un PDF es escaneado como imagen, puede requerir OCR.

RECOMENDACIÓN DE USO
--------------------
1. Usa Bandeja de entrada como carpeta principal.
2. Sincroniza solo correos con adjuntos.
3. No muevas ni borres correos automáticamente todavía.
4. Deja que Claude consulte y clasifique cuando tú lo pidas.
5. Usa pendientes de clasificación para controlar qué falta revisar.

SEGURIDAD
---------
Para usar Claude/MCP o tarea automática, EWS_PASSWORD debe estar en .env.
Si lo dejas vacío, solo funcionará en modo manual porque la consola pedirá la contraseña.
No publiques .env, storage/agent.db, cases/ ni logs/.
