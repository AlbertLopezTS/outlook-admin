# FinanceFlow (solo lectura)

Requisitos: Windows, Outlook clásico abierto con tu cuenta, Python 3.

Abrir:
- En Claude Code, dentro de la carpeta: `/outlook-admin`
- O sin Claude: doble clic en `outlook-admin.cmd`

Se abre http://localhost:8765, lee Outlook al arrancar y después cada hora
(cambiable en Configuración; botón "Leer ahora" en Urgentes). No usa LLM: 0 tokens.
Por defecto solo lee. En Configuración → Modo escritura (desactivado de fábrica) las reglas
"Mover a carpeta" pueden mover correos: solo mueve (nunca borra ni envía), no usa Eliminados/Spam/Borradores
como destino y anota cada movimiento en `data/auditoria.log`.
Los datos (incluido el texto de los correos mostrados) quedan en `data/`, fuera de git.
