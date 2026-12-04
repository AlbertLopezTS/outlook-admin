# FinanceFlow (solo lectura)

Requisitos: Windows, Outlook clásico abierto con tu cuenta, Python 3.

Abrir:
- En Claude Code, dentro de la carpeta: `/outlook-admin`
- O sin Claude: doble clic en `outlook-admin.cmd`

Se abre http://localhost:8765, lee Outlook al arrancar y después cada hora
(cambiable en Configuración; botón "Leer ahora" en Urgentes). No usa LLM: 0 tokens.
Nada modifica el buzón. Los datos quedan en `data/` (fuera de git).
