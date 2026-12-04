# FinanceFlow — Análisis funcional y técnico (fase 0)

Estado: **propuesta para validar**. No hay código ni se ha accedido a ningún buzón.
Idioma de trabajo: español. Fecha: 2026-12-04.

> Nota de fiabilidad: lo que sigue se basa en la documentación de Microsoft Graph/Entra conocida a fecha de hoy. Los puntos marcados **(verificar)** dependen de la política del tenant o de cambios recientes de Microsoft y hay que comprobarlos con IT antes de la fase 1.

---

## 1. Conexión a Outlook sin API keys

### 1.1 Aclaración clave
- Microsoft Graph **siempre** necesita un `client_id` (un "registro de aplicación" en Entra ID). Eso **no es un secreto**.
- Lo que sí es secreto (y se quiere evitar) es el *client secret* o certificado. Con un **cliente público + permisos delegados** no hay ningún secreto: el usuario inicia sesión con su cuenta y la app actúa *como ese usuario*.
- Resultado: "usuario y contraseña propios" = **inicio de sesión interactivo del usuario** (con su MFA/SSO), no teclear la contraseña dentro de la app.

### 1.2 Opciones evaluadas

| # | Opción | Sin API key | Funciona con MFA | Veredicto |
|---|--------|:-----------:|:----------------:|-----------|
| A | **Graph delegado + Auth Code PKCE / Device Code** (MSAL, cliente público) | Sí | Sí | **Recomendada** |
| B | Graph ROPC (usuario+contraseña directos a la app) | Sí | **No** | Descartar: falla con MFA, Conditional Access y cuentas federadas; Microsoft lo desaconseja; la app manejaría la contraseña |
| C | **Outlook COM** (Outlook clásico de escritorio, Windows) | Sí, sin registro ni tokens | Hereda la sesión ya abierta | **Plan B / MVP rápido** si IT no permite registrar la app |
| D | IMAP/POP con usuario+contraseña | — | — | Descartar: autenticación básica deshabilitada en Exchange Online |
| E | Conector MCP de Microsoft 365 | Sí (OAuth delegado) | Sí | Válido para explorar, pero los correos pasan por la nube del proveedor del LLM: **contradice "en local"** |

### 1.3 Detalle de la opción recomendada (A)
- Librería: **MSAL** (Python o .NET), `PublicClientApplication`, sin secreto.
- Flujo: Authorization Code + PKCE con navegador del sistema (redirect `http://localhost`); *Device Code* como alternativa si no hay navegador.
- Permisos **delegados mínimos** (solo lectura):
  - `Mail.Read` (buzón propio)
  - `Mail.Read.Shared` (si Finanzas usa buzón compartido — **muy probable**)
  - `MailboxSettings.Read` (opcional: zona horaria, idioma)
  - `User.Read`, `offline_access` (refresh token)
- **Garantía técnica de solo lectura**: sin `Mail.ReadWrite`/`Mail.Send` concedidos, Graph rechaza cualquier escritura aunque haya un bug. Es mejor control que una promesa en el código.
- Tokens: caché cifrada con DPAPI de Windows (extensión `msal-extensions`). Nunca en el repo ni en texto plano.
- Duración: el refresh token se renueva por uso; Conditional Access puede forzar reautenticación periódica. Hay que prever "sesión caducada → pedir login" sin romper el servicio.
- Punto de fricción: el tenant puede bloquear el consentimiento de usuario → IT debe registrar la app **una sola vez** (single-tenant, sin secreto) o dar consentimiento de administrador **(verificar)**.
- Atajo no recomendado: reutilizar el `client_id` público de otra herramienta de Microsoft. Zona gris, puede bloquearse sin aviso.

### 1.4 Detalle del plan B (C, Outlook COM)
- Ventajas: cero registro, cero tokens, cero IT; lee lo que el perfil ya ve.
- Límites: solo Windows, solo **Outlook clásico** (el "nuevo Outlook" no soporta COM), Outlook debe estar instalado/abierto, avisos de seguridad en algunas propiedades, y Microsoft está migrando a nuevo Outlook **(verificar calendario de soporte del clásico)**.
- Diseño: una interfaz `MailSource` con dos implementaciones (Graph y COM) para poder cambiar sin tocar el resto.

---

## 2. Obtener carpetas, subcarpetas y correos

### 2.1 Árbol de carpetas
1. `GET /me/mailFolders?includeHiddenFolders=true&$top=100` → carpetas raíz (con `childFolderCount`, `totalItemCount`, `unreadItemCount`).
2. Recorrido recursivo: `GET /me/mailFolders/{id}/childFolders` mientras `childFolderCount > 0`.
3. Buzones compartidos: `GET /users/{buzón}/mailFolders` (requiere `Mail.Read.Shared` y permiso de acceso en Exchange).
4. "Autorizadas": Graph solo devuelve lo que el usuario puede ver. Además, la app tendrá una **lista blanca/negra de carpetas** configurable (por ejemplo excluir RR. HH. o personal). Por defecto, nada se ingiere hasta que Finanzas marque la carpeta.

### 2.2 Correos
- Listado: `GET /me/mailFolders/{id}/messages?$select=...&$top=50` y seguir `@odata.nextLink`.
- Campos útiles: `id, internetMessageId, conversationId, conversationIndex, subject, from, toRecipients, ccRecipients, receivedDateTime, sentDateTime, isRead, importance, categories, flag (followupFlag/dueDateTime), hasAttachments, parentFolderId, bodyPreview, body`.
- Cuerpo en texto: cabecera `Prefer: outlook.body-content-type="text"` (menos ruido que HTML).
- Eficiencia: `$select` siempre, `$batch` (hasta 20 peticiones), manejo de 429 con `Retry-After`.
- **Sincronización incremental**: `GET /me/mailFolders/{id}/messages/delta` con `deltaToken` por carpeta (solo cambios; evita releer el buzón).
- Hilos: agrupar por `conversationId`. La carpeta *Elementos enviados* es imprescindible para saber qué se respondió.
- Adjuntos: solo metadatos (nombre, tipo, tamaño) por defecto. Descarga de contenido = opción explícita por carpeta (Fase posterior).
- Eventos en tiempo real (webhooks de Graph) **no encajan en local** (requieren URL pública). Se usa *polling* con delta cada 5–15 min.

---

## 3. Cómo analizar los correos

### 3.1 Principios
- **Reglas + estadística primero, LLM después.** Las reglas son baratas, auditables y reproducibles; el LLM solo extrae campos y clasifica lo ambiguo.
- **LLM local** (por ejemplo Ollama con un modelo multilingüe + embeddings multilingües) por confidencialidad de datos financieros. Depende del hardware **(decisión pendiente)**. Alternativa híbrida: nube solo con datos anonimizados y aprobación de IT.
- **El contenido del correo es dato, nunca instrucción.** El LLM no tiene herramientas de escritura; su salida se valida contra un esquema JSON estricto; el texto del correo va en un bloque delimitado y se ignoran las órdenes que contenga.
- No inventar: si no hay fecha límite o responsable en el correo, el campo queda `NULL` con `confianza` baja y la tarea se marca "por revisar".

### 3.2 Pipeline

```
Ingesta → Normalización → Hilos → Clasificación → Extracción → Tareas
                                       ↓
                           Event log de procesos → Baseline → Anomalías → Alertas
```

1. **Normalización**: quitar firmas, citas anteriores, avisos legales; detectar idioma; plantillar asunto (sustituir nº factura/fechas/importes por marcadores) para agrupar correos "del mismo tipo".
2. **Clasificación** (tipo de correo): solicitud, aprobación, recordatorio, factura, remesa/pago, incidencia, notificación automática, informativo, etc.
3. **Extracción**: acción requerida, solicitante, responsable *si se menciona explícitamente*, fechas (con parser de fechas es/en antes que LLM), importes, referencias (nº factura, proveedor, expediente), prioridad.
4. **Pendiente de respuesta**: último mensaje del hilo es entrante, dirigido al usuario/equipo, contiene petición/pregunta (o flag), y no hay respuesta posterior en Enviados ni en el hilo.
5. **Vencimientos**: fecha extraída o `flag.dueDateTime`; estados *próximo (≤N días)*, *vencido*.
6. **Deduplicación**: clave `hash(hilo + tipo de acción + entidad normalizada)`; un hilo con muchos mensajes actualiza la misma tarea, no crea otra.

### 3.3 Aprender los flujos habituales (process mining ligero)
- **Event log**: `caso` (hilo o entidad: factura/proveedor/cierre) + `actividad` (tipo de mensaje clasificado) + `timestamp` + `actor`.
- Descubrimiento de procesos candidatos: clustering de asuntos plantillados + embeddings (HDBSCAN) y secuencias típicas por carpeta.
- Para cada proceso se calcula un **baseline**:
  - Secuencia esperada de actividades (matriz de transiciones).
  - Tiempos entre pasos (mediana, P90).
  - Cadencia (diaria, semanal, mensual, cierre trimestral/anual) y volumen esperado.
  - Participantes habituales y dominios habituales.
- **Humano en el bucle**: los procesos se proponen como "candidatos"; Finanzas los **confirma, renombra, fusiona o descarta**. Ese feedback reentrena umbrales y clasificación.
- Arranque en frío: para captar estacionalidad (cierres, impuestos) hacen falta idealmente **12 meses** de histórico; con menos, las alertas de cadencia se marcan como "baja confianza".

### 3.4 Detección de anomalías (qué significa "no sigue su comportamiento")

| Tipo | Ejemplo | Método |
|------|---------|--------|
| **Ausencia** (la más valiosa) | No llegó la remesa mensual habitual | Cadencia esperada vs. realidad |
| Retraso | Aprobación tarda más del P90 histórico | Umbral estadístico |
| Secuencia | Pago confirmado sin aprobación previa | Transiciones nunca vistas |
| Remitente/dominio nuevo | Proveedor habitual escribe desde dominio distinto | Lista de participantes habituales |
| **Cambio de datos bancarios** | "Hemos cambiado nuestro IBAN" | Regla + alerta crítica (patrón típico de fraude) |
| Duplicados | Misma factura dos veces | Referencia + importe normalizados |
| Importe atípico | Factura 10× la media del proveedor | z-score/MAD por proveedor |
| Urgencia sospechosa | Presión + remitente externo nuevo + petición de pago | Reglas combinadas |

Cada alerta incluye **por qué saltó** (evidencia: correos y métrica) y permite marcar "falso positivo" para ajustar.

---

## 4. Arquitectura propuesta

Principio: **local-first, monolito modular**, sin microservicios. Un solo proceso de aplicación + un worker de sincronización.

```
┌──────────────────────── PC/servidor del dpto. (Windows) ────────────────────────┐
│                                                                                  │
│  UI web local (FastAPI + plantillas/HTMX)  ←→  API interna                       │
│                                                                                  │
│  ┌─ Conector (interfaz MailSource) ─┐   ┌──────── Núcleo ────────┐               │
│  │  Graph (MSAL, solo lectura)      │→  │ Ingesta · Hilos        │               │
│  │  COM Outlook (plan B)            │   │ Clasificación·Extracción│              │
│  └──────────────────────────────────┘   │ Tareas · Procesos      │               │
│                                         │ Baseline · Anomalías    │               │
│  Scheduler (polling delta cada 5-15 min)│ Alertas                 │               │
│                                         └───────────┬────────────┘               │
│  Motor IA local (Ollama + embeddings)  ←────────────┤                            │
│  BD: SQLite (MVP) → PostgreSQL si multiusuario ─────┘                            │
│  Registro de auditoría (append-only) · Secretos: DPAPI / Credential Manager      │
└──────────────────────────────┬───────────────────────────────────────────────────┘
                               │ (fases posteriores, opcional)
                  Teams (Workflows/Graph) · Planner (Graph) · Toast Windows
```

- Stack sugerido: Python 3.12, `msal` + `msal-extensions`, `httpx`, FastAPI, SQLAlchemy, APScheduler, scikit-learn/hdbscan, `dateparser`, SQLite (WAL) para MVP.
- Si hay varios usuarios del departamento: PostgreSQL (+ `pgvector` para embeddings) en un equipo del dpto., y **una identidad delegada por usuario** (cada uno ve solo sus carpetas) o un buzón compartido.
- Se evita desde el inicio: colas externas, Kubernetes, bus de eventos, microservicios. Se añaden solo si el volumen lo exige.
- Cifrado: BitLocker en disco; cifrado de campos sensibles o SQLCipher; tokens con DPAPI.
- Registro de acciones: cada lectura/sincronización, cada tarea creada/modificada, cada alerta y cada acción del usuario se escribe en `audit_log` (sin volcar el contenido de los correos).

---

## 5. Funcionalidades (priorizadas)

**Imprescindibles (MVP)**
1. Conexión segura de solo lectura con login del usuario.
2. Inventario de carpetas/subcarpetas con volumen, antigüedad y selección de carpetas a analizar.
3. Ingesta incremental y agrupación por hilos.
4. Lista de tareas con todos los campos requeridos (apartado 6) y deduplicación.
5. Detección de **correos pendientes de respuesta** y **vencimientos** (próximos/vencidos).
6. Panel diario: qué hacer hoy, qué venció, qué está sin respuesta.
7. Auditoría y configuración de privacidad (carpetas, retención).

**Importantes**
8. Perfil de cada carpeta (finalidad, remitentes, tipos de correo, volumen, tiempos de respuesta).
9. Descubrimiento y validación de procesos recurrentes + baseline.
10. Alertas por anomalías con explicación de evidencia y feedback.
11. Resumen diario/semanal para el equipo.

**Deseables**
12. Notificaciones de escritorio y Teams.
13. Sincronización con Planner.
14. Informe de candidatos a automatización (con ahorro estimado: frecuencia × tiempo).
15. Búsqueda semántica sobre el histórico.

**Fuera de alcance (por seguridad)**: enviar, mover, borrar o modificar correos; ejecutar o aprobar pagos.

---

## 6. Modelo de datos (SQLite/PostgreSQL)

| Tabla | Campos principales |
|-------|-------------------|
| `mailbox` | id, tipo (propio/compartido), dirección, estado de sesión |
| `folder` | id, mailbox_id, graph_id, padre_id, ruta, incluida (bool), finalidad_detectada, delta_token, última_sync |
| `message` | id, graph_id, internet_message_id, thread_id, folder_id, remitente_id, asunto, plantilla_asunto, fecha_recepción, fecha_envío, es_entrante, importancia, flag_vencimiento, tiene_adjuntos, cuerpo_texto (opcional/cifrado), hash_contenido, tipo_clasificado, confianza |
| `thread` | id, conversation_id, asunto, primer_mensaje, último_mensaje, último_es_entrante, estado_respuesta |
| `contact` | id, email, nombre, dominio, interno/externo, rol_habitual |
| `attachment_meta` | id, message_id, nombre, tipo, tamaño |
| `task` | **id, asunto, descripción, carpeta_origen, message_id (correo relacionado), thread_id, responsable, fecha_recepción, fecha_límite, prioridad, estado, última_actualización, acción_recomendada**, dedupe_key, origen_extracción (regla/LLM), confianza |
| `task_event` | id, task_id, fecha, cambio, usuario (historial) |
| `process_type` | id, nombre, estado (candidato/validado/descartado), descripción, cadencia_esperada |
| `process_instance` | id, process_type_id, referencia (factura/proveedor/período), thread_id, estado |
| `process_event` | id, instance_id, actividad, message_id, timestamp, actor_id |
| `baseline` | process_type_id, métrica (duración/volumen/transición), valor_mediana, valor_p90, muestras, actualizado |
| `alert` | id, tipo, severidad, process_instance_id/task_id, evidencia (json), estado (abierta/reconocida/falso positivo), fechas |
| `feedback` | id, objeto (tarea/alerta/proceso), valor, usuario, fecha |
| `sync_state` | folder_id, último_delta, último_error |
| `audit_log` | id, fecha, usuario, acción, objeto, detalle (sin contenido de correo) |

Reglas de integridad: `message.graph_id` y `task.dedupe_key` únicos; `task.responsable` solo puede rellenarse con evidencia (mención explícita o asignación del usuario), nunca por suposición.

Estados de tarea: `nueva → en curso → esperando tercero → hecha | descartada`, con `vencida` como estado derivado de la fecha.

---

## 7. Integraciones: Teams, Planner y notificaciones

| Integración | Valoración | Cómo | Requisitos | Cuándo |
|-------------|-----------|------|------------|--------|
| **Notificación de escritorio** (toast Windows) | Muy útil, riesgo nulo | Local, sin permisos | Ninguno | MVP |
| **Resumen diario por Teams** | Útil | Webhook de *Workflows* (Power Automate) a un canal, o Graph delegado (`ChatMessage.Send`) | Los antiguos conectores de webhook de Office 365 se están retirando a favor de Workflows **(verificar estado)**; un bot propio exige hosting público → **no recomendado en local** | Fase 6 |
| **Planner** | Opcional; duplica el gestor de tareas | Graph `planner/tasks`, `Tasks.ReadWrite` delegado, sincronización **unidireccional** app → Planner | Plan dentro de un grupo M365; aprobación de IT | Fase 7, solo si el equipo ya usa Planner |
| Resumen por email | Útil | Requiere `Mail.Send` | Rompe la regla de solo lectura | **No** hasta decidir expresamente |

Teams y Planner **escriben en sistemas externos**: aunque no tocan los correos, se tratan como fase aparte con modo "proponer y que una persona confirme".

---

## 8. Fases de desarrollo

Estimación orientativa para 1 desarrollador, a ajustar tras la fase 0.

| Fase | Contenido | Entregable verificable | Estimación |
|------|-----------|------------------------|-----------|
| **0. Validación** | Esta propuesta; confirmar con IT el registro de app/consentimiento; revisión RGPD/DPO; elegir hardware LLM | Decisiones del apartado 10 cerradas | 1 semana |
| **1. Conexión + inventario** | Login MSAL, árbol de carpetas, informe de estructura (volumen, antigüedad, remitentes top) | Informe de carpetas del buzón, sin guardar cuerpos | 1–2 semanas |
| **2. Ingesta + reglas** | Delta sync, hilos, pendientes de respuesta, vencimientos por flag/fecha, panel básico | Panel "hoy / vencido / sin respuesta" | 2–3 semanas |
| **3. Tareas con IA** | Clasificación y extracción (LLM local), deduplicación, historial de tarea, feedback | Tareas con todos los campos y confianza | 3 semanas |
| **4. Aprendizaje de procesos** | Event log, descubrimiento, validación humana, baseline, perfil de carpeta | Catálogo de procesos validado | 3–4 semanas |
| **5. Anomalías + alertas** | Ausencias, retrasos, secuencia, IBAN, duplicados, explicabilidad | Alertas con evidencia y tasa de falsos positivos medida | 3 semanas |
| **6. Notificaciones + Teams** | Toast, resumen diario, Teams | Resumen automático diario | 1–2 semanas |
| **7. Planner + automatización** | Sync a Planner, informe de candidatos a automatizar | Ahorro estimado por proceso | 2 semanas |

Criterio de paso entre fases: validación explícita por Finanzas con datos reales (no se avanza solo porque "compile").

---

## 9. Seguridad, privacidad y cumplimiento

- Solo lectura **forzada por permisos**, no solo por código.
- Sin credenciales en código ni en el repo; tokens en DPAPI; `.gitignore` para datos y cachés.
- Datos del correo = datos personales (RGPD): minimización (no guardar cuerpo si basta con campos extraídos), retención configurable, lista de carpetas excluidas, acceso solo a usuarios del dpto. **Revisar con DPO/IT.**
- Prompt injection: contenido como dato, salida del LLM validada por esquema, sin herramientas de acción.
- Ningún correo sale del equipo por defecto (LLM local).
- La app nunca ejecuta ni aprueba pagos; solo alerta.

---

## 10. Decisiones pendientes (necesito tu respuesta)

1. **IT**: ¿se puede registrar una app de cliente público (sin secreto) en Entra ID, o hay que usar Outlook COM como plan B?
2. **Buzón**: ¿personal, compartido de Finanzas o ambos? ¿Cuántos usuarios usarán la app?
3. **Outlook**: ¿clásico o "nuevo Outlook"? (condiciona el plan B).
4. **Volumen e histórico**: nº aproximado de correos y antigüedad útil (idealmente ≥12 meses).
5. **LLM**: ¿hay equipo con GPU/RAM suficiente para un modelo local, o se admite nube con anonimización?
6. **Idiomas** de los correos (es/en/otros).
7. **Procesos que ya conoces** (cierre mensual, remesas, conciliaciones, facturas de proveedor…) para sembrar el catálogo.
8. **Teams/Planner**: ¿se usan hoy en el departamento?
9. **Carpetas a excluir** por confidencialidad.

---

## 11. Próximo paso sugerido tras validar

Fase 1, solo lectura: autenticación y generación del **informe de estructura del buzón** (sin almacenar cuerpos de correo). Eso permite ajustar el resto del diseño con datos reales.
