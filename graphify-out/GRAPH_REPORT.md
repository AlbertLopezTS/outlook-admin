# Graph Report - outlook-admin  (2026-12-04)

## Corpus Check
- 9 files · ~9,648 words
- Verdict: corpus is large enough that graph structure adds value.

## Summary
- 82 nodes · 110 edges · 12 communities (7 shown, 1 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 1 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `c5ce4f81`
- Run `git rev-parse HEAD` and compare to check if the graph is stale.
- Run `graphify update .` after code changes (no API cost).

## Community Hubs (Navigation)
- FinanceFlow — Análisis funcional y técnico (fase 0)
- Proyecto FinanceFlow — Gestión inteligente de Outlook
- 1. Conexión a Outlook sin API keys
- 3. Cómo analizar los correos
- Handler
- leer_outlook.ps1
- servidor.py
- README.md

## God Nodes (most connected - your core abstractions)
1. `FinanceFlow — Análisis funcional y técnico (fase 0)` - 12 edges
2. `Handler` - 10 edges
3. `config_actual()` - 8 edges
4. `sanear_config()` - 7 edges
5. `Proyecto FinanceFlow — Gestión inteligente de Outlook` - 6 edges
6. `leer_json()` - 5 edges
7. `plan_movimientos()` - 5 edges
8. `preparar_movimientos()` - 5 edges
9. `planificador()` - 5 edges
10. `1. Conexión a Outlook sin API keys` - 5 edges

## Surprising Connections (you probably didn't know these)
- `estado_publico()` --calls--> `config_actual()`  [EXTRACTED]
  src/servidor.py → src/servidor.py  _Bridges community 6 → community 4_

## Import Cycles
- None detected.

## Communities (12 total, 1 thin omitted)

### Community 0 - "FinanceFlow — Análisis funcional y técnico (fase 0)"
Cohesion: 0.15
Nodes (12): 10. Decisiones pendientes (necesito tu respuesta), 11. Próximo paso sugerido tras validar, 2.1 Árbol de carpetas, 2.2 Correos, 2. Obtener carpetas, subcarpetas y correos, 4. Arquitectura propuesta, 5. Funcionalidades (priorizadas), 6. Modelo de datos (SQLite/PostgreSQL) (+4 more)

### Community 1 - "Proyecto FinanceFlow — Gestión inteligente de Outlook"
Cohesion: 0.29
Nodes (6): Funcionalidades principales, Gestión de tareas, Metodología, Objetivo, Proyecto FinanceFlow — Gestión inteligente de Outlook, Seguridad

### Community 2 - "1. Conexión a Outlook sin API keys"
Cohesion: 0.40
Nodes (5): 1.1 Aclaración clave, 1.2 Opciones evaluadas, 1.3 Detalle de la opción recomendada (A), 1.4 Detalle del plan B (C, Outlook COM), 1. Conexión a Outlook sin API keys

### Community 3 - "3. Cómo analizar los correos"
Cohesion: 0.40
Nodes (5): 3.1 Principios, 3.2 Pipeline, 3.3 Aprender los flujos habituales (process mining ligero), 3.4 Detección de anomalías (qué significa "no sigue su comportamiento"), 3. Cómo analizar los correos

### Community 4 - "Handler"
Cohesion: 0.36
Nodes (3): BaseHTTPRequestHandler, estado_publico(), Handler

### Community 5 - "leer_outlook.ps1"
Cohesion: 0.24
Nodes (7): Cumple(), FechaDeTexto(), Nivel(), NivelFinal(), Recalc(), ToDate(), ValorCampo()

### Community 6 - "servidor.py"
Cohesion: 0.17
Nodes (19): config_actual(), entero(), intervalo(), lanzar(), leer_json(), main(), marcar_movidos(), plan_movimientos() (+11 more)

## Knowledge Gaps
- **24 isolated node(s):** `Objetivo`, `Funcionalidades principales`, `Gestión de tareas`, `Seguridad`, `Metodología` (+19 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 47 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **1 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `FinanceFlow — Análisis funcional y técnico (fase 0)` connect `FinanceFlow — Análisis funcional y técnico (fase 0)` to `1. Conexión a Outlook sin API keys`, `3. Cómo analizar los correos`?**
  _High betweenness centrality (0.064) - this node is a cross-community bridge._
- **Why does `Handler` connect `Handler` to `servidor.py`?**
  _High betweenness centrality (0.035) - this node is a cross-community bridge._
- **Why does `1. Conexión a Outlook sin API keys` connect `1. Conexión a Outlook sin API keys` to `FinanceFlow — Análisis funcional y técnico (fase 0)`?**
  _High betweenness centrality (0.024) - this node is a cross-community bridge._
- **What connects `Objetivo`, `Funcionalidades principales`, `Gestión de tareas` to the rest of the system?**
  _24 weakly-connected nodes found - possible documentation gaps or missing edges._