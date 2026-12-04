# Graph Report - outlook-admin  (2026-12-04)

## Corpus Check
- 8 files · ~8,355 words
- Verdict: corpus is large enough that graph structure adds value.

## Summary
- 73 nodes · 95 edges · 11 communities (6 shown, 2 thin omitted)
- Extraction: 99% EXTRACTED · 1% INFERRED · 0% AMBIGUOUS · INFERRED: 1 edges (avg confidence: 0.85)
- Token cost: 0 input · 0 output

## Graph Freshness
- Built from commit: `d81a95e0`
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
3. `sanear_config()` - 7 edges
4. `config_actual()` - 6 edges
5. `Proyecto FinanceFlow — Gestión inteligente de Outlook` - 6 edges
6. `planificador()` - 5 edges
7. `1. Conexión a Outlook sin API keys` - 5 edges
8. `3. Cómo analizar los correos` - 5 edges
9. `lanzar()` - 4 edges
10. `estado_publico()` - 4 edges

## Surprising Connections (you probably didn't know these)
- None detected - all connections are within the same source files.

## Import Cycles
- None detected.

## Communities (11 total, 2 thin omitted)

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

### Community 5 - "leer_outlook.ps1"
Cohesion: 0.27
Nodes (7): Cumple(), FechaDeTexto(), Nivel(), NivelFinal(), Recalc(), ToDate(), ValorCampo()

### Community 6 - "servidor.py"
Cohesion: 0.23
Nodes (14): config_actual(), entero(), estado_publico(), intervalo(), lanzar(), leer_json(), main(), planificador() (+6 more)

## Knowledge Gaps
- **24 isolated node(s):** `Objetivo`, `Funcionalidades principales`, `Gestión de tareas`, `Seguridad`, `Metodología` (+19 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 41 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **2 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `FinanceFlow — Análisis funcional y técnico (fase 0)` connect `FinanceFlow — Análisis funcional y técnico (fase 0)` to `1. Conexión a Outlook sin API keys`, `3. Cómo analizar los correos`?**
  _High betweenness centrality (0.081) - this node is a cross-community bridge._
- **Why does `Handler` connect `Handler` to `servidor.py`?**
  _High betweenness centrality (0.035) - this node is a cross-community bridge._
- **Why does `1. Conexión a Outlook sin API keys` connect `1. Conexión a Outlook sin API keys` to `FinanceFlow — Análisis funcional y técnico (fase 0)`?**
  _High betweenness centrality (0.031) - this node is a cross-community bridge._
- **What connects `Objetivo`, `Funcionalidades principales`, `Gestión de tareas` to the rest of the system?**
  _24 weakly-connected nodes found - possible documentation gaps or missing edges._