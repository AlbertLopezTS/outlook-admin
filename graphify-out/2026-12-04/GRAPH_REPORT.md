# Graph Report - outlook-admin  (2026-12-04)

## Corpus Check
- 5 files · ~7,701 words
- Verdict: corpus is large enough that graph structure adds value.

## Summary
- 63 nodes · 78 edges · 8 communities (6 shown, 1 thin omitted)
- Extraction: 100% EXTRACTED · 0% INFERRED · 0% AMBIGUOUS
- Token cost: 0 input · 0 output

## Community Hubs (Navigation)
- FinanceFlow — Análisis funcional y técnico (fase 0)
- Proyecto FinanceFlow — Gestión inteligente de Outlook
- 1. Conexión a Outlook sin API keys
- 3. Cómo analizar los correos
- Handler
- leer_outlook.ps1
- servidor.py

## God Nodes (most connected - your core abstractions)
1. `FinanceFlow — Análisis funcional y técnico (fase 0)` - 12 edges
2. `Handler` - 10 edges
3. `sanear_config()` - 6 edges
4. `Proyecto FinanceFlow — Gestión inteligente de Outlook` - 6 edges
5. `1. Conexión a Outlook sin API keys` - 5 edges
6. `3. Cómo analizar los correos` - 5 edges
7. `Nivel()` - 3 edges
8. `NivelFinal()` - 3 edges
9. `Recalc()` - 3 edges
10. `lanzar()` - 3 edges

## Surprising Connections (you probably didn't know these)
- None detected - all connections are within the same source files.

## Import Cycles
- None detected.

## Communities (8 total, 1 thin omitted)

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
Cohesion: 0.24
Nodes (8): entero(), lanzar(), leer_json(), FinanceFlow - servidor local (solo 127.0.0.1, libreria estandar, sin…, Un solo trabajo a la vez. Devuelve False si ya hay uno en marcha., Acepta solo claves conocidas y tipos validos. 'modo_escritura' no existe: nada…, sanear_config(), texto()

## Knowledge Gaps
- **23 isolated node(s):** `Objetivo`, `Funcionalidades principales`, `Gestión de tareas`, `Seguridad`, `Metodología` (+18 more)
  These have ≤1 connection - possible missing edges or undocumented components. (Counts symbols only; 36 node(s) total have ≤1 connection when file, concept and rationale nodes are included.)
- **1 thin communities (<3 nodes) omitted from report** — run `graphify query` to explore isolated nodes.

## Suggested Questions
_Questions this graph is uniquely positioned to answer:_

- **Why does `FinanceFlow — Análisis funcional y técnico (fase 0)` connect `FinanceFlow — Análisis funcional y técnico (fase 0)` to `1. Conexión a Outlook sin API keys`, `3. Cómo analizar los correos`?**
  _High betweenness centrality (0.110) - this node is a cross-community bridge._
- **Why does `1. Conexión a Outlook sin API keys` connect `1. Conexión a Outlook sin API keys` to `FinanceFlow — Análisis funcional y técnico (fase 0)`?**
  _High betweenness centrality (0.041) - this node is a cross-community bridge._
- **Why does `3. Cómo analizar los correos` connect `3. Cómo analizar los correos` to `FinanceFlow — Análisis funcional y técnico (fase 0)`?**
  _High betweenness centrality (0.041) - this node is a cross-community bridge._
- **What connects `Objetivo`, `Funcionalidades principales`, `Gestión de tareas` to the rest of the system?**
  _23 weakly-connected nodes found - possible documentation gaps or missing edges._