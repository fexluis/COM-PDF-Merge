<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2467-2472 (Rondas 565)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 565 — Validación estricta de carril unitario, bloqueo legacy por fecha completa, fixture con asignación de cadena, soporte multi-banda sin descarte de franja y no cambio silencioso en rebalanceo (Fases 2467–2472)

### Resumen de la Ronda
- **Fase 2467:** En `AgPlanificadorCarril.cs:62-66`, sustitución de la guarda `genesCarril.Count <= 1` por `genesCarril.Count == 0`, obligando a que carriles de 1 gen validen aula, ventana y fechas disponibles.
- **Fase 2468:** En `AgPlanificadorCarril.cs:213-225`, bloqueo legacy por fecha completa comprobando si alguna ocupación externa comienza con el prefijo de la fecha (`k.StartsWith(prefijo)`).
- **Fase 2469:** En `AgReparadorR6Tests.cs:750-770, 835-905`, extensión del fixture con asignaturas 203 y 204 para construir cadenas de 2 asignaturas por carril en `banda6M` y `banda6T`, comprobando la asignación real de `FechasGen`.
- **Fase 2470:** En `AgPlanificadorCarril.cs:182-212`, combinación de bandas afines cuando el carril contiene asignaturas de franjas disyuntas (ej. 6M y 6T), evitando el descarte de franjas.
- **Fase 2471:** En `AgReparadorR6.cs:570-588`, validación explícita que prohíbe el cambio silencioso de franja horaria en la reubicación a aula alternativa.
- **Fase 2472:** Sincronización en `REGISTRY.md` (Wave 565, fila `R-236`).

### Verificación de Principios (Ronda 565)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2467 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:62-66` (Implementado) |
| F2468 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:213-225` (Implementado) |
| F2469 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:750-770, 835-905` (Implementado) |
| F2470 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:182-212` (Implementado) |
| F2471 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:570-588` (Implementado) |
| F2472 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 273` (Implementado) |

---

