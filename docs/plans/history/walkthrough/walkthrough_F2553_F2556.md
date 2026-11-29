<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2553-2556 (Rondas 584)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-29

---
## Ronda 584: Bloqueo de todos los genes en sujetos parcialmente fijos, unificación de claves fijas en prevalidación/asignación, test mixto y gate (Fases 2553–2556)

### Resumen de la Ronda
- **Fase 2553:** En `AgPlanificadorCarril.cs:342-384`, obtención de claves fijas a partir de todos los genes pertenecientes a sujetos fijos (`sujetos.Where(s => s.EsFijo)`), cerrando la brecha donde un gen móvil de una asignatura fija no bloqueaba sus ranuras.
- **Fase 2554:** En `AgReparadorR6Tests.cs:1260-1325`, prueba unitaria `Planificar_SujetoParcialmenteFijo_BloqueaTodosSusGenes` verificando que un sujeto con `EsFijo=1` en 6M y `EsFijo=0` en 6T bloquea ambos horarios contra asignaciones móviles.
- **Fase 2555:** En `AgPlanificadorCarril.cs:342-402`, unificación de la instancia de `clavesFijasPre` alimentando simultáneamente el filtrado de `slotsAsignables`, la prevalidación en `ValidarCapacidadOrden` y la asignación final en `AsignarCadena`.
- **Fase 2556:** Sincronización en `REGISTRY.md` (Wave 584, fila `R-255`, contadores `ronda: 584`, `fase: 2556`).

### Verificación de Principios (Ronda 584)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2553 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:342-384` (Implementado) |
| F2554 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1260-1325` (Implementado) |
| F2555 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:342-402` (Implementado) |
| F2556 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 292` (Implementado) |

---

