<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2553-2556 (Rondas 584)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 584: Bloqueo de todos los genes en sujetos parcialmente fijos, unificación de claves fijas en prevalidación/asignación, test mixto y gate (Fases 2553–2556)

### Resumen de la Ronda
- **Fase 2553 (T1):** En `AgPlanificadorCarril.cs:342-384`, `clavesFijasPre` itera sobre `sujetos.Where(s => s.EsFijo)` y procesa todos los índices de genes de cada sujeto fijo, garantizando que si una asignatura tiene genes mixtos (uno fijo y otro con `EsFijo=0`), todos sus slots queden bloqueados en el carril.
- **Fase 2554 (T2):** En `AgReparadorR6Tests.cs:1260-1325`, se agrega el test `Planificar_SujetoParcialmenteFijo_BloqueaTodosSusGenes` validando que una asignatura móvil (202) no puede solapar el gen 6T de un sujeto (201) cuyo gen 6M es fijo.
- **Fase 2555 (T3):** En `AgPlanificadorCarril.cs:342-402`, se asegura una única fuente de verdad para `clavesFijasPre`, pasando exactamente la misma colección a `slotsAsignables`, `ValidarCapacidadOrden` y `AsignarCadena`.
- **Fase 2556 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-255`, Wave 584, Fases 2553–2556).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2553 | `AgPlanificadorCarril.cs` | Implementado |
| 2554 | `AgReparadorR6Tests.cs` | Implementado |
| 2555 | `AgPlanificadorCarril.cs` | Implementado |
| 2556 | `REGISTRY.md` | Implementado |

---

