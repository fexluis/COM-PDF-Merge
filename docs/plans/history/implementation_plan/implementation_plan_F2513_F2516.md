<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2513-2516 (Rondas 574)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 574: Test de 6T con fecha de entrada distinta, prevalidación con simulación de cursor, fallback de fechas fijas con SujetoCarril y gate (Fases 2513–2516)

### Resumen de la Ronda
- **Fase 2513 (T1):** En `AgReparadorR6Tests.cs:1152-1180`, actualización del fixture de la prueba `Planificar_Fijo6M_NoBloquea6TEnMismaFecha` usando una fecha inicial previa distinta (`2027-02-20`), asegurando que el assert `Contain(fecha)` valide la reasignación efectiva y no un estado preexistente.
- **Fase 2514 (T2):** En `AgPlanificadorCarril.cs:417-505`, actualización de `ValidarCapacidadOrden` para simular la progresión del cursor y los saltos intradía/interdía idénticos a los aplicados por `AsignarCadena`.
- **Fase 2515 (T3):** En `AgPlanificadorCarril.cs:342-375`, fallback a `SujetoCarril.IniFijo` y `FinFijo` para reconstruir las fechas del fijo cuando el gen no posee fechas explícitas ni fechas estimadas calculadas.
- **Fase 2516 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-245`, Wave 574, Fases 2513–2516).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2513 | `AgReparadorR6Tests.cs` | Implementado |
| 2514 | `AgPlanificadorCarril.cs` | Implementado |
| 2515 | `AgPlanificadorCarril.cs` | Implementado |
| 2516 | `REGISTRY.md` | Implementado |

---

