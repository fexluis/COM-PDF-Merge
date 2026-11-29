<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2503-2507 (Rondas 572)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 572: Filtrado de fijos por slot fecha|franja, preservación de 6T ante fijo 6M, test mixto 6M fijo + 6T móvil, unificación de fuentes de slots y gate (Fases 2503–2507)

### Resumen de la Ronda
- **Fase 2503 (T1):** En `AgPlanificadorCarril.cs:550-625`, sustitución de rangos fijos basados en fecha completa por control de colisión granular mediante `clavesFijas` con formato `yyyyMMdd|franja`, permitiendo que una ranura 6T conviva el mismo sábado con una sesión fija 6M.
- **Fase 2504 (T2):** En `AgPlanificadorCarril.cs:342-360`, filtrado de `slotsAsignables` excluyendo únicamente las ranuras cuya combinación de fecha y franja coincide con las asignaturas fijas (`clavesFijasPre`).
- **Fase 2505 (T3):** En `AgReparadorR6Tests.cs:1120-1185`, adición de prueba unitaria `Planificar_Fijo6M_NoBloquea6TEnMismaFecha` verificando la correcta asignación de un gen móvil 6T en el mismo sábado ocupado por un gen fijo 6M.
- **Fase 2506 (T4):** En `AgPlanificadorCarril.cs:360-380, 530-555`, paso unificado de `slotsAsignables` y `clavesFijasPre` tanto a `ValidarCapacidadOrden` como a `AsignarCadena`.
- **Fase 2507 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-243`, Wave 572, Fases 2503–2507).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2503 | `AgPlanificadorCarril.cs` | Implementado |
| 2504 | `AgPlanificadorCarril.cs` | Implementado |
| 2505 | `AgReparadorR6Tests.cs` | Implementado |
| 2506 | `AgPlanificadorCarril.cs` | Implementado |
| 2507 | `REGISTRY.md` | Implementado |

---

