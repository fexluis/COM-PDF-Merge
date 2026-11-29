<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2484-2488 (Rondas 568)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 568: Capacidad por todas las franjas del sujeto, deducción de slots de sujetos previos, verificación exacta de 2 apariciones fecha común 6M/6T, salvaguarda de partición destino en rebalanceo y gate (Fases 2484–2488)

### Resumen de la Ronda
- **Fase 2484 (T1):** En `AgPlanificadorCarril.cs:309-328`, extracción de todas las franjas distintas requeridas por el sujeto en el día (`franjasSujeto`) en lugar de tomar únicamente el primer gen, permitiendo evaluar disponibilidad para sujetos con sesiones múltiples intradía (e.g. 6M y 6T).
- **Fase 2485 (T2):** En `AgPlanificadorCarril.cs:289-335`, seguimiento de ranuras comprometidas previamente (`usadasPrevias`), descontándolas de la disponibilidad del día (`dispFranja`) y reservándolas provisionalmente para evitar sobreconteo entre diferentes asignaturas del carril durante la pre-validación.
- **Fase 2486 (T3):** En `AgReparadorR6Tests.cs:970-985`, aserción estricta de dos apariciones exactas de `fechaComun` en el día 6 y verificación de unicidad de pares `(IdBloqueHorario, Fecha)` entre genes de franjas distintas.
- **Fase 2487 (T4):** En `AgReparadorR6.cs:124-132`, salvaguarda defensiva ante partición de destino nula o vacía (`string.IsNullOrEmpty(siguienteVentana) || ranurasDest == null || ranurasDest.Count == 0 || opcionDest == null || opcionDest.Carriles == null`), evitando excepciones en `AgPlanificadorCarril.Planificar`.
- **Fase 2488 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-239`, Wave 568, Fases 2484–2488).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2484 | `AgPlanificadorCarril.cs` | Implementado |
| 2485 | `AgPlanificadorCarril.cs` | Implementado |
| 2486 | `AgReparadorR6Tests.cs` | Implementado |
| 2487 | `AgReparadorR6.cs` | Implementado |
| 2488 | `REGISTRY.md` | Implementado |

---

