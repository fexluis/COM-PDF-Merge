<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2484-2488 (Rondas 568)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 568: Capacidad por todas las franjas del sujeto, deducción de slots de sujetos previos, verificación exacta de 2 apariciones fecha común 6M/6T, salvaguarda de partición destino en rebalanceo y gate (Fases 2484–2488)

### Resumen de la Ronda
- **Fase 2484:** En `AgPlanificadorCarril.cs:309-328`, consideración de todas las franjas del sujeto en el día (`franjasSujeto`), evitando subestimar disponibilidad cuando un sujeto combina turnos diferentes (6M y 6T).
- **Fase 2485:** En `AgPlanificadorCarril.cs:289-335`, contabilización de ranuras comprometidas previamente (`usadasPrevias`), descontándolas de la disponibilidad del día (`dispFranja`) y bloqueándolas provisionalmente para evitar sobreconteo inter-asignatura en la pre-validación.
- **Fase 2486:** En `AgReparadorR6Tests.cs:970-985`, aserción estricta de 2 apariciones de `fechaComun` en el día 6 y verificación de unicidad de `(IdBloqueHorario, Fecha)`.
- **Fase 2487:** En `AgReparadorR6.cs:124-132`, guarda de seguridad ante partición destino nula o sin ranuras en el rebalanceo.
- **Fase 2488:** Sincronización en `REGISTRY.md` (Wave 568, fila `R-239`, contadores `ronda: 568`, `fase: 2488`).

### Verificación de Principios (Ronda 568)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2484 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:309-328` (Implementado) |
| F2485 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:289-335` (Implementado) |
| F2486 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:970-985` (Implementado) |
| F2487 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:124-132` (Implementado) |
| F2488 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 276` (Implementado) |

---

