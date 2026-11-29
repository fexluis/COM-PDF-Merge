<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2489-2493 (Rondas 569)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 569: Prevalidación de capacidad sensible a órdenes permutados, descuento de fechas fijas, test de capacidad límite, propagación de fallo en rebalanceo y gate (Fases 2489–2493)

### Resumen de la Ronda
- **Fase 2489 (T1):** En `AgPlanificadorCarril.cs:330-405`, traslado de la prevalidación de capacidad `ValidarCapacidadOrden` dentro del ciclo de evaluación de órdenes generado por `GenerarOrdenes`, evitando descartar permutaciones factibles por reserva fija en el orden original.
- **Fase 2490 (T2):** En `AgPlanificadorCarril.cs:320-335`, descuento explícito de las fechas ocupadas por asignaturas fijas (`rangosFijosPre`) sobre el inventario de ranuras libres evaluado en la prevalidación.
- **Fase 2491 (T3):** En `AgReparadorR6Tests.cs:1020-1090`, adición de prueba unitaria `Planificar_CapacidadLimite_NoFallaAntesDeProbarOrdenes` comprobando el comportamiento ante escasez de ranuras y presencia de asignaturas fijas.
- **Fase 2492 (T4):** En `AgReparadorR6.cs:135-148`, propagación de `Motivo` y registro detallado con `LoggerHelper.Info` cuando el rebalanceo hacia `carrilDestino` resulta no factible.
- **Fase 2493 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-240`, Wave 569, Fases 2489–2493).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2489 | `AgPlanificadorCarril.cs` | Implementado |
| 2490 | `AgPlanificadorCarril.cs` | Implementado |
| 2491 | `AgReparadorR6Tests.cs` | Implementado |
| 2492 | `AgReparadorR6.cs` | Implementado |
| 2493 | `REGISTRY.md` | Implementado |

---

