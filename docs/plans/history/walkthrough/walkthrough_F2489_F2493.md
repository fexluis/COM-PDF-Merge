<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2489-2493 (Rondas 569)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 569: Prevalidación de capacidad sensible a órdenes permutados, descuento de fechas fijas, test de capacidad límite, propagación de fallo en rebalanceo y gate (Fases 2489–2493)

### Resumen de la Ronda
- **Fase 2489:** En `AgPlanificadorCarril.cs:330-405`, reubicación de la prevalidación de capacidad dentro de la iteración de órdenes de `GenerarOrdenes`, permitiendo evaluar factibilidad sin sesgo de orden inicial.
- **Fase 2490:** En `AgPlanificadorCarril.cs:320-335`, filtrado de fechas fijas (`rangosFijosPre`) sobre las ranuras disponibles previo a evaluar la capacidad por sujeto.
- **Fase 2491:** En `AgReparadorR6Tests.cs:1020-1090`, adición de prueba unitaria `Planificar_CapacidadLimite_NoFallaAntesDeProbarOrdenes` para escenarios de capacidad reducida con fijos.
- **Fase 2492:** En `AgReparadorR6.cs:135-148`, registro y propagación del motivo de fallo ante rebalanceo no factible.
- **Fase 2493:** Sincronización en `REGISTRY.md` (Wave 569, fila `R-240`, contadores `ronda: 569`, `fase: 2493`).

### Verificación de Principios (Ronda 569)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2489 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:330-405` (Implementado) |
| F2490 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:320-335` (Implementado) |
| F2491 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1020-1090` (Implementado) |
| F2492 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:135-148` (Implementado) |
| F2493 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 277` (Implementado) |

---

