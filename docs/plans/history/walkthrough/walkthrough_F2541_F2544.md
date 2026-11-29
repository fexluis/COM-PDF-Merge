<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2541-2544 (Rondas 581)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-29

---
## Ronda 581: Fixture HARD>0 con mock evaluador en test planSinMejora, aislamiento cohorte OTRO-Z para victima 151 y gate (Fases 2541–2544)

### Resumen de la Ronda
- **Fase 2541:** En `AgReparadorR6Tests.cs:1240-1270`, ajuste de `ind.HardViolations = 2` y mock de `IAgEvaluadorAptitud` en el test `RepararR6_PlanFactibleSinMejora_EvaluaAptitudYRegistraDetalle`, eliminando la salida prematura de `AgReparadorR6.Ejecutar`.
- **Fase 2542:** En `AgReparadorR6Tests.cs:1240-1270`, configuración precisa del evaluador simulado para mantener `plan.Individuo.HardViolations >= actual.HardViolations`, validando invocación con Moq y el registro explícito de `planSinMejora` en `resultado.Detalle`.
- **Fase 2543:** En `AgReparadorR6Tests.cs:1150-1215`, reasignación de los genes fijos `999` a la cohorte `OTRO-Z` para evitar distorsión en la detección de pares y forzar el rebalanceo de `151`; en `AgReparadorR6.cs:125-145, 175-220`, emisión de `victima={idVictima}` en la telemetría de rebalanceo y aserción de `victima=151`.
- **Fase 2544:** Sincronización en `REGISTRY.md` (Wave 581, fila `R-252`, contadores `ronda: 581`, `fase: 2544`).

### Verificación de Principios (Ronda 581)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2541 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1240-1270` (Implementado) |
| F2542 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1240-1270` (Implementado) |
| F2543 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:125-145, 175-220`, `AgReparadorR6Tests.cs:1150-1215` (Implementado) |
| F2544 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 289` (Implementado) |

---

