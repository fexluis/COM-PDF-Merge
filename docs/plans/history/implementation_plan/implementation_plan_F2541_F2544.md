<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2541-2544 (Rondas 581)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 581: Fixture HARD>0 con mock evaluador en test planSinMejora, aislamiento cohorte OTRO-Z para victima 151 y gate (Fases 2541–2544)

### Resumen de la Ronda
- **Fase 2541 (T1):** En `AgReparadorR6Tests.cs:1240-1270`, se corrige el fixture de `RepararR6_PlanFactibleSinMejora_EvaluaAptitudYRegistraDetalle` fijando `ind.HardViolations = 2` y configurando un `Mock<IAgEvaluadorAptitud>` para evitar el retorno temprano `campeon.HardViolations <= 0` de `AgReparadorR6.Ejecutar`.
- **Fase 2542 (T2):** En `AgReparadorR6Tests.cs:1240-1270`, se asegura que el clon de planificación evaluado por el mock mantenga `HardViolations = 2` (`plan.Individuo.HardViolations >= actual.HardViolations`), forzando determinísticamente la rama `planSinMejora` y verificando `mockEvaluador.Verify` y `resultado.Detalle`.
- **Fase 2543 (T3):** En `AgReparadorR6Tests.cs:1150-1215`, los genes bloqueadores `999` en `RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia` se aíslan en la cohorte `Semestre = "OTRO"`, `Grupo = "Z"`, preservando el par de conflicto de `IX-A` en la víctima `151`; además en `AgReparadorR6.cs:125-145, 175-220` se retorna `IdVictima` para asertar `victima=151` en `resultado.Detalle`.
- **Fase 2544 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-252`, Wave 581, Fases 2541–2544).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2541 | `AgReparadorR6Tests.cs` | Implementado |
| 2542 | `AgReparadorR6Tests.cs` | Implementado |
| 2543 | `AgReparadorR6.cs`, `AgReparadorR6Tests.cs` | Implementado |
| 2544 | `REGISTRY.md` | Implementado |

---

