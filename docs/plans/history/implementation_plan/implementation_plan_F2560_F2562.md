<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2560-2562 (Rondas 586)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 586: Fixture competitivo de gen móvil con fecha bloqueada, aserción exhaustiva de inmutabilidad en 201-T y gate (Fases 2560–2562)

### Resumen de la Ronda
- **Fase 2560 (T1):** En `AgReparadorR6Tests.cs:1313-1342`, se configura `FechasGen` del gen móvil 202 con `{ fechaFijo6T, new DateTime(2027, 2, 13) }`, obligando a que compita directamente por la fecha bloqueada del gen secundario fijo y verificando que el planificador lo descarte de `fechaFijo6T` y lo asigne en la fecha alternativa.
- **Fase 2561 (T2):** En `AgReparadorR6Tests.cs:1343-1355`, se añaden aserciones estrictas de inmutabilidad sobre `gen201T`: `FechasGen.Should().Equal(fechaFijo6T)`, `FechaInicioEstimada.Should().Be(fechaFijo6T)`, `FechaFinEstimada.Should().Be(fechaFijo6T)` y `IdAula.Should().Be(15)`.
- **Fase 2562 (T3):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-257`, Wave 586, Fases 2560–2562).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2560 | `AgReparadorR6Tests.cs` | Implementado |
| 2561 | `AgReparadorR6Tests.cs` | Implementado |
| 2562 | `REGISTRY.md` | Implementado |

---

