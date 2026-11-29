<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2566-2568 (Rondas 588)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 588: Ventana acotada y bloqueo focalizado de lunes en test de tope, aserción de presupuesto de intentos y gate (Fases 2566–2568)

### Resumen de la Ronda
- **Fase 2566 (T1):** En `AgReparadorR6Tests.cs:1152-1215`, se acota la ventana del fixture a `[2027-05-01 .. 2027-05-15]` y se generan bloqueos fijos únicamente en los lunes correspondientes a la asignatura 151, impidiendo la explosión de pares de conflicto y garantizando que el rebalanceo de la víctima 151 se ejecute holgadamente dentro de `MaxIntentos`.
- **Fase 2567 (T2):** En `AgReparadorR6Tests.cs:1235-1245`, se aserta explícitamente que la reparación concluye dentro del presupuesto de búsqueda: `res.Intentos.Should().BeLessThan(AgReparadorR6.MaxIntentos)`.
- **Fase 2568 (T3):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-259`, Wave 588, Fases 2566–2568).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2566 | `AgReparadorR6Tests.cs` | Implementado |
| 2567 | `AgReparadorR6Tests.cs` | Implementado |
| 2568 | `REGISTRY.md` | Implementado |

---

