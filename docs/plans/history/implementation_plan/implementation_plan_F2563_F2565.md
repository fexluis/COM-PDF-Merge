<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2563-2565 (Rondas 587)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 587: Bloqueo de todos los lunes para forzar fallo local del carril 12, aserción de colisión previa en 151 y gate (Fases 2563–2565)

### Resumen de la Ronda
- **Fase 2563 (T1):** En `AgReparadorR6Tests.cs:1194-1220`, se bloquean todos los lunes del rango semestral (`d.AddDays(7)`) en el aula 12 con genes fijos de la cohorte `OTRO-Z`, impidiendo que el carril original satisfaga localmente a `151` y forzando determinísticamente la ruta de rebalanceo hacia el aula 99.
- **Fase 2564 (T2):** En `AgReparadorR6Tests.cs:1221-1234`, se añade verificación previa al reparador asegurando que todos los lunes originales de `151` colisionan efectivamente con los slots fijos bloqueados (`fechas151.Should().OnlyContain(f => bloqueadas.Contains(f))`).
- **Fase 2565 (T3):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-258`, Wave 587, Fases 2563–2565).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2563 | `AgReparadorR6Tests.cs` | Implementado |
| 2564 | `AgReparadorR6Tests.cs` | Implementado |
| 2565 | `REGISTRY.md` | Implementado |

---

