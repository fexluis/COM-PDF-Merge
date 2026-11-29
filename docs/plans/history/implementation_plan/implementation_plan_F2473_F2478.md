<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2473-2478 (Rondas 566)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 566: Retorno de motivo SIN_FECHAS ante día fuera de aula, cursor inter-sujeto con ranuras remanentes, unicidad de fechas en tests de banda, filtrado de bandas por aula y partición recalculada en rebalanceo (Fases 2473–2478)

### Resumen de la Ronda
- **Fase 2473 (T1):** En `AgPlanificadorCarril.cs:285-305`, verificación explícita de `diasAula.Contains(dia)`; si el día no pertenece al aula, se retorna inmediatamente `Motivo = "SIN_FECHAS"`, corrigiendo el reporte erróneo de `CAPACIDAD`.
- **Fase 2474 (T2):** En `AgPlanificadorCarril.cs:548-556`, avance condicional del cursor global entre sujetos: si la fecha máxima aún tiene slots no-usados (`!usadas.Contains(s.Clave)`), `cursor` permanece en esa fecha (`ultima`), admitiendo que asignaturas consecutivas compartan la misma fecha con distinta franja (ej. 6M y 6T).
- **Fase 2475 (T3):** En `AgReparadorR6Tests.cs:880-940`, aserción de unicidad estricta (`SelectMany(g => g.FechasGen).Should().OnlyHaveUniqueItems()`) en los planes multi-asignatura de `banda6M` y `banda6T`.
- **Fase 2476 (T4):** En `AgPlanificadorCarril.cs:200-220`, filtrado de las ranuras de cada banda por `diasAula.Contains(r.Dia)` antes de combinar bandas afines en `ranurasPermitidas`, evitando la inclusión espuria de días no hábiles del aula.
- **Fase 2477 (T5):** En `AgReparadorR6.cs:115-125`, recálculo dinámico de la partición y ranuras permitidas (`AgRanuras.PorVentana` y `AgOpcionesParticion.Resolver`) usando el aula y carril de destino (`carrilDestino`) tras el rebalanceo.
- **Fase 2478 (T6):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-237`, Wave 566, Fases 2473–2478).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2473 | `AgPlanificadorCarril.cs` | Implementado |
| 2474 | `AgPlanificadorCarril.cs` | Implementado |
| 2475 | `AgReparadorR6Tests.cs` | Implementado |
| 2476 | `AgPlanificadorCarril.cs` | Implementado |
| 2477 | `AgReparadorR6.cs` | Implementado |
| 2478 | `REGISTRY.md` | Implementado |

---

