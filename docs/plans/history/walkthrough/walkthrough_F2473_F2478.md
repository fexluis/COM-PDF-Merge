<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2473-2478 (Rondas 566)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 566 — Retorno de motivo SIN_FECHAS ante día fuera de aula, cursor inter-sujeto con ranuras remanentes, unicidad de fechas en tests de banda, filtrado de bandas por aula y partición recalculada en rebalanceo (Fases 2473–2478)

### Resumen de la Ronda
- **Fase 2473:** En `AgPlanificadorCarril.cs:285-305`, verificación de `diasAula.Contains(dia)`, devolviendo `Motivo = "SIN_FECHAS"` si el día exigido no está habilitado en el aula.
- **Fase 2474:** En `AgPlanificadorCarril.cs:548-556`, avance del cursor inter-sujeto condicionado a la existencia de ranuras no utilizadas en la fecha (`haySlotRestante`), posibilitando coexistencia de franjas en la misma fecha calendario.
- **Fase 2475:** En `AgReparadorR6Tests.cs:880-940`, aserción de no-colisión y unicidad de fechas con `Should().OnlyHaveUniqueItems()` en los planes de `banda6M` y `banda6T`.
- **Fase 2476:** En `AgPlanificadorCarril.cs:200-220`, filtrado preventivo de días no hábiles del aula en las bandas de la partición antes de combinarlas.
- **Fase 2477:** En `AgReparadorR6.cs:115-125`, recálculo de partición y ranuras permitidas conforme al aula de destino tras rebalanceo.
- **Fase 2478:** Sincronización en `REGISTRY.md` (Wave 566, fila `R-237`).

### Verificación de Principios (Ronda 566)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2473 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:285-305` (Implementado) |
| F2474 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:548-556` (Implementado) |
| F2475 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:880-940` (Implementado) |
| F2476 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:200-220` (Implementado) |
| F2477 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:115-125` (Implementado) |
| F2478 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 274` (Implementado) |

---

