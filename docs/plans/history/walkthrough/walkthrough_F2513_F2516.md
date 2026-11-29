<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2513-2516 (Rondas 574)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 574: Test de 6T con fecha de entrada distinta, prevalidación con simulación de cursor, fallback de fechas fijas con SujetoCarril y gate (Fases 2513–2516)

### Resumen de la Ronda
- **Fase 2513:** En `AgReparadorR6Tests.cs:1152-1180`, uso de `fechaOriginal` (`2027-02-20`) para el gen 202 garantizando que la aserción valide la reubicación a `fecha` (`2027-02-06`).
- **Fase 2514:** En `AgPlanificadorCarril.cs:417-505`, incorporación de la simulación del cursor temporal en `ValidarCapacidadOrden`, asegurando coherencia total con `AsignarCadena`.
- **Fase 2515:** En `AgPlanificadorCarril.cs:342-375`, consulta de fallback en `SujetoCarril.IniFijo/FinFijo` para fijos sin fechas explícitas ni estimadas en el gen.
- **Fase 2516:** Sincronización en `REGISTRY.md` (Wave 574, fila `R-245`, contadores `ronda: 574`, `fase: 2516`).

### Verificación de Principios (Ronda 574)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2513 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1152-1180` (Implementado) |
| F2514 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:417-505` (Implementado) |
| F2515 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:342-375` (Implementado) |
| F2516 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 282` (Implementado) |

---

