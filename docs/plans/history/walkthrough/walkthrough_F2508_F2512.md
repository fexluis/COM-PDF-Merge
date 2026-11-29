<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2508-2512 (Rondas 573)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 573: Bloqueo total por fijo sin franja, fallback de fechas fijas por rango, helper único ColisionaConFijo, test de fijo sin bloque y gate (Fases 2508–2512)

### Resumen de la Ronda
- **Fase 2508:** En `AgPlanificadorCarril.cs:343-370, 672-680`, registro de clave `fecha|` para fijos sin franja, asegurando que un fijo sin bloque o franja bloquee todas las sesiones del día.
- **Fase 2509:** En `AgPlanificadorCarril.cs:345-360`, fallback expandiendo `FechaInicioEstimada..FechaFinEstimada` cuando `FechasGen` esté vacío en un fijo.
- **Fase 2510:** En `AgPlanificadorCarril.cs:672-680`, introducción del método helper `ColisionaConFijo(SlotCarril slot, HashSet<string> clavesFijas)` compartido.
- **Fase 2511:** En `AgReparadorR6Tests.cs:1180-1240`, test `Planificar_FijoSinFranja_BloqueaTodasLasFranjas` validando que fijos sin franja no permitan asignar slots en ninguna franja del día.
- **Fase 2512:** Sincronización en `REGISTRY.md` (Wave 573, fila `R-244`, contadores `ronda: 573`, `fase: 2512`).

### Verificación de Principios (Ronda 573)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2508 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:343-370, 672-680` (Implementado) |
| F2509 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:345-360` (Implementado) |
| F2510 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:672-680` (Implementado) |
| F2511 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1180-1240` (Implementado) |
| F2512 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 281` (Implementado) |

---

