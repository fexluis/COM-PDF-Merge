<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2508-2512 (Rondas 573)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 573: Bloqueo total por fijo sin franja, fallback de fechas fijas por rango, helper único ColisionaConFijo, test de fijo sin bloque y gate (Fases 2508–2512)

### Resumen de la Ronda
- **Fase 2508 (T1):** En `AgPlanificadorCarril.cs:343-370, 672-680`, manejo de fijos con franja vacía/desconocida registrando clave comodín `fecha|`, de modo que bloquea todas las franjas horarias de ese día calendario.
- **Fase 2509 (T2):** En `AgPlanificadorCarril.cs:345-360`, mecanismo de fallback para genes fijos con `FechasGen` vacío a través de la expansión del intervalo `FechaInicioEstimada` a `FechaFinEstimada`.
- **Fase 2510 (T3):** En `AgPlanificadorCarril.cs:672-680`, consolidación de la lógica de colisión en el helper estático único `ColisionaConFijo(SlotCarril slot, HashSet<string> clavesFijas)`, usado tanto para filtrar `slotsAsignables` como en `AsignarCadena`.
- **Fase 2511 (T4):** En `AgReparadorR6Tests.cs:1180-1240`, adición de prueba unitaria `Planificar_FijoSinFranja_BloqueaTodasLasFranjas` verificando que un gen fijo con `IdBloqueHorario=0` agote todas las ranuras del día para asignaturas móviles.
- **Fase 2512 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-244`, Wave 573, Fases 2508–2512).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2508 | `AgPlanificadorCarril.cs` | Implementado |
| 2509 | `AgPlanificadorCarril.cs` | Implementado |
| 2510 | `AgPlanificadorCarril.cs` | Implementado |
| 2511 | `AgReparadorR6Tests.cs` | Implementado |
| 2512 | `REGISTRY.md` | Implementado |

---

