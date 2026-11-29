<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2460-2466 (Rondas 564)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 564: Separación de bandas 6M/6T en tests, selección por día y franja, cursor intradía, re-ranuración con SlotCarril y franja, respeto de días de aula y bloqueo genérico (Fases 2460–2466)

### Resumen de la Ronda
- **Fase 2460 (T1):** En `AgReparadorR6Tests.cs:811-875`, separación de la prueba de partición de catálogo en dos aserciones disyuntas por banda (`banda6M` produce bloque 61; `banda6T` produce bloque 62), corrigiendo la expectativa errónea de planificar dos bandas en un solo carril.
- **Fase 2461 (T2):** En `AgPlanificadorCarril.cs:176-200`, selección de la banda afín en `particion` haciendo coincidir día y franja horaria (`FranjaDeGen`) de los genes del carril.
- **Fase 2462 (T3):** En `AgPlanificadorCarril.cs:480-490`, fijación del cursor intra-sujeto en la misma fecha (`cursorS = fechasGen[...].Date;`) sin avanzar con `AddDays(1)`, admitiendo múltiples sesiones el mismo sábado con distinta franja.
- **Fase 2463 (T4):** En `AgReparadorR6.cs:485-560`, actualización integral de `GenerarReRanuracionParaSujeto` con `SlotCarril`, `ocupadasAlt` compuesta, ranuras con franja y resolución vía `ctx.TryGetBloque(dia, dur, franja, out bloque)`.
- **Fase 2464 (T5):** En `AgPlanificadorCarril.cs:76-95`, al proyectar fechas con `ventanaAmpliada`, intersección obligatoria con los días autorizados en el aula (`aula?.DiasVentana`); prueba unitaria `Planificar_VentanaAmpliada_RespetaDiasAula` en `AgReparadorR6Tests.cs`.
- **Fase 2465 (T6):** En `AgPlanificadorCarril.cs:200-215`, bloqueo externo genérico (`fecha|`) para asegurar que una ocupación externa sin franja bloquee cualquier ranura en esa fecha.
- **Fase 2466 (T7):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-235`, Wave 564, Fases 2460–2466).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2460 | `AgReparadorR6Tests.cs` | Implementado |
| 2461 | `AgPlanificadorCarril.cs` | Implementado |
| 2462 | `AgPlanificadorCarril.cs` | Implementado |
| 2463 | `AgReparadorR6.cs` | Implementado |
| 2464 | `AgPlanificadorCarril.cs`, `AgReparadorR6Tests.cs` | Implementado |
| 2465 | `AgPlanificadorCarril.cs` | Implementado |
| 2466 | `REGISTRY.md` | Implementado |

---

