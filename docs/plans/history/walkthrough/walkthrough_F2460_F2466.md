<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2460-2466 (Rondas 564)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 564 — Separación de bandas 6M/6T en tests, selección por día y franja, cursor intradía, re-ranuración con SlotCarril y franja, respeto de días de aula y bloqueo genérico (Fases 2460–2466)

### Resumen de la Ronda
- **Fase 2460:** En `AgReparadorR6Tests.cs:811-875`, separación de la prueba de partición de catálogo en dos aserciones disyuntas por banda (`banda6M` produce bloque 61; `banda6T` produce bloque 62), evitando esperar dos bandas dentro de un planificador de un solo carril.
- **Fase 2461:** En `AgPlanificadorCarril.cs:176-200`, selección de la banda afín en `particion` contrastando tanto día como franja horaria (`FranjaDeGen`) de los genes del carril.
- **Fase 2462:** En `AgPlanificadorCarril.cs:480-490`, fijación del cursor intra-sujeto en la misma fecha calendario (`cursorS = fechasGen[...].Date;`) sin avanzar con `AddDays(1)`, permitiendo múltiples sesiones en el mismo sábado con distinta franja.
- **Fase 2463:** En `AgReparadorR6.cs:485-560`, actualización integral de `GenerarReRanuracionParaSujeto` con `SlotCarril`, `ocupadasAlt` compuesta, ranuras con franja y resolución de bloque vía `ctx.TryGetBloque(dia, dur, franja, out bloque)`.
- **Fase 2464:** En `AgPlanificadorCarril.cs:76-95`, al proyectar fechas con `ventanaAmpliada`, intersección obligatoria con los días autorizados en el aula (`aula?.DiasVentana`), impidiendo que un aula sin apertura de jueves reciba clases ese día; se añade prueba unitaria `Planificar_VentanaAmpliada_RespetaDiasAula` en `AgReparadorR6Tests.cs`.
- **Fase 2465:** En `AgPlanificadorCarril.cs:200-215`, bloqueo externo genérico (`fecha|`) para asegurar que una ocupación externa sin franja bloquee cualquier ranura en esa fecha.
- **Fase 2466:** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-235`, Wave 564, Fases 2460–2466).

### Verificación de Principios (Ronda 564)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2460 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:811-875` (Implementado) |
| F2461 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:176-200` (Implementado) |
| F2462 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:480-490` (Implementado) |
| F2463 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:485-560` (Implementado) |
| F2464 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:76-95`, `AgReparadorR6Tests.cs` (Implementado) |
| F2465 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:200-215` (Implementado) |
| F2466 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 272` (Implementado) |

---

