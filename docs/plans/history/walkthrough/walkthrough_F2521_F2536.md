<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2521-2536 (Rondas 576, 577, 578, 579)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-29

---
## Ronda 576: Ventana destino extraída de carril/aula destino, rebalanceo estricto con catálogo, test de rebalanceo con día extra y gate (Fases 2521–2524)

### Resumen de la Ronda
- **Fase 2521:** En `AgReparadorR6.cs:115-135`, extracción del patrón de días desde el propio `carrilDestino` o `aulaDest.DiasVentana` para alimentar `ventanaDestino`.
- **Fase 2522:** En `AgReparadorR6.cs:128-138`, descarte del rebalanceo (`continue`) ante la ausencia de opciones de catálogo válidas (`opcionDest.Carriles == null`).
- **Fase 2523:** En `AgReparadorR6Tests.cs:1130-1160`, aserción en `RepararR6_CuandoVentanaAmpliadaInsuficiente_RebalanceaHaciaAulaAlternativa` garantizando que la asignatura rebalanceada incluye sesiones en viernes.
- **Fase 2524:** Sincronización en `REGISTRY.md` (Wave 576, fila `R-247`, contadores `ronda: 576`, `fase: 2524`).

### Verificación de Principios (Ronda 576)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2521 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:115-135` (Implementado) |
| F2522 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:128-138` (Implementado) |
| F2523 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1130-1160` (Implementado) |
| F2524 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 284` (Implementado) |

---

## Ronda 577: Fallback de partición carril único sin catálogo, test de rebalanceo a aula un día en tope de escalera, precedencia de patrón destino y gate (Fases 2525–2528)

### Resumen de la Ronda
- **Fase 2525:** En `AgReparadorR6.cs:128-148`, adopción de fallback `particionDestino = new[] { ranurasDest };` cuando `opcionDest?.Carriles == null` pero `ranurasDest` tiene ranuras válidas, evitando el descarte prematuro en destinos de un solo día.
- **Fase 2526:** En `AgReparadorR6Tests.cs`, creación de `RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia` verificando rebalanceo desde un carril en tope de escalera (`12|1,2,3,4,5`) hacia aula de un solo día (`99|LUN`).
- **Fase 2527:** En `AgReparadorR6.cs:120-125`, priorización del `patronDestino` al resolver `ventanaDestino` para evitar mezclar ranuras de días ajenos al aula de destino.
- **Fase 2528:** Sincronización en `REGISTRY.md` (Wave 577, fila `R-248`, contadores `ronda: 577`, `fase: 2528`).

### Verificación de Principios (Ronda 577)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2525 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:128-148` (Implementado) |
| F2526 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1145-1205` (Implementado) |
| F2527 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:120-125` (Implementado) |
| F2528 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 285` (Implementado) |

---

## Ronda 578: Bloqueo forzado de carril original en test tope de escalera, rebalanceo habilitado ante plan factible sin mejora, aserciones completas de patrón/orden y gate (Fases 2529–2532)

### Resumen de la Ronda
- **Fase 2529:** En `AgReparadorR6Tests.cs:1185-1215`, inserción de genes fijos bloqueando todos los lunes de aula 12 para imposibilitar la resolución en el carril original sin recurrir a rebalanceo.
- **Fase 2530:** En `AgReparadorR6.cs:105-115`, activación del rebalanceo mediante `planSinMejora` cuando el plan generado en el carril actual es factible pero no logra reducir el número de violaciones HARD.
- **Fase 2531:** En `AgReparadorR6Tests.cs:1215-1230`, aserciones estrictas validando `DiasPatron == "1"`, asignación a aula 99, fechas en lunes y orden ascendente en la asignatura rebalanceada.
- **Fase 2532:** Sincronización en `REGISTRY.md` (Wave 578, fila `R-249`, contadores `ronda: 578`, `fase: 2532`).

### Verificación de Principios (Ronda 578)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2529 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1185-1215` (Implementado) |
| F2530 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:105-115` (Implementado) |
| F2531 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1215-1230` (Implementado) |
| F2532 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 286` (Implementado) |

---

## Ronda 579: Rebalanceo fuera del bloque de fallo para planSinMejora, evaluación de candidato antes de comparar HARD, telemetría y gate (Fases 2533–2536)

### Resumen de la Ronda
- **Fase 2533:** En `AgReparadorR6.cs:76-115`, reubicación de la lógica de rebalanceo fuera del ámbito exclusivo de `if (!plan.Factible)`, habilitando rebalancear carriles factibles sin ganancia en HARD.
- **Fase 2534:** En `AgReparadorR6.cs:105-115`, invocación explícita de `evaluadorAptitud.EvaluarAptitud(plan.Individuo, ...)` previo a la evaluación de `planSinMejora`.
- **Fase 2535:** En `AgReparadorR6.cs` y `AgReparadorR6Tests.cs`, emisión del detalle de rebalanceo `resultado.Detalle.Add(...)` y comprobación con `res.Detalle.Should().Contain(d => d.Contains("rebalanceo carrilOrigen="))`.
- **Fase 2536:** Sincronización en `REGISTRY.md` (Wave 579, fila `R-250`, contadores `ronda: 579`, `fase: 2536`).

### Verificación de Principios (Ronda 579)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2533 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:76-115` (Implementado) |
| F2534 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:105-115` (Implementado) |
| F2535 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:160, AgReparadorR6Tests.cs:1215-1225` (Implementado) |
| F2536 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 287` (Implementado) |

---

