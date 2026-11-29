<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2521-2536 (Rondas 576, 577, 578, 579)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 576: Ventana destino extraída de carril/aula destino, rebalanceo estricto con catálogo, test de rebalanceo con día extra y gate (Fases 2521–2524)

### Resumen de la Ronda
- **Fase 2521 (T1):** En `AgReparadorR6.cs:115-135`, determinación precisa de `ventanaDestino` extrayendo el patrón de días del carril destino (`carrilDestino.Split('|')[1]`) o recurriendo a `aulaDest.DiasVentana` antes del fallback a la ventana original, asegurando que se contemplen todos los días disponibles del aula de acogida.
- **Fase 2522 (T2):** En `AgReparadorR6.cs:128-138`, supresión del fallback permisivo sin catálogo en el rebalanceo; si `opcionDest.Carriles == null`, se emite advertencia en el log y se descarta el candidato, impidiendo asignaciones anómalas sin restricciones de franja.
- **Fase 2523 (T3):** En `AgReparadorR6Tests.cs:1130-1160`, aserción explícita en `RepararR6_CuandoVentanaAmpliadaInsuficiente_RebalanceaHaciaAulaAlternativa` de que la asignatura rebalanceada contiene sesiones en viernes (`DayOfWeek.Friday`).
- **Fase 2524 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-247`, Wave 576, Fases 2521–2524).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2521 | `AgReparadorR6.cs` | Implementado |
| 2522 | `AgReparadorR6.cs` | Implementado |
| 2523 | `AgReparadorR6Tests.cs` | Implementado |
| 2524 | `REGISTRY.md` | Implementado |

---

## Ronda 577: Fallback de partición carril único sin catálogo, test de rebalanceo a aula un día en tope de escalera, precedencia de patrón destino y gate (Fases 2525–2528)

### Resumen de la Ronda
- **Fase 2525 (T1):** En `AgReparadorR6.cs:128-148`, cuando `ranurasDest` es válido pero `opcionDest?.Carriles == null` (como ocurre con carriles destino de un solo día ej. `99|1`), en lugar de descartar el rebalanceo se utiliza como partición de una sola banda `new[] { ranurasDest }`, permitiendo que `AgPlanificadorCarril` planifique con éxito.
- **Fase 2526 (T2):** En `AgReparadorR6Tests.cs`, inclusión del test unitario `RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia` para verificar que un carril en tope de escalera (`12|1,2,3,4,5`) sin escalón adicional rebalancea eficazmente hacia un aula alternativa de un solo día (`99|LUN`).
- **Fase 2527 (T3):** En `AgReparadorR6.cs:120-125`, priorización estricta de `patronDestino` sobre la ventana escalada del carril de origen al calcular `ventanaDestino`.
- **Fase 2528 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-248`, Wave 577, Fases 2525–2528).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2525 | `AgReparadorR6.cs` | Implementado |
| 2526 | `AgReparadorR6Tests.cs` | Implementado |
| 2527 | `AgReparadorR6.cs` | Implementado |
| 2528 | `REGISTRY.md` | Implementado |

---

## Ronda 578: Bloqueo forzado de carril original en test tope de escalera, rebalanceo habilitado ante plan factible sin mejora, aserciones completas de patrón/orden y gate (Fases 2529–2532)

### Resumen de la Ronda
- **Fase 2529 (T1):** En `AgReparadorR6Tests.cs`, inserción de genes fijos en aula 12 durante todos los lunes del semestre para forzar indisponibilidad total en el carril original, garantizando que `RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia` requiera rebalanceo real hacia aula 99.
- **Fase 2530 (T2):** En `AgReparadorR6.cs:105-115`, inclusión de la condición `planSinMejora` (`plan.Factible && plan.Individuo != null && plan.Individuo.HardViolations >= actual.HardViolations`) para habilitar el intento de rebalanceo cuando la planificación local no logra reducir violaciones HARD.
- **Fase 2531 (T3):** En `AgReparadorR6Tests.cs`, incorporación de aserciones completas sobre la asignatura rebalanceada: `gen.DiasPatron.Should().Be("1")`, `gen.IdAula.Should().Be(99)`, `gen.FechasGen.Should().OnlyContain(f => f.DayOfWeek == DayOfWeek.Monday)` y `gen.FechasGen.Should().BeInAscendingOrder()`.
- **Fase 2532 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-249`, Wave 578, Fases 2529–2532).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2529 | `AgReparadorR6Tests.cs` | Implementado |
| 2530 | `AgReparadorR6.cs` | Implementado |
| 2531 | `AgReparadorR6Tests.cs` | Implementado |
| 2532 | `REGISTRY.md` | Implementado |

---

## Ronda 579: Rebalanceo fuera del bloque de fallo para planSinMejora, evaluación de candidato antes de comparar HARD, telemetría y gate (Fases 2533–2536)

### Resumen de la Ronda
- **Fase 2533 (T1):** En `AgReparadorR6.cs:76-115`, desacoplamiento del bloque de rebalanceo sacándolo del condicional `if (!plan.Factible)`, permitiendo que candidatos donde la planificación local es factible pero no reduce infracciones HARD ejecuten `IntentarRebalancearCarril`.
- **Fase 2534 (T2):** En `AgReparadorR6.cs:105-115`, evaluación forzada de la aptitud de `plan.Individuo` con `evaluadorAptitud.EvaluarAptitud` antes de evaluar la condición `planSinMejora`, asegurando que `HardViolations` refleje el cómputo real y no un valor preliminar o copiado.
- **Fase 2535 (T3):** En `AgReparadorR6.cs` y `AgReparadorR6Tests.cs`, verificación de la traza de rebalanceo `res.Detalle.Should().Contain(d => d.Contains("rebalanceo carrilOrigen="))` en `RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia` y registro de telemetría de rebalanceo exitoso en `resultado.Detalle`.
- **Fase 2536 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-250`, Wave 579, Fases 2533–2536).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2533 | `AgReparadorR6.cs` | Implementado |
| 2534 | `AgReparadorR6.cs` | Implementado |
| 2535 | `AgReparadorR6.cs`, `AgReparadorR6Tests.cs` | Implementado |
| 2536 | `REGISTRY.md` | Implementado |

---

