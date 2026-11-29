<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2545-2548 (Rondas 582)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 582: Colisión fija y cursor en prevalidación, bloqueo aislado en test de tope, asserts de HARD en planSinMejora y gate (Fases 2545–2548)

### Resumen de la Ronda
- **Fase 2545 (T1):** En `AgPlanificadorCarril.cs:395-403, 432-488`, `ValidarCapacidadOrden` recibe `clavesFijasPre` y aplica `ColisionaConFijo(slot, clavesFijas)` junto con el avance de cursor por `FinFijo`, garantizando que la prevalidación y `AsignarCadena` descarten exactamente los mismos slots colisionantes.
- **Fase 2546 (T2):** En `AgReparadorR6Tests.cs:1194-1215`, se aísla el bloqueo en aula 12 con un único gen fijo en fecha `2027-02-01` en cohorte `OTRO-Z`, impidiendo la proliferación de 40+ pares y evitando el agotamiento de `MaxIntentos` antes de procesar a la víctima `151`.
- **Fase 2547 (T3):** En `AgReparadorR6Tests.cs:1252-1260`, se añaden aserciones explícitas de estado final ante `planSinMejora`: `res.HardPre.Should().Be(2)`, `res.HardPost.Should().Be(2)` y `res.HuboMejora.Should().BeFalse()`.
- **Fase 2548 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-253`, Wave 582, Fases 2545–2548).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2545 | `AgPlanificadorCarril.cs` | Implementado |
| 2546 | `AgReparadorR6Tests.cs` | Implementado |
| 2547 | `AgReparadorR6Tests.cs` | Implementado |
| 2548 | `REGISTRY.md` | Implementado |

---

