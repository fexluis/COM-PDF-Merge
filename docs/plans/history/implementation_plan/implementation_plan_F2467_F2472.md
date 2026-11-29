<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2467-2472 (Rondas 565)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 565: Validación estricta de carril unitario, bloqueo legacy por fecha completa, fixture con asignación de cadena, soporte multi-banda sin descarte de franja y no cambio silencioso en rebalanceo (Fases 2467–2472)

### Resumen de la Ronda
- **Fase 2467 (T1):** En `AgPlanificadorCarril.cs:62-66`, sustitución de la guarda permisiva `genesCarril.Count <= 1` por `genesCarril.Count == 0`, obligando a que los carriles de un solo gen se sometan a la validación completa de días de aula, ventana ampliada y disponibilidad de fechas.
- **Fase 2468 (T2):** En `AgPlanificadorCarril.cs:213-225`, en carriles legacy (`ranurasPermitidas == null`), comprobación de ocupación externa mediante coincidencia de prefijo de fecha (`k.StartsWith(prefijo)`), bloqueando el día completo ante cualquier reserva externa sin importar su franja.
- **Fase 2469 (T3):** En `AgReparadorR6Tests.cs:750-770, 835-905`, extensión del fixture de prueba con asignaturas adicionales (203 y 204), construyendo cadenas reales de 2 asignaturas por carril para `banda6M` y `banda6T`, garantizando que `AsignarCadena` se ejecute y asigne fechas válidas.
- **Fase 2470 (T4):** En `AgPlanificadorCarril.cs:182-212`, resolución multi-banda cuando el carril contiene asignaturas en distintas bandas de la partición (ej. `6M` y `6T`), combinando las ranuras de todas las bandas afines en `ranurasPermitidas` para no descartar silenciosamente ninguna franja.
- **Fase 2471 (T5):** En `AgReparadorR6.cs:570-588`, validación contractual en reubicación a aula alternativa que prohíbe el cambio silencioso de franja horaria (`franjaFinal == franjaPreferida` y `bloque.Franja == franjaPreferida`).
- **Fase 2472 (T6):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-236`, Wave 565, Fases 2467–2472).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2467 | `AgPlanificadorCarril.cs` | Implementado |
| 2468 | `AgPlanificadorCarril.cs` | Implementado |
| 2469 | `AgReparadorR6Tests.cs` | Implementado |
| 2470 | `AgPlanificadorCarril.cs` | Implementado |
| 2471 | `AgReparadorR6.cs` | Implementado |
| 2472 | `REGISTRY.md` | Implementado |

---

