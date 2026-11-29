<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2569-2571 (Rondas 589)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 589: Acotamiento estricto de ventana 3-10 mayo y bloqueo exhaustivo de lunes, reorden de aserciones en rebalanceo y gate (Fases 2569–2571)

### Resumen de la Ronda
- **Fase 2569 (T1):** En `AgReparadorR6Tests.cs:1152-1225`, se ajusta la ventana a `[2027-05-03 .. 2027-05-10]` y se bloquean todos los lunes comprendidos en ese intervalo con genes fijos `999`, garantizando que el carril original quede con cero fechas libres para los lunes y obligando a que `151` sea rebalanceada.
- **Fase 2570 (T2):** En `AgReparadorR6Tests.cs:1245-1255`, se reordenan las aserciones para verificar prioritariamente `victima=151` y `rebalanceo carrilOrigen=` en `res.Detalle`, confirmando que el rebalanceo tuvo lugar antes de revisar el presupuesto de intentos.
- **Fase 2571 (T3):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-260`, Wave 589, Fases 2569–2571).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2569 | `AgReparadorR6Tests.cs` | Implementado |
| 2570 | `AgReparadorR6Tests.cs` | Implementado |
| 2571 | `REGISTRY.md` | Implementado |

---

