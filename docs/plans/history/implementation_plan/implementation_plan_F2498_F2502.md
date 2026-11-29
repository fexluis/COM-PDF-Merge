<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2498-2502 (Rondas 571)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 571: Protección de libres vacíos en AsignarCadena para carril fijo, prevalidación con fijos, test de carril totalmente fijo, limpieza de sesionesPorSemana y gate (Fases 2498–2502)

### Resumen de la Ronda
- **Fase 2498 (T1):** En `AgPlanificadorCarril.cs:530-545`, guarda protectora en `AsignarCadena` ante `libres == null || libres.Count == 0`, retornando `true` si todos los sujetos son fijos y evitando excepción de índice en `libres[0]`.
- **Fase 2499 (T2):** En `AgPlanificadorCarril.cs:405-445`, discriminación de asignaturas móviles en `ValidarCapacidadOrden`, retornando `true` si no hay sujetos móviles o rechazando con `SIN_FECHAS` si hay móviles pero `slotsDisponibles` está vacío.
- **Fase 2500 (T3):** En `AgReparadorR6Tests.cs:1095-1120`, adición de prueba unitaria `Planificar_CarrilTotalmenteFijo_NoLanzaExcepcion` comprobando la estabilidad y retorno factible cuando todos los genes son fijos y consumen las fechas.
- **Fase 2501 (T4):** En `AgPlanificadorCarril.cs:355-365, 395-405`, remoción del parámetro no utilizado `sesionesPorSemana` en la signatura e invocación de `ValidarCapacidadOrden`.
- **Fase 2502 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-242`, Wave 571, Fases 2498–2502).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2498 | `AgPlanificadorCarril.cs` | Implementado |
| 2499 | `AgPlanificadorCarril.cs` | Implementado |
| 2500 | `AgReparadorR6Tests.cs` | Implementado |
| 2501 | `AgPlanificadorCarril.cs` | Implementado |
| 2502 | `REGISTRY.md` | Implementado |

---

