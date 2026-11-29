<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2498-2502 (Rondas 571)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 571: Protección de libres vacíos en AsignarCadena para carril fijo, prevalidación con fijos, test de carril totalmente fijo, limpieza de sesionesPorSemana y gate (Fases 2498–2502)

### Resumen de la Ronda
- **Fase 2498:** En `AgPlanificadorCarril.cs:530-545`, guarda ante `libres == null || libres.Count == 0`, retornando `true` si todos los sujetos son fijos y protegiendo el acceso a `libres[0]`.
- **Fase 2499:** En `AgPlanificadorCarril.cs:405-445`, control explícito de existencia de asignaturas móviles (`hayMoviles`) en `ValidarCapacidadOrden`.
- **Fase 2500:** En `AgReparadorR6Tests.cs:1095-1120`, prueba unitaria `Planificar_CarrilTotalmenteFijo_NoLanzaExcepcion` confirmando que carriles 100% fijos sin slots libres se planifican sin excepciones.
- **Fase 2501:** En `AgPlanificadorCarril.cs:355-365, 395-405`, eliminación del parámetro sin uso `sesionesPorSemana` en `ValidarCapacidadOrden`.
- **Fase 2502:** Sincronización en `REGISTRY.md` (Wave 571, fila `R-242`, contadores `ronda: 571`, `fase: 2502`).

### Verificación de Principios (Ronda 571)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2498 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:530-545` (Implementado) |
| F2499 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:405-445` (Implementado) |
| F2500 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1095-1120` (Implementado) |
| F2501 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:355-365, 395-405` (Implementado) |
| F2502 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 279` (Implementado) |

---

