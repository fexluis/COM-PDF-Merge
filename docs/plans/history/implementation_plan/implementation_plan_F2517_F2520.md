<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2517-2520 (Rondas 575)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-29

---
## Ronda 575: Rebalanceo con ventana actual ante tope de escalera, aserción exacta de motivo SIN_FECHAS y déficit de capacidad, telemetría de fallo y gate (Fases 2517–2520)

### Resumen de la Ronda
- **Fase 2517 (T1):** En `AgReparadorR6.cs:115-140`, adopción de `ventanaDestino` (`siguienteVentana` o `ventanaCarril` cuando se alcanza el tope de escalera) y ejecución de `Planificar` sin partición de catálogo si no se resuelve partición, posibilitando el rebalanceo aun en carriles tope de escalera.
- **Fase 2518 (T2):** En `AgReparadorR6Tests.cs:1093-1100`, reemplazo de `BeOneOf` por aserción exacta `Be("SIN_FECHAS")` y verificación estricta de déficit de capacidad (`SesionesRequeridas > SesionesDisponibles`).
- **Fase 2519 (T3):** En `AgReparadorR6.cs:135-146`, preservación y logging detallado con `LoggerHelper.Info` del motivo de rechazo y sesiones cuando `planReb` no es factible.
- **Fase 2520 (T4):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-246`, Wave 575, Fases 2517–2520).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2517 | `AgReparadorR6.cs` | Implementado |
| 2518 | `AgReparadorR6Tests.cs` | Implementado |
| 2519 | `AgReparadorR6.cs` | Implementado |
| 2520 | `REGISTRY.md` | Implementado |

---

