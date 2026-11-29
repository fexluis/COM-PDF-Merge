<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2517-2520 (Rondas 575)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-29

---
## Ronda 575: Rebalanceo con ventana actual ante tope de escalera, aserción exacta de motivo SIN_FECHAS y déficit de capacidad, telemetría de fallo y gate (Fases 2517–2520)

### Resumen de la Ronda
- **Fase 2517:** En `AgReparadorR6.cs:115-140`, resolución de `ventanaDestino` permitiendo el rebalanceo aun cuando el carril se encuentra en el tope de la escalera y no posee `siguienteVentana`.
- **Fase 2518:** En `AgReparadorR6Tests.cs:1093-1100`, aserción determinista `Be("SIN_FECHAS")` y verificación estricta de déficit de sesiones requeridas frente a disponibles.
- **Fase 2519:** En `AgReparadorR6.cs:135-146`, propagación a `resultado.Motivo` y emisión de log informativo ante rebalanceo no factible.
- **Fase 2520:** Sincronización en `REGISTRY.md` (Wave 575, fila `R-246`, contadores `ronda: 575`, `fase: 2520`).

### Verificación de Principios (Ronda 575)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2517 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:115-140` (Implementado) |
| F2518 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1093-1100` (Implementado) |
| F2519 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6.cs:135-146` (Implementado) |
| F2520 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 283` (Implementado) |

---

