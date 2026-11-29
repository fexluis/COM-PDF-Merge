<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2563-2565 (Rondas 587)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-29

---
## Ronda 587: Bloqueo de todos los lunes para forzar fallo local del carril 12, aserción de colisión previa en 151 y gate (Fases 2563–2565)

### Resumen de la Ronda
- **Fase 2563:** En `AgReparadorR6Tests.cs:1194-1220`, ocupación fija de todos los lunes en aula 12 con genes fijos `OTRO-Z`, agotando la capacidad local de días lunes y forzando rebalanceo de `151`.
- **Fase 2564:** En `AgReparadorR6Tests.cs:1221-1234`, aserción explícita de precondición confirmando que las fechas lunes de `151` están incluidas en el conjunto de fechas bloqueadas.
- **Fase 2565:** Sincronización en `REGISTRY.md` (Wave 587, fila `R-258`, contadores `ronda: 587`, `fase: 2565`).

### Verificación de Principios (Ronda 587)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2563 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1194-1220` (Implementado) |
| F2564 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1221-1234` (Implementado) |
| F2565 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 295` (Implementado) |

---

