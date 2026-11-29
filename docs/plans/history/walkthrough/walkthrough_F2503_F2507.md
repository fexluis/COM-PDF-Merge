<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# walkthrough - Fases 2503-2507 (Rondas 572)

> Indice: [../../../walkthrough.md](../../../walkthrough.md) - Escision: 2026-11-28

---
## Ronda 572: Filtrado de fijos por slot fecha|franja, preservación de 6T ante fijo 6M, test mixto 6M fijo + 6T móvil, unificación de fuentes de slots y gate (Fases 2503–2507)

### Resumen de la Ronda
- **Fase 2503:** En `AgPlanificadorCarril.cs:550-625`, exclusión de fijos mediante pares clave `yyyyMMdd|franja` (`clavesFijas`), evitando que una sesión fija 6M bloquee la franja 6T del mismo día.
- **Fase 2504:** En `AgPlanificadorCarril.cs:342-360`, construcción de `slotsAsignables` filtrando por `slot.Clave` y no por fecha completa.
- **Fase 2505:** En `AgReparadorR6Tests.cs:1120-1185`, adición de prueba unitaria `Planificar_Fijo6M_NoBloquea6TEnMismaFecha` comprobando que un gen 6M fijo coexiste con un gen 6T móvil en el mismo sábado.
- **Fase 2506:** En `AgPlanificadorCarril.cs:360-380, 530-555`, paso de `slotsAsignables` y `clavesFijasPre` unificados a `AsignarCadena`.
- **Fase 2507:** Sincronización en `REGISTRY.md` (Wave 572, fila `R-243`, contadores `ronda: 572`, `fase: 2507`).

### Verificación de Principios (Ronda 572)

| Fase | Comentarios acordes | Sin abstracción extra | Sin cambios adyacentes | Solución directa | Evidencia en Disco |
|---|---|---|---|---|---|
| F2503 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:550-625` (Implementado) |
| F2504 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:342-360` (Implementado) |
| F2505 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgReparadorR6Tests.cs:1120-1185` (Implementado) |
| F2506 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `AgPlanificadorCarril.cs:360-380, 530-555` (Implementado) |
| F2507 | [X] Sí | [X] Sí | [X] Sí | [X] Sí | `REGISTRY.md:25-28, 280` (Implementado) |

---

