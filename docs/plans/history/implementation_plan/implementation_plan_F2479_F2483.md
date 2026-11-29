<!-- historico congelado - generado por .agents/tools/split-history.ps1 - commit 9522d87 - no editar -->
# implementation_plan - Fases 2479-2483 (Rondas 567)

> Indice: [../../../implementation_plan.md](../../../implementation_plan.md) - Escision: 2026-11-28

---
## Ronda 567: Filtrado integral de bandas por aula, consistencia SIN_FECHAS por franja, prueba de misma fecha 6M/6T sin colisión, descarte de carril ALT en rebalanceo y gate de verificación (Fases 2479–2483)

### Resumen de la Ronda
- **Fase 2479 (T1):** En `AgPlanificadorCarril.cs:188-229`, filtrado preventivo de toda la partición contra `diasAula` (`particionAula`), garantizando que ni `bandaUnica`, ni `bandasAfines`, ni los fallbacks incluyan días no autorizados por el aula.
- **Fase 2480 (T2):** En `AgPlanificadorCarril.cs:305-325`, evaluación de disponibilidad por ranuras y franja específica (`dispFranja`), retornando `Motivo = "SIN_FECHAS"` cuando no existen ranuras para la franja requerida en ese día en lugar de declarar `CAPACIDAD`.
- **Fase 2481 (T3):** En `AgReparadorR6Tests.cs:850-985`, aserción explícita de asignación en la misma fecha calendario (`mismaFecha = 2027-02-06`) para planes 6M y 6T, y nueva prueba `Planificar_CarrilConMismaFechaYDistintasFranjas_AsignaSinColision` comprobando que dos asignaturas con franjas 6M y 6T coexisten en el mismo carril y misma fecha sin colisión.
- **Fase 2482 (T4):** En `AgReparadorR6.cs:110-135, 400-410`, validación estricta de `carrilDestino`: si `genMovido == null` o el carril no contiene `|`, se rechaza el rebalanceo, impidiendo el uso espurio de claves dummy como `"ALT"`.
- **Fase 2483 (T5):** Sincronización del registro global de numeración en `REGISTRY.md` (fila `R-238`, Wave 567, Fases 2479–2483).

### Soporte realizado por fase

| Fase | Archivos | Estado |
|---|---|---|
| 2479 | `AgPlanificadorCarril.cs` | Implementado |
| 2480 | `AgPlanificadorCarril.cs` | Implementado |
| 2481 | `AgReparadorR6Tests.cs` | Implementado |
| 2482 | `AgReparadorR6.cs` | Implementado |
| 2483 | `REGISTRY.md` | Implementado |
|---|---|---|

---

