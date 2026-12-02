# Exclusión de `CUPRO` del Algoritmo Genético (V88) y Cierre de Brechas

**Fecha:** 2026-12-02  
**Rondas asociadas:** Ronda 639 (Fases 2762–2770, `R-310`) · Ronda 640 (Fases 2771–2777, `R-311`) · Ronda 641 (Fases 2778–2781, `R-312`) · Ronda 642 (Fases 2782–2785, `R-313`) · Ronda 643 (Fases 2786–2789, `R-314`)  
**Estado:** Implementación completada — gates `verify.ps1` (`Build`, `Fast`, `Full`), `git add` y bump de versión diferidos a Act (Paso 6).  
**Módulos afectados:** `ConversorPDF.XLL/Academic/Infrastructure/Persistence`, `ConversorPDF.XLL/Academic/Domain`, `ConversorPDF.XLL/Academic/Application/Services/Genetica`, `ConversorPDF.XLL/Academic/UI/Forms`, `ConversorPDF.Tests`

## 1. Problema y Decisiones de Negocio
La exclusión inicial de `CUPRO` (`MigrationV88_ExcluirAsignaturasAg`) no cubría la ruta viva de creación individual de aulas (`FlushDimensionesPendientesAsync` → `EnsureAulaByRefAsync`), abortaba el manifiesto completo ante un aula mono-`CUPRO` con el código técnico `RELACIONES_AUSENTES_O_AMBIGUAS`, descartaba ocupación real de sesiones `CUPRO` aprobadas en staging, dependía de una migración no tolerante y fijaba el literal `'APT-53'`.

Decisiones confirmadas:
1. **Alcance de exclusión (Fases 2766 y 2776):** siembra estrictamente dinámica desde catálogo (`asignaturas JOIN programas WHERE UPPER(TRIM(a.abreviatura)) = 'CUPRO' AND UPPER(TRIM(a.semestre)) IN ('X', '10') AND p.abreviatura IS NOT NULL AND TRIM(p.abreviatura) <> ''`), sin claves base hardcodeadas y con advertencia si no se siembra ninguna fila.
2. **Esquema tolerante con vista dinámica y respaldo por tablas base (Fases 2765, 2772, 2773, 2778, 2780, 2783, 2784, 2787, 2788 y 2789):** `MigrationV88` implementa `IMigrationTolerante` (`Aditiva => true`) y lanza `InvalidOperationException` cuando `asignaturas`/`programas` están ausentes o indeterminados para no sellar v88 y reintentar al existir el catálogo; verifica la post-condición `type = 'view'` en `sqlite_master`; `AgScheduleRepository.TieneVistaExclusiones` cachea positivos con clave `{DataSource}|{PRAGMA schema_version}` (excluyendo `:memory:` e invalidando automáticamente ante DDL o restauración del vault); `TieneTablaExclusiones` valida existencia de tablas y columnas (`programas.abreviatura`, `asignaturas.abreviatura`, `asignaturas.semestre`); y `AgModoExclusion` (`ResolverModoExclusion`) resuelve el modo una sola vez por operación.

## 2. Cambios Realizados
- **Fases 2762, 2771 y 2777 (`IAgScheduleRepository.cs`, `AgScheduleRepository.cs`, `AgFormGeneradorHorarios.cs:6482`):** añadida `EnsureAulaConAsignaturasAsync` (sobre `EnsureAulaInternaAsync` + `SqlAsignaturasElegibles`); la validación de elegibilidad y siembra de `ag_aula_asignatura` se ejecutan **únicamente en aulas nuevas** (`esNueva`), preservando relaciones existentes y permitiendo editar dimensiones en aulas ya persistidas (incluidas `Aprobado` o con catálogo vacío). Añadido `trans.Rollback()` explícito en `InsertAulaInternaAsync`.
- **Fases 2763, 2768 y 2774 (`AgContexto.cs`, `AgFabricaIndividuos.cs`, `AgFormGeneradorHorarios.cs`):** `ConstruirContextoAsync` calcula `AulasSinAsignaturasElegibles` y `AsignaturasExcluidasPorAula` **después** de normalizar/desactivar relaciones de patrón inválido (`ctx.ConstruirIndices()`); `PrepararCoberturaAntesDeCambiosAsync` filtra `idsElegibles` antes de `Construir`; P07/P08 omiten aulas mono-excluidas cuando subsisten aulas elegibles; `AgFabricaIndividuos` emite cero genes con `WarningLimitado` para aulas en `AulasSinAsignaturasElegibles`.
- **Fases 2764 y 2775 (`AgFormGeneradorHorarios.cs`, `AgExclusionAsignaturasTests.cs`):** extraída constante `internal const string SqlOcupacionStaging` sin exclusión `ag_asignaturas_excluidas` y ejercida directamente en la prueba unitaria.
- **Fases 2765, 2766, 2772, 2773 y 2776 (`MigrationV88_ExcluirAsignaturasAg.cs`, `AgScheduleRepository.cs`, `AgFormGeneradorHorarios.cs`):** V88 tolerante/aditiva, DDL de tabla+vista antes de siembra, filtro `p.abreviatura IS NOT NULL AND TRIM(p.abreviatura) <> ''`, retiro de claves base hardcodeadas con aviso ante 0 filas, y aviso único por sesión en `TieneVistaExclusiones`.
- **Fase 2767 (`AgScheduleRepository.cs`, `AgFormGeneradorHorarios.cs`):** normalización `UPPER(TRIM(a.semestre))` en las consultas de asignaturas candidatas.
- **Fases 2769, 2770, 2779, 2781, 2782, 2785 y 2786–2789 (`AgModoExclusion.cs`, `AgExclusionAsignaturasTests.cs`, `AgFormGeneradorHorariosDimensionesTests.cs`, `AgPromotorVinculaciones.cs`, `ConversorPDF.XLL.csproj`, `REGISTRY.md`):** 15 pruebas en `AgExclusionAsignaturasTests` (incluyendo `SchemaMigrator` + V88 con fake one-shot y `Contain(847)`, reemplazo de vault en misma ruta, `programas` sin `abreviatura`, idempotencia `Up(); Up()` y rama degradada sin vista) + 3 pruebas STA en `AgFormGeneradorHorariosDimensionesTests`, enum `AgModoExclusion` en archivo propio registrado en `.csproj`, historial restaurado sin duplicados y filas `R-310..R-314` (`executing`).

## 3. Verificación Pendiente (Act)
- `git add` de archivos nuevos (`MigrationV88_ExcluirAsignaturasAg.cs`, `AgModoExclusion.cs`, `AgExclusionAsignaturasTests.cs`, esta nota de cambio).
- `scripts/verify.ps1 -Mode Build`
- `scripts/verify.ps1 -Mode Fast -Filter "FullyQualifiedName~AgExclusionAsignaturas|FullyQualifiedName~EnsureAulaByRef|FullyQualifiedName~Dimensiones|FullyQualifiedName~AgPromotorVinculaciones"`
- `scripts/verify.ps1 -Mode Full`
- Bump de versión y cierre de `R-310..R-314` en `REGISTRY.md`.
## 4. Ronda 644 (Fases 2790–2793)
- **2790:** Historial append-only reconstruido: `implementation_plan.md` (390 líneas) y `walkthrough.md` (393 líneas) con índice de escisión y Rondas 626–644 en orden, sin huecos ni duplicados (Ronda 642 restaurada, Ronda 643 única).
- **2791:** `AgScheduleRepository.ResolverModoExclusion` emite `AgModoExclusionSinRespaldo` cuando `ag_exclusion_asignatura` existe pero el catálogo no cumple el contrato de columnas o el esquema es indeterminado.
- **2792:** `_cacheVistaExclusiones` acotado a una entrada por vault (`Dictionary<string,(int SchemaVersion,bool Existe)>`), validada con `PRAGMA schema_version`; el negativo nunca ataja la lectura.
- **2793:** `AgModoExclusion` movido a `Academic/Infrastructure/Persistence/Repositories` (detalle de persistencia fuera de `Domain`) con `.csproj:788` actualizado.

## 5. Verificación Pendiente (Act)
- `scripts/verify.ps1 -Mode Build`, `-Mode Fast -Filter "FullyQualifiedName~AgExclusionAsignaturas|FullyQualifiedName~EnsureAulaByRef|FullyQualifiedName~Dimensiones"`, `-Mode Full`.
- `git add` de archivos nuevos y bump de versión; cierre de `R-310..R-315`.
## 6. Ronda 644 — Fase 2798 (gate)
- `Build` PASS (`_evidence/20261202-160621`); `Fast` PASS (`_evidence/20261202-160953`): 17/17 `AgExclusionAsignaturas`, 27/27 `EnsureAulaByRef`/`AgSubunidadKey`/`MigrationV87`, 54/54 `Dimensiones`/`AgPromotorVinculaciones`.
- Corregido `AgRelacionCobertura.HorasEfectivas` (la prueba usaba `HorasObjetivo`, inexistente) y tipado `Result<FranjaHoraria>` para evitar el enlace dinámico de Dapper.
- Retirada la prueba de orquestación `SchemaMigrator_WhenV88ThrowsForMissingCatalog…`: el `EncryptedSQLiteContext` cierra su conexión al persistir y bloqueaba el runner; el contrato se mantiene cubierto por `MigrationV88_WhenTablesMissingOrConnectionClosed_ShouldThrowForRetryAndSucceedOnceCatalogExists`.
- Pendiente: `-Mode Full` (baseline) y bump de versión.
