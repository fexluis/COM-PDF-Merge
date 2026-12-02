# Migración V86 — Siembra y Normalización de Asignatura `CUPRO` (`id=308`)

**Fecha:** 2026-12-01  
**Rondas asociadas:** Rondas 625–629 (Fases 2721–2732)  
**Release:** `v1.6.4.57`  
**Módulos afectados:** `ConversorPDF.XLL/Academic/Infrastructure/Persistence`, `ConversorPDF.XLL/Core/Helpers`

## 1. Problema y Decisión
La asignatura `CUPRO` (`id=308`, programa `1`, semestre `X`) tenía una errata en el seed (`usuarios.sql:339`: `Curso de Profundizacón`) y no existía migración para sembrarla en vaults previos ni normalizar la errata si ya había sido sembrada.

Decisión aplicada:
- Corregir el nombre canónico a **«Curso de Profundización»** en `usuarios.sql:339`.
- Agregar `MigrationV86_SembrarAsignaturaCupoProfundizacion` (`IMigration, IMigrationTolerante`, `Version => 86`, `Aditiva => true`) para sembrar la fila cuando falte y normalizar exclusivamente `nombre` si ya existe `CUPRO` con la errata, preservando ediciones locales y materias ajenas.

## 2. Cambios Realizados
1. **Semilla (`Fase 2721`):**
   - `ConversorPDF.XLL/Academic/Infrastructure/Persistence/Sql/usuarios.sql:339`: `Curso de Profundizacón` → `Curso de Profundización`.
2. **Migración V86 y registro (`Fases 2721, 2723`):**
   - `ConversorPDF.XLL/Academic/Infrastructure/Persistence/Migrations/MigrationV86_SembrarAsignaturaCupoProfundizacion.cs`:
     - Guardas `SqliteHelper.TablaExiste` para `asignaturas` y `programas` (`NoExiste` retorna limpio; `Indeterminada` lanza `InvalidOperationException` para reintento) y existencia de `programas.id = 1`.
     - Búsqueda idempotente priorizando `(idprograma = 1 AND semestre = 'X' AND abreviatura = 'CUPRO')` sobre `id = 308` e `id = 2000308`.
     - Inserción parametrizada canónica (`id = 308`, `subunidad = ''`) si no existe.
     - Normalización exclusiva de `nombre` si `abreviatura = 'CUPRO'` (con `id = 308`, `id = 2000308` u otro `id`) contiene `Profundizacón`.
     - Si `id = 308` pertenece a otra asignatura y `CUPRO` no existe (`Fases 2725, 2728`), preserva la fila ajena e inserta `CUPRO` con el `id` de respaldo determinista `2000308` (positivo, fuera de rango autoincremental, seguro para convergencia CRDT en `asignaturas`).
     - Sin `try/catch` local (`Fase 2730`): errores transitorios SQLite y colisión doble (`308` y `2000308` ocupados → `InvalidOperationException`) se propagan a `SchemaMigrator`, que por `IMigrationTolerante.Aditiva = true` tolera el fallo sin registrar `__SchemaVersion = 86` y reintenta al siguiente arranque.
   - `ConversorPDF.XLL/Core/Helpers/SqliteHelper.cs:386-387`: registro de `new MigrationV86_SembrarAsignaturaCupoProfundizacion()`.
   - `ConversorPDF.XLL/ConversorPDF.XLL.csproj:784`: `<Compile Include>` de la migración.
3. **Pruebas unitarias (`Fases 2722, 2725, 2726, 2728, 2731, 2732`):**
   - `ConversorPDF.Tests/Academic/Infrastructure/Persistence/Migrations/MigrationV86Tests.cs` (9 casos xUnit + SQLite `:memory:` con `PRAGMA foreign_keys = ON`):
     1. `Up_WhenAsignaturaNoExiste_ShouldInsertRowWithExpectedValues`
     2. `Up_WhenExecutedTwice_ShouldKeepSingleRow`
     3. `Up_WhenProgramaMissing_ShouldNotInsertNorThrow`
     4. `Up_WhenId308BelongsToOtherSubject_ShouldPreserveExistingAndInsertCupRoWithDeterministicId`
     5. `Up_WhenExistingCupRoHasTypo_ShouldNormalizeOnlyNombre`
     6. `Up_WhenCupRoExistsWithDifferentIdAndTypo_ShouldNormalizeThatRowWithoutInserting308`
     7. `Up_WhenFallbackIdOccupiedBut308Free_ShouldInsertWith308`
     8. `Up_WhenBothIdsOccupiedAndNoCupRo_ShouldThrowWithoutInserting`
     9. `Up_WhenSchemaCheckIndeterminate_ShouldThrow`

## 3. Smoke SQL y Evidencia de Gates
```sql
SELECT id, idprograma, semestre, abreviatura, nombre, creditos, int_horaria, subunidad
FROM asignaturas WHERE abreviatura = 'CUPRO' OR id IN (308, 2000308);
```

- **Gates ejecutados en verde (`v1.6.4.57`):**
  - `scripts/verify.ps1 -Mode Build`: **PASS** (`_evidence/20261201-201521`)
  - `scripts/verify.ps1 -Mode Fast -Filter "FullyQualifiedName~MigrationV86"`: **9/9 PASS** (`_evidence/20261201-201544`)
  - `scripts/verify.ps1 -Mode Full`: **2223/2223 PASS** (`_evidence/20261201-201618`)
