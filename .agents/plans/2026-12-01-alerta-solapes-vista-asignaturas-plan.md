# Plan: Alerta roja de solapes y blindaje azul de «Plataforma» en vista por asignaturas (Ronda 610–619)

**Generado**: 2026-12-01 · **Estado**: closed

## Execution envelope
- branch: main
- workspace: C:\Users\USUARIO\OneDrive - Escuela Superior de Administración Publica\Antigravity\ConversorPDFv1.6.3.72
- preflight: powershell -ExecutionPolicy Bypass -File scripts/preflight.ps1 -Workspace . -Plan ".agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md" -AllowOneDrive
- baseline: tests/baseline/test_baseline.txt
- verify: powershell -ExecutionPolicy Bypass -File scripts/verify.ps1 -Mode Full
- build_gate: serializado
- max_parallel_writers: 1
- no_push: true
- stop_conditions:
  - Acción destructiva no reversible sin respaldo
  - Violación de seguridad o datos
  - Plan en estado irrecuperable
- numbering:
  - registry: .agents/plans/REGISTRY.md
  - registry_row: R-281
  - ronda_base: 610
  - fase_base: 2664
  - waves: 10
  - tasks: 42

---

## Mapeo de Olas y Rondas

| Wave | Ronda | Tasks / Fases |
|---|---|---|
| Wave 610 | Ronda 610 | T1..T6 (Fase 2664–2669) |
| Wave 611 | Ronda 611 | T7..T14 (Fase 2670–2677) |
| Wave 612 | Ronda 612 | T15..T18 (Fase 2678–2681) |
| Wave 613 | Ronda 613 | T19..T23 (Fase 2682–2686) |
| Wave 614 | Ronda 614 | T24..T26 (Fase 2687–2689) |
| Wave 615 | Ronda 615 | T27..T30 (Fase 2690–2693) |
| Wave 616 | Ronda 616 | T31..T34 (Fase 2694–2697) |
| Wave 617 | Ronda 617 | T35..T37 (Fase 2698–2700) |
| Wave 618 | Ronda 618 | T38..T40 (Fase 2701–2703) |
| Wave 619 | Ronda 619 | T41..T42 (Fase 2704–2706) |

---

## Tasks

### T1: Tipos de dominio y registro en `.csproj`
- **id**: T1
- **fase**: 2664
- **depends_on**: []
- **location**: ConversorPDF.XLL/Academic/Domain/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Domain/Enums/TipoSolapeSesion.cs`
  - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs`
  - `ConversorPDF.XLL/ConversorPDF.XLL.csproj`
- **descripción**: Crear `[Flags] TipoSolapeSesion` y `SolapeSesionInfo` (un tipo por archivo) y registrar los 3 archivos nuevos en `ConversorPDF.XLL.csproj`.

### T2: Suite unitaria `SesionSolapeAnalyzerTests`
- **id**: T2
- **fase**: 2665
- **depends_on**: [T1]
- **location**: ConversorPDF.Tests/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Cubrir solapes de cohorte, salón físico (`IdAula > 0`), `Ambos`, exención bilateral Plataforma/legados, control negativo `Mixta`, `null`/desconocida, multi-corrida, horario ilegible y clave Plataforma con lista vacía (15 casos base xUnit).

### T3: Servicio puro `SesionSolapeAnalyzer`
- **id**: T3
- **fase**: 2666
- **depends_on**: [T1]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
- **descripción**: Implementar analizador puro/estático con Regla 0 bilateral Plataforma, `ClaveCohorte` sin modalidad, `MismoSalon`/`Ambos` solo si `IdAula > 0` y sobrecarga con contador.

### T4: Alertas rojas y blindaje azul en `FormVerVinculaciones`
- **id**: T4
- **fase**: 2667
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
- **descripción**: Integrar `SesionSolapeAnalyzer` en `ConstruirArbolPorAsignaturas()` (`internal`), pintar Nivel 2/3 en rojo solo en sesiones no-Plataforma, blindar estilo azul Plataforma en `CrearNodoSesion(..., solapes = null)`, agregar `ObtenerDetalleSolape` y exponer `ResumenTexto`.

### T5: Suite UI STA `FormVerVinculacionesSolapesTests`
- **id**: T5
- **fase**: 2668
- **depends_on**: [T4]
- **location**: ConversorPDF.Tests/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Validar en MSTest + STA (`AgModoDatos.Determinista`, SQLite `:memory:`) alerta roja + tooltip, colores por defecto, blindaje azul en Plataforma, ausencia de alertas Plataforma vs Presencial y resumen en `lblTotal`.

### T6: Nota de cambio y gate inicial
- **id**: T6
- **fase**: 2669
- **depends_on**: [T2, T5]
- **location**: docs/articles/changes/
- **files_lock**:
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Documentar contrato funcional, resoluciones y límites.

### T7: Acotar Regla 3 solo a `MismaCohorte`
- **id**: T7
- **fase**: 2670
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Permitir detección de `MismoSalon` para misma asignatura+cohorte compartiendo `IdAula > 0` + test de regresión.

### T8: Eliminar clave falsa `COHORTE:...` en `SalonContraparte`
- **id**: T8
- **fase**: 2671
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Retornar `string.Empty` en `ConstruirClaveSalon` cuando `IdAula <= 0`, actualizar XML doc y Test #1.

### T9: Blindar identidad de sesión (`IdSesion > 0`)
- **id**: T9
- **fase**: 2672
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Excluir filas con `IdSesion <= 0` del diccionario resultado y del emparejamiento; añadir `ReferenceEquals` y test de regresión.

### T10: Separar contadores `sesionesSinHorarioLegible` y `sesionesSinFecha`
- **id**: T10
- **fase**: 2673
- **depends_on**: [T3, T4]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Exponer ambos contadores por separado en `Analizar`, `lblTotal`, log y Tests #12/#15.

### T11: Incorporar `IdPrograma` en `ClaveCohorte`
- **id**: T11
- **fase**: 2674
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Priorizar `IdPrograma > 0` sobre texto en `ConstruirClaveCohorte` + test de programas distintos con igual abreviatura.

### T12: Agrupar por clave `(Fecha, ClaveCohorte)` y `(Fecha, ClaveSalon)`
- **id**: T12
- **fase**: 2675
- **depends_on**: [T7, T8, T9, T11]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
- **descripción**: Reemplazar doble bucle plano por día por agrupación por cohorte y salón con fusión `tipo |=` por par canónico `(IdMenor, IdMayor)`.

### T13: Limpiar estado de solapes al cambiar de vista
- **id**: T13
- **fase**: 2676
- **depends_on**: [T4]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
- **descripción**: Limpiar `_solapesPorSesion` y contadores al inicio de `ConstruirArbol()` antes del despacho de vista.

### T14: Materializar plan file y estado `executing` en `REGISTRY.md`
- **id**: T14
- **fase**: 2677
- **depends_on**: [T6, T7, T8, T9, T10, T11, T12, T13]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Crear plan formal y mantener `executing` hasta completar gates `verify.ps1` + `_evidence/`.

### T15: Validar dimensiones mínimas y retirar `Subunidad` en `ClaveCohorte`
- **id**: T15
- **fase**: 2678
- **depends_on**: [T11, T12]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Retornar `null` en `ConstruirClaveCohorte` si faltan `Semestre` o `SedeCiudad`, omitir claves vacías al agrupar cohorte, retirar `Subunidad` de la clave, usar `CultureInfo.InvariantCulture` y añadir test de regresión.

### T16: Contar sesiones distintas en `_sesionesConSolape`
- **id**: T16
- **fase**: 2679
- **depends_on**: [T4, T13]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
- **descripción**: Calcular `_sesionesConSolape` mediante `.Select(s => s.IdSesion).Distinct().Count()` para evitar inflación por filas duplicadas.

### T17: Orden determinista en `ObtenerDetalleSolape`
- **id**: T17
- **fase**: 2680
- **depends_on**: [T4]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs`
- **descripción**: Ordenar contrapartes por `(Fecha, IdSesionContraparte)` y grupos de salón por `Key` (`StringComparer.Ordinal`).

### T18: Completar plan T7–T18 y preparar gate final con evidencia
- **id**: T18
- **fase**: 2681
- **depends_on**: [T14, T15, T16, T17]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Dar de alta `T7..T18` (`Fases 2670–2681`) en el plan con `files_lock` real.

### T19: `IdSede` en `SesionListItem` y clave de cohorte por `IdSede`
- **id**: T19
- **fase**: 2682
- **depends_on**: [T15]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Domain/Models/SesionListItem.cs`
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Exponer `IdSede` en `SesionListItem` (ya proyectado en `vw_SesionesDetalle`/`vw_AgSesionesDetalle`), priorizar `IdSede > 0` sobre `SedeCiudad` en `ConstruirClaveCohorte` + test de regresión.

### T20: Exponer contador `sesionesSinCohorte`
- **id**: T20
- **fase**: 2683
- **depends_on**: [T10, T15]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Añadir `out int sesionesSinCohorte` en `Analizar`, mostrarlo en `lblTotal` y log, y asertarlo en tests xUnit.

### T21: Formato `InvariantCulture` en `ConstruirClaveSalon`
- **id**: T21
- **fase**: 2684
- **depends_on**: [T8]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
- **descripción**: Formatear `IdAula` en `ConstruirClaveSalon` con `CultureInfo.InvariantCulture`.

### T22: Conteo distinto por `IdSesion` en badge nivel 2
- **id**: T22
- **fase**: 2685
- **depends_on**: [T16]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
- **descripción**: Calcular `solapesEnAsignatura` mediante `.Select(s => s.IdSesion).Distinct().Count()`.

### T23: Gate `verify.ps1` + `_evidence/` Wave 613
- **id**: T23
- **fase**: 2686
- **depends_on**: [T19, T20, T21, T22]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/REGISTRY.md`
- **descripción**: Gate `Build`/`Fast`/`Full` + `_evidence/` (pendiente de ejecución fuera de `/ronda-review` Paso 6).

### T24: Agrupar nivel 2 incluyendo `ProgramaAbreviatura`
- **id**: T24
- **fase**: 2687
- **depends_on**: [T22]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Incorporar `ProgramaAbreviatura` en la clave y orden de nivel 2 de `ConstruirArbolPorAsignaturas`, añadir abreviatura al título si no es vacía y agregar test STA de dos programas separados.

### T25: Cabecera de cohorte en tooltip por dimensiones de contraparte
- **id**: T25
- **fase**: 2688
- **depends_on**: [T17]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs`
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Añadir `ProgramaContraparte` en `SolapeSesionInfo`, poblarlo en `CrearDetalleContraparte` y agrupar `solapesCohorte` en `ObtenerDetalleSolape` por `(SemestreContraparte, SedeContraparte, ProgramaContraparte)` ordenados ordinalmente.

### T26: Sincronizar `REGISTRY.md` (`R-284`, `R-285`) y gate final
- **id**: T26
- **fase**: 2689
- **depends_on**: [T23, T24, T25]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Alinear §2/§3 de `REGISTRY.md` (`ronda` 614, `fase` 2689).

### T27: Validar `programaKey` no vacío en `ConstruirClaveCohorte`
- **id**: T27
- **fase**: 2690
- **depends_on**: [T20]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Retornar `null` en `ConstruirClaveCohorte` si `programaKey` es vacío (contabilizado en `sesionesSinCohorte`) + test de regresión.

### T28: Desambiguar sedes homónimas en tooltip mediante `IdSedeContraparte`
- **id**: T28
- **fase**: 2691
- **depends_on**: [T19, T25]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs`
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Añadir `IdSedeContraparte` a `SolapeSesionInfo`, poblarlo en `CrearDetalleContraparte` e incluirlo en agrupación, orden y rótulo `(#IdSede)` (cuando `> 0`) en `ObtenerDetalleSolape`.

### T29: Agrupar nivel 2 por `IdPrograma` (respaldo textual) sin etiqueta en la clave
- **id**: T29
- **fase**: 2692
- **depends_on**: [T24]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Usar `ProgramaKey` (`IdPrograma` con respaldo textual) en el `GroupBy` de nivel 2 y derivar `programaEtiqueta` del grupo + test STA.

### T30: Gate final `verify.ps1` + `_evidence/` Wave 615
- **id**: T30
- **fase**: 2693
- **depends_on**: [T26, T27, T28, T29]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Gate diferido a Wave 616.

### T31: Exigir `IdPrograma > 0` estricto en `ConstruirClaveCohorte`
- **id**: T31
- **fase**: 2694
- **depends_on**: [T27]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Retornar `null` en `ConstruirClaveCohorte` si `IdPrograma <= 0` evitando claves mixtas id/texto; ajustar helpers de tests (`idPrograma = 1`) y añadir test `IdPrograma` 50 vs 0 (`sinCohorte == 1`).

### T32: Composición dinámica sin separadores colgantes en `ObtenerDetalleSolape`
- **id**: T32
- **fase**: 2695
- **depends_on**: [T28]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Filtrar segmentos vacíos en la cabecera de cohorte (`Semestre`, `Sede`, `#IdSede`, `Programa`) unidos por `" | "`.

### T33: Auto-expandir únicamente ramas nivel 2 con solape (`ExpandirRamasConSolape`)
- **id**: T33
- **fase**: 2696
- **depends_on**: [T29]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Invocar `ExpandirRamasConSolape()` tras `ExpandirHastaNivel(1)` cuando `_sesionesConSolape > 0`, manteniendo ramas sin solape colapsadas + test STA.

### T34: Gate final serializado Wave 616
- **id**: T34
- **fase**: 2697
- **depends_on**: [T30, T31, T32, T33]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Gate diferido a Wave 617.

### T35: Exigir `IdSede > 0` estricto en `ConstruirClaveCohorte`
- **id**: T35
- **fase**: 2698
- **depends_on**: [T31]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Retornar `null` en `ConstruirClaveCohorte` si `IdSede <= 0` en simetría con `IdPrograma > 0`; ajustar helpers (`idSede = 1`) y añadir test `IdSede` 17 vs 0 (`sinCohorte == 1`).

### T36: Desambiguar asignatura por `AsignaturaCodMateria` en `EsMismaAsignatura`
- **id**: T36
- **fase**: 2699
- **depends_on**: [T3]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Evaluar `AsignaturaCodMateria` normalizado antes de caer a `AsignaturaNombre` + test cubriendo mismo nombre con códigos distintos (alerta) y nombres distintos con mismo código (sin alerta).

### T37: Gate final serializado Wave 617
- **id**: T37
- **fase**: 2700
- **depends_on**: [T34, T35, T36]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Gate diferido a Wave 618.

### T38: Exigir `IdPeriodo > 0` estricto en `ConstruirClaveCohorte`
- **id**: T38
- **fase**: 2701
- **depends_on**: [T35]
- **location**: ConversorPDF.XLL/Academic/Application/Services/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
- **descripción**: Validar `IdPeriodo <= 0 => null` completando la simetría de las 4 dimensiones de cohorte + test `idPeriodo: 0` (`sinCohorte == 2`).

### T39: Alinear clave nivel 2 con ids del analizador (`IdPrograma`/`IdSede`/`IdAsignatura`/`CodMateria`)
- **id**: T39
- **fase**: 2702
- **depends_on**: [T29, T36]
- **location**: ConversorPDF.XLL/Academic/UI/Forms/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Agrupar nivel 2 por `ProgramaKey`, `SedeKey`, `AsignaturaKey` (`ID:`/`COD:`/`NOM:`) y `Semestre` normalizado ordenando con `SemestreParser.Parsear` y resolviendo etiquetas legibles desde el grupo + test STA.

### T40: Gate final serializado Wave 618
- **id**: T40
- **fase**: 2703
- **depends_on**: [T37, T38, T39]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Gate diferido a Wave 619.

### T41: Normalización canónica única (`NormalizarClave`) y etiqueta `SEDE #IdSede`
- **id**: T41
- **fase**: 2704
- **depends_on**: [T39]
- **location**: ConversorPDF.XLL/Academic/
- **files_lock**:
  - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`
  - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs`
  - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`
  - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`
- **descripción**: Exponer `SesionSolapeAnalyzer.NormalizarClave` (`internal static`), eliminar `NormalizarClaveUi` duplicada (Fase 2704) y mostrar `"SEDE #IdSede"` cuando `SedeCiudad` es vacía y `IdSede > 0` (Fase 2705) + tests xUnit y STA.

### T42: Ejecución de gates `Build`/`Fast`/`Full`, auditoría y cierre con release `1.6.4.55`
- **id**: T42
- **fase**: 2706
- **depends_on**: [T40, T41]
- **location**: .agents/plans/
- **files_lock**:
  - `.agents/plans/2026-12-01-alerta-solapes-vista-asignaturas-plan.md`
  - `.agents/plans/REGISTRY.md`
  - `docs/articles/changes/2026-12-01-alerta-solapes-vista-asignaturas.md`
- **descripción**: Ejecutar `verify.ps1` (`Build`, `Fast`, `Full`), `audit-tasks.ps1` y sellar `closed` con evidencia `_evidence/20261201-150109`.

---

## Verificación (EJECUTADA — PASS)

- `-Mode Build`: PASS (0 errores) — `_evidence/20261201-150000`
- `-Mode Fast -Filter "FullyQualifiedName~SesionSolapeAnalyzer"`: **26/26 PASS** — `_evidence/20261201-150033`
- `-Mode Fast -Filter "FullyQualifiedName~FormVerVinculacionesSolapes"`: **10/10 PASS** — `_evidence/20261201-150041`
- `-Mode Full`: **2189/2189 PASS** (0 errores, 0 omitidas) — `_evidence/20261201-150109`
- `audit-tasks.ps1` (`T1..T42`): **0 hallazgos nuevos** (8 líneas preexistentes no tocadas en `FormVerVinculaciones.cs:115,149,468,1939,1949,2023,2026,2036`) — `_evidence/20261201-150539-459-audit/audit.md`
- `split-history.ps1`: `sin escisión (bajo umbral)` (`implementation_plan.md` 688 líneas, `walkthrough.md` 684 líneas)
