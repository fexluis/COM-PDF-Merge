# Alerta Roja de Solapes y Blindaje Azul de «Plataforma» en Vista por Asignaturas

**Fecha:** 2026-12-01  
**Rondas asociadas:** Ronda 610 (Fases 2664–2669) a Ronda 619 (Fases 2704–2706) · **Release:** `v1.6.4.55`  
**Módulos afectados:** `ConversorPDF.XLL/Academic/Domain`, `ConversorPDF.XLL/Academic/Application/Services`, `ConversorPDF.XLL/Academic/UI/Forms`

## 1. Contexto y Objetivo
En la vista por asignaturas (`FormVerVinculaciones.ConstruirArbolPorAsignaturas`), las sesiones académicas del tercer nivel no mostraban alertas visuales ante solapes de programación por misma cohorte (distinta asignatura) o mismo salón físico (`IdAula > 0`). Al introducir la alerta roja, era obligatorio blindar la semántica de la modalidad **Plataforma** (y sus alias legados `Virtual`, `En línea`, `E-learning`): exención bilateral del análisis de solapes y preservación intacta de su estilo azul (`Color.DarkBlue` / `Color.LightCyan` + `| 🌐 Plataforma`).

## 2. Contrato Funcional Aplicado
- **Regla 0 (Exención bilateral Plataforma):** Toda sesión con `ModalidadTutoriaCatalog.EsPlataforma(s.Modalidad) == true` queda excluida como sujeto y como contraparte; no alerta ni marca sesiones `Presencial`/`Mixta`, conserva su clave en el diccionario resultado (cuando `IdSesion > 0` y tiene fecha) con lista vacía y no ejecuta `HorarioSesionParser.TryParse`.
- **Modalidades participantes:** `Presencial`, `Mixta` (y legados `Semipresencial`/`A Distancia`), `null`/blanco y valores desconocidos (`EsPlataforma == false`).
- **Clave de cohorte (`ClaveCohorte`):** `$"{IdPeriodo}|{IdSede}|{IdPrograma}|{Semestre}"` (`CultureInfo.InvariantCulture`) exigiendo `IdPeriodo > 0`, `IdSede > 0`, `IdPrograma > 0` y `Semestre` no vacío (sin respaldos textuales mixtos), excluyendo modalidad y `Subunidad`; si falta alguna de las 4 dimensiones, retorna `null`, incrementa `sesionesSinCohorte` y se omite del agrupamiento por cohorte (Fases 2674, 2678, 2682–2683, 2690, 2694, 2698, 2701).
- **Normalización única (`SesionSolapeAnalyzer.NormalizarClave`):** Compartida entre analizador y UI nivel 2 (Fase 2704).
- **Identidad de asignatura (`EsMismaAsignatura`):** Prioriza `IdAsignatura > 0`, luego `AsignaturaCodMateria` normalizado (proyectado en ambas vistas) y finalmente `AsignaturaNombre` (Fase 2699).
- **Salón físico (`TipoSolapeSesion.MismoSalon` / `Ambos`):** Se evalúa solo cuando `IdAula > 0` coincide (`AULA:{IdAula}` en `CultureInfo.InvariantCulture`, Fase 2684), de forma independiente a la asignatura (Fase 2670); cuando `IdAula == 0` (producción), `SalonContraparte` es `string.Empty` y solo aplica `MismaCohorte` (Fase 2671).
- **Criterios de exclusión y trazabilidad:** Misma asignatura + misma cohorte no dispara `MismaCohorte` (Regla 3), distinta corrida AG (`IdCorrida > 0` distintos, Regla 4), filas sin identidad estable (`IdSesion <= 0`, Fase 2672), horarios ilegibles, sesiones sin fecha y sesiones sin cohorte contabilizados por separado (`sesionesSinHorarioLegible`, `sesionesSinFecha`, `sesionesSinCohorte`, Fases 2673 y 2683), e intervalos tangentes (`finA == inicioB`, Regla 6).

## 3. Cambios Realizados
1. **Dominio (`Fases 2664, 2671, 2682, 2688, 2691`):**
   - `ConversorPDF.XLL/Academic/Domain/Enums/TipoSolapeSesion.cs` (`[Flags]`: `Ninguno`, `MismaCohorte`, `MismoSalon`, `Ambos`).
   - `ConversorPDF.XLL/Academic/Domain/Models/SolapeSesionInfo.cs` (detalle de contraparte incluyendo `IdSedeContraparte` y `ProgramaContraparte`; `SalonContraparte` solo `"AULA:{IdAula}"` o vacío).
   - `ConversorPDF.XLL/Academic/Domain/Models/SesionListItem.cs` (`IdSede` mapeado desde `vw_SesionesDetalle` / `vw_AgSesionesDetalle`).
   - Registro de los 3 archivos nuevos en `ConversorPDF.XLL/ConversorPDF.XLL.csproj`.
2. **Servicio puro (`Fases 2666, 2670–2675, 2678, 2682–2684, 2688, 2690–2691, 2694, 2698–2699, 2701, 2704`):**
   - `ConversorPDF.XLL/Academic/Application/Services/SesionSolapeAnalyzer.cs`: `Analizar(sesiones)`, `Analizar(sesiones, out int sesionesSinHorarioLegible, out int sesionesSinFecha, out int sesionesSinCohorte)` y `NormalizarClave` (`internal static`).
3. **Interfaz `FormVerVinculaciones` (`Fases 2667, 2673, 2676, 2679–2680, 2683, 2685, 2687–2688, 2691–2692, 2695–2696, 2702, 2704–2705`):**
   - `ConstruirArbol()` limpia `_solapesPorSesion` y contadores antes de despachar cada vista.
   - `ConstruirArbolPorAsignaturas()` (`internal`) ejecuta `SesionSolapeAnalyzer.Analizar`, agrupa nivel 2 por `{ ProgramaKey, SedeKey, AsignaturaKey, Semestre }` usando `SesionSolapeAnalyzer.NormalizarClave`, muestra `"SEDE #IdSede"` si `SedeCiudad` es vacía y `IdSede > 0` (Fase 2705), cuenta sesiones distintas (`Distinct()` por `IdSesion`) en `_sesionesConSolape` y en el badge nivel 2 (`— ⚠️ N solape(s)` en `DarkRed` solo no-Plataforma), auto-expande únicamente ramas con solape (`ExpandirRamasConSolape`), actualiza `lblTotal` (`ResumenTexto`) y emite log consolidado.
   - `CrearNodoSesion(..., IReadOnlyList<SolapeSesionInfo> solapes = null)` pinta rojo (`Firebrick` / `RGB(255,205,210)` + `⛔ ... | ⛔ SOLAPE` + tooltip determinista `ObtenerDetalleSolape`) solo si `!esPlataforma && solapes.Count > 0`; las sesiones Plataforma conservan siempre `DarkBlue`/`LightCyan` + `| 🌐 Plataforma` sin tooltip de solape.
4. **Cobertura y Evidencia de Gates (`Fase 2706`):**
   - `ConversorPDF.Tests/Academic/Application/Services/SesionSolapeAnalyzerTests.cs`: **26/26 PASS** (`_evidence/20261201-150033`).
   - `ConversorPDF.Tests/Academic/UI/Forms/FormVerVinculacionesSolapesTests.cs`: **10/10 PASS** (`_evidence/20261201-150041`).
   - Suite completa `verify.ps1 -Mode Full`: **2189/2189 PASS** (`_evidence/20261201-150109`).

## 4. Límites Documentados
- El alcance del análisis corresponde a las sesiones del filtro visible en `FormVerVinculaciones`.
- En producción no existe salón físico (`IdAula == 0`): solo se reporta `MismaCohorte`; `MismoSalon` y `Ambos` aplican con `IdAula > 0` (MODO AG).
- Sin cambios en `TreeVinculaciones_DrawNode`, exportación a Excel ni vistas Por Semestres, Por Fechas o Viáticos.
