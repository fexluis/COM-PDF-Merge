# Sufijo `4M` / `4T` solo en Sábados de 4 h en Exportación por Semestres

**Fecha:** 2026-12-01  
**Rondas asociadas:** Ronda 620 (Fases 2707–2710) a Ronda 622 (Fases 2714–2716) · **Release:** `v1.6.4.56`  
**Módulos afectados:** `ConversorPDF.XLL/Academic/Application/Services`, `ConversorPDF.XLL/Academic/Infrastructure/Excel`

## 1. Regla Funcional
En el calendario diario exportado por `SemestresExcelExporter`, las celdas de horas reciben sufijo **únicamente** cuando se cumplen simultáneamente:
1. La fecha corresponde a sábado (`DayOfWeek.Saturday`).
2. El total de horas del día es exactamente `4` (`Math.Abs(horasDia - 4.0) < 0.001`).
3. Todas las sesiones del día comparten la misma franja canónica de 4 h:
   - `08:00–12:00` (incluyendo `8:00 AM A 12:00 M`, `8:00AM A 12:00M`, `08:00-12:00`, `08:00 A LAS 12:00`) → **`"4M"`**.
   - `13:00–17:00` (incluyendo `13:00–17:00`, `13:00-17:00`) → **`"4T"`**.

En cualquier otro escenario (sábados de 8 h `08:00–17:00`, dos sesiones `4M + 4T`, horarios no interpretables como `SABADO|4`, duraciones distintas de 4 h, o cualquier día distinto de sábado), la celda se escribe como valor numérico (`double`). `SubTotal` permanece siempre numérico.

## 2. Cambios Realizados
1. **Servicio puro (`Fases 2707, 2709, 2711`):**
   - `ConversorPDF.XLL/Academic/Application/Services/JornadaHorasFormatter.cs` (`internal static class` para no exponer UDFs en Excel-DNA bajo `ExplicitExports="false"`): `ConstruirValorCeldaDia(DateTime, IReadOnlyList<SesionListItem>)`, `ObtenerSufijo(DateTime, string)` y `Formatear(double, string)` apoyados en `HorarioSesionParser.TryParse`.
   - Registro `<Compile Include>` en `ConversorPDF.XLL/ConversorPDF.XLL.csproj`.
2. **Parser de horarios (`Fase 2714`):**
   - `ConversorPDF.XLL/Academic/Application/Services/HorarioSesionParser.cs`: separador tolerante (`A`, `A LAS` delimitados por espacios para no partir `AM`, y guiones `-`, `–`, `—`) + normalización de `A.M.`/`P.M.`/`12:00M` y espacio antes de `AM`/`PM`.
3. **Exportador (`Fases 2709, 2711`):**
   - `ConversorPDF.XLL/Academic/Infrastructure/Excel/SemestresExcelExporter.cs`: wrapper `ConstruirValorCeldaDia` delegando en `JornadaHorasFormatter` e invocación en el llenado de `matrizDatos` preservando `subTotalFila += horasDia` numérico.
4. **Pruebas unitarias (`Fases 2708, 2714, 2715`):**
   - `ConversorPDF.Tests/Academic/Application/Services/JornadaHorasFormatterTests.cs` (16 casos xUnit: 8 `ObtenerSufijo` + 8 `ConstruirValorCeldaDia`, incluyendo `8:00AM A 12:00M` y 2×2 h `08:00–12:00` → `"4M"`).
   - `ConversorPDF.Tests/Academic/Application/Services/HorarioSesionParserTests.cs` (+4 casos: `8:00AM A 12:00M`, `08:00-12:00`, `13:00–17:00`, `8:00 A.M. A LAS 12:00 P.M.`; 10 casos totales).
   - `ConversorPDF.Tests/Academic/Infrastructure/Excel/SemestresExcelExporterTests.cs` (test de delegación del wrapper; 9 casos totales).

## 3. Límites, Riesgos y Evidencia
- Las celdas `"4M"` / `"4T"` se escriben como texto en Excel (sumas manuales del usuario sobre esas columnas las ignoran; `SubTotal` se calcula en C# y no se afecta).
- Sin cambios en cabeceras (`S`), colores de festivos/presenciales/viáticos, `NumberFormat` de columnas de fecha ni `AsignaturasExcelExporter`.
- Gates ejecutados: `verify.ps1 -Mode Build` OK (`_evidence/20261201-165717`), `-Mode Fast` **35/35 PASS** (`_evidence/20261201-165749`) y `-Mode Full` **2210/2210 PASS** (`_evidence/20261201-165812`), release `v1.6.4.56`.
