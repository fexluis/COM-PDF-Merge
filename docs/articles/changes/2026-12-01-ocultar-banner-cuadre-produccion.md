# Ocultar Aviso de Cuadre en MODO PRODUCCIÓN en `SemestresExcelExporter`

**Fecha:** 2026-12-01  
**Rondas asociadas:** Ronda 623 (Fases 2717–2719) y Ronda 624 (Fase 2720)  
**Módulos afectados:** `ConversorPDF.XLL/Academic/Infrastructure/Excel`, `ConversorPDF.XLL/Academic/UI/Forms`

## 1. Regla Funcional
En la exportación por semestres (`SemestresExcelExporter.Exportar`), el título de la fila 1 se decide según el modo de operación (`AgModoDatos`) y la existencia de corrida de referencia (`CuadreCorrida`):

| Modo | `esperado` | Totales | Título resultante |
|---|---|---|---|
| Producción (`modo == null` o `!modo.EsModoAg`) | `null` | — | `HOJA DE TRABAJO PROGRAMACION DOCENTE PERIODO …` (sin prefijo, sin fondo amarillo) |
| AG (`modo.EsModoAg`) | `null` | — | `[SIN CONTROL DE CUADRE: totales no verificados] …` (fondo amarillo `0xC0FFFF`) |
| AG | no nulo | no cuadra (vista filtrada) | `[ALCANCE PARCIAL: N sesiones / X h / V vac] …` (fondo amarillo `0xC0FFFF`) |
| AG | no nulo + `RequiereCompleto` | no cuadra | `CUADRE_FALLA …` → exportación cancelada (sin cambios) |
| Cualquiera | — | cuadra | sin prefijo ni fondo amarillo (sin cambios) |

## 2. Cambios Realizados
1. **Exportador (`Fases 2717, 2720`):**
   - `ConversorPDF.XLL/Academic/Infrastructure/Excel/SemestresExcelExporter.cs`:
     - Añadido `using System.Globalization;` y parámetros obligatorios `CuadreCorrida esperado` y `AgModoDatos modo` en `Exportar(...)` (sin defaults desde Fase 2720 para exigir declaración explícita en compilación y evitar omisiones silenciosas en MODO AG).
     - Extraído método puro y testeable `ConstruirBannerCuadre(bool marcarBannerParcial, CuadreCorrida esperado, bool esModoAg, int sesiones, double horas, int vacantes)` con formateo determinista de `horas` en `CultureInfo.InvariantCulture`.
     - Vinculados el prefijo de `rangeTitulo.Value` y el color de fondo amarillo (`0xC0FFFF`) a `!string.IsNullOrEmpty(bannerParcialTexto)` (evita fondo amarillo sin mensaje en Producción).
     - `ValidarCuadre` sin cambios (se preservan contrato de fallo duro y sus 5 pruebas existentes).
2. **Vista (`Fase 2717`):**
   - `ConversorPDF.XLL/Academic/UI/Forms/FormVerVinculaciones.cs:1959`: actualizada única llamada a `exporter.Exportar(..., _cuadreEsperado, _modo)`.
3. **Pruebas unitarias (`Fase 2718`):**
   - `ConversorPDF.Tests/Academic/Infrastructure/Excel/SemestresExcelExporterTests.cs`: añadidos 4 casos xUnit para `ConstruirBannerCuadre` (`WhenProduccionSinCuadre`, `WhenModoAgSinReferencia`, `WhenModoAgConCuadreParcial`, `WhenNoRequiereBanner`).

## 3. Límites, Riesgos y Evidencia
- Cambio observable únicamente en Producción: desaparecen el prefijo `[SIN CONTROL DE CUADRE: totales no verificados]` y el fondo amarillo del título. MODO AG conserva ambos avisos.
- `Exportar` exige `esperado` y `modo` explícitos (único llamador real `FormVerVinculaciones.cs:1960` ya los suministra; sin ruptura en la solución).
- **Gates ejecutados en verde (`v1.6.4.57`):**
  - `scripts/verify.ps1 -Mode Build`: **PASS** (`_evidence/20261201-201521`)
  - `scripts/verify.ps1 -Mode Fast -Filter "FullyQualifiedName~SemestresExcelExporter"`: **13/13 PASS** (`_evidence/20261201-201604`)
  - `scripts/verify.ps1 -Mode Full`: **2223/2223 PASS** (`_evidence/20261201-201618`)
