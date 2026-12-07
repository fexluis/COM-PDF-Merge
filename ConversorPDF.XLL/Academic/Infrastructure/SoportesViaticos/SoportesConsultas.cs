using System;
using System.Collections.Generic;
using System.Globalization;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Lectura COM y validación estructural de la hoja CONSULTAS en el libro activo de Excel.
    /// </summary>
    internal static class SoportesConsultas
    {
        private const int XlUp = -4162;

        public static dynamic HojaConsultas(dynamic wb)
        {
            if (wb == null)
            {
                return null;
            }

            dynamic sheets = wb.Worksheets;
            try
            {
                int count = sheets.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic ws = sheets.Item(i);
                    string nombre = (string)ws.Name;
                    if (string.Equals(nombre, SoportesConstants.SHEET_CONSULTAS, StringComparison.OrdinalIgnoreCase))
                    {
                        return ws;
                    }
                    SoporteCom.Liberar(ws);
                }
                return null;
            }
            finally
            {
                SoporteCom.Liberar(sheets);
            }
        }

        public static int UltimaFila(dynamic ws)
        {
            if (ws == null)
            {
                return 0;
            }

            dynamic cells = ws.Cells;
            dynamic rows = ws.Rows;
            dynamic celdaBase = null;
            dynamic celdaFin = null;
            try
            {
                int maxRows = rows.Count;
                celdaBase = cells[maxRows, SoportesConstants.COL_SOLICITUD];
                celdaFin = celdaBase.End[XlUp];
                return (int)celdaFin.Row;
            }
            finally
            {
                SoporteCom.Liberar(celdaFin);
                SoporteCom.Liberar(celdaBase);
                SoporteCom.Liberar(rows);
                SoporteCom.Liberar(cells);
            }
        }

        public static bool EsLibroProcesable(dynamic wb, out string motivo)
        {
            dynamic ws = HojaConsultas(wb);
            if (ws == null)
            {
                motivo = "no hay hoja CONSULTAS";
                return false;
            }

            try
            {
                string b1 = TextoB1(ws);
                if (!string.Equals(b1, SoportesConstants.TEXTO_B1_ESPERADO, StringComparison.OrdinalIgnoreCase))
                {
                    motivo = "B1='" + b1 + "'";
                    return false;
                }

                motivo = string.Empty;
                return true;
            }
            finally
            {
                SoporteCom.Liberar(ws);
            }
        }

        public static List<SoporteFila> LeerFilas(dynamic wb)
        {
            var filas = new List<SoporteFila>();
            dynamic ws = HojaConsultas(wb);
            if (ws == null)
            {
                return filas;
            }

            dynamic rango = null;
            try
            {
                int ultima = UltimaFila(ws);
                if (ultima < 2)
                {
                    return filas;
                }

                dynamic c1 = ws.Cells[2, 1];
                dynamic c2 = ws.Cells[ultima, SoportesConstants.COL_MAX];
                try
                {
                    rango = ws.Range[c1, c2];
                }
                finally
                {
                    SoporteCom.Liberar(c2);
                    SoporteCom.Liberar(c1);
                }

                object raw = rango.Value2;
                object[,] vals = raw as object[,];
                if (vals == null)
                {
                    return filas;
                }

                int rowCount = vals.GetLength(0);
                for (int r = 1; r <= rowCount; r++)
                {
                    int filaExcel = r + 1;
                    string solicitud = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_SOLICITUD));
                    if (solicitud.Length == 0)
                    {
                        continue;
                    }

                    filas.Add(new SoporteFila
                    {
                        Fila = filaExcel,
                        Solicitud = solicitud,
                        Informe = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_INFORME)).ToUpperInvariant(),
                        Dependencia = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_DEPENDENCIA)),
                        Cedula = SoporteTexto.SoloDigitos(TextoCelda(vals, r, SoportesConstants.COL_CEDULA)),
                        Comisionado = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_COMISIONADO)),
                        Rutas = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_RUTAS)),
                        FechaInicial = SoporteTexto.Fecha(vals[r, SoportesConstants.COL_F_INICIAL]),
                        FechaFinal = SoporteTexto.Fecha(vals[r, SoportesConstants.COL_F_FINAL]),
                        Rp = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_RP)),
                        Cdp = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_CDP)),
                        ValorViatico = ParseDecimal(vals[r, SoportesConstants.COL_VALOR]),
                        CargoTercero = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_CARGO_TERCERO)),
                        Objeto = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_OBJETO)),
                        Director = SoporteTexto.Colapsar(TextoCelda(vals, r, SoportesConstants.COL_DIRECTOR))
                    });
                }

                return filas;
            }
            finally
            {
                SoporteCom.Liberar(rango);
                SoporteCom.Liberar(ws);
            }
        }

        public static bool LeerRangoFechas(dynamic wb, out DateTime min, out DateTime max, out string detalle)
        {
            min = DateTime.MaxValue;
            max = DateTime.MinValue;
            detalle = string.Empty;

            dynamic ws = HojaConsultas(wb);
            if (ws == null)
            {
                detalle = "no hay hoja CONSULTAS";
                return false;
            }

            dynamic rango = null;
            try
            {
                int ultima = UltimaFila(ws);
                if (ultima < 2)
                {
                    detalle = "sin filas de datos";
                    return false;
                }

                dynamic c1 = ws.Cells[2, SoportesConstants.COL_F_INICIAL];
                dynamic c2 = ws.Cells[ultima, SoportesConstants.COL_F_INICIAL];
                try
                {
                    rango = ws.Range[c1, c2];
                }
                finally
                {
                    SoporteCom.Liberar(c2);
                    SoporteCom.Liberar(c1);
                }

                object raw = rango.Value2;
                int encontradas = 0;

                if (raw is object[,] matriz)
                {
                    int rows = matriz.GetLength(0);
                    for (int r = 1; r <= rows; r++)
                    {
                        DateTime? fecha = SoporteTexto.Fecha(matriz[r, 1]);
                        if (!fecha.HasValue)
                        {
                            continue;
                        }
                        if (fecha.Value < min) min = fecha.Value;
                        if (fecha.Value > max) max = fecha.Value;
                        encontradas++;
                    }
                }
                else
                {
                    DateTime? fecha = SoporteTexto.Fecha(raw);
                    if (fecha.HasValue)
                    {
                        min = fecha.Value;
                        max = fecha.Value;
                        encontradas = 1;
                    }
                }

                if (encontradas == 0)
                {
                    detalle = "sin fechas válidas en columna M";
                    return false;
                }

                return true;
            }
            finally
            {
                SoporteCom.Liberar(rango);
                SoporteCom.Liberar(ws);
            }
        }

        private static string TextoB1(dynamic ws)
        {
            dynamic celda = null;
            try
            {
                celda = ws.Cells[SoportesConstants.FILA_ENCABEZADO, SoportesConstants.COL_SOLICITUD];
                object v2 = celda.Value2;
                if (v2 != null)
                {
                    return SoporteTexto.Colapsar(Convert.ToString(v2, CultureInfo.InvariantCulture));
                }

                object txt = celda.Text;
                return txt != null
                    ? SoporteTexto.Colapsar(Convert.ToString(txt, CultureInfo.InvariantCulture))
                    : string.Empty;
            }
            finally
            {
                SoporteCom.Liberar(celda);
            }
        }

        private static string TextoCelda(object[,] vals, int fila, int col)
        {
            object v = vals[fila, col];
            if (v == null || v == DBNull.Value)
            {
                return string.Empty;
            }
            return Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty;
        }

        private static decimal? ParseDecimal(object valor)
        {
            if (valor == null || valor == DBNull.Value)
            {
                return null;
            }

            if (valor is double d)
            {
                return (decimal)d;
            }

            if (valor is decimal dec)
            {
                return dec;
            }

            if (valor is int i)
            {
                return i;
            }

            string s = Convert.ToString(valor, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(s))
            {
                return null;
            }

            decimal parsed;
            return decimal.TryParse(s.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out parsed)
                ? parsed
                : (decimal?)null;
        }
    }
}
