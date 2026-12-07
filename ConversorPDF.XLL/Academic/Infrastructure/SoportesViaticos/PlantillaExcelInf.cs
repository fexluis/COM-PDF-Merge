using System;
using System.Collections.Generic;
using System.IO;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Genera el INF (GF-FO-032V2) en PDF usando una instancia propia de Excel sobre copia temporal.
    /// </summary>
    internal sealed class PlantillaExcelInf : IDisposable
    {
        private const int XlTypePdf = 0;

        private readonly dynamic _excel;
        private readonly string _temporal;
        private readonly HashSet<string> _hojasListas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private dynamic _libro;
        private bool _cerrada;

        public PlantillaExcelInf(string rutaPlantilla)
        {
            _excel = SoporteCom.Crear("Excel.Application");
            try { _excel.Visible = false; } catch { }
            try { _excel.DisplayAlerts = false; } catch { }
            try { _excel.AskToUpdateLinks = false; } catch { }
            try { _excel.ScreenUpdating = false; } catch { }
            try { _excel.EnableEvents = false; } catch { }

            _temporal = Path.Combine(Path.GetTempPath(), "inf_" + Guid.NewGuid().ToString("N") + ".xlsx");
            File.Copy(rutaPlantilla, _temporal, true);
            _libro = _excel.Workbooks.Open(_temporal, 0, false);
        }

        public void Generar(SoporteFila fila, string hoja, string rutaPdf)
        {
            if (_libro == null)
            {
                throw new InvalidOperationException("El libro de plantillas no está abierto.");
            }

            if (!HojaExiste(hoja))
            {
                throw new InvalidOperationException(
                    "la plantilla GF-FO-032V2 no tiene la pestaña '" + hoja
                    + "' (disponibles: " + SoportesCatalogo.PestanasConocidas() + ")");
            }

            dynamic sheets = _libro.Worksheets;
            dynamic ws = null;
            try
            {
                ws = sheets.Item(hoja);
                PrepararHoja(ws, hoja);
                Escribir(ws, fila);
                ws.ExportAsFixedFormat(XlTypePdf, rutaPdf);
            }
            finally
            {
                SoporteCom.Liberar(ws);
                SoporteCom.Liberar(sheets);
            }
        }

        private bool HojaExiste(string hoja)
        {
            dynamic sheets = _libro.Worksheets;
            try
            {
                int count = sheets.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic ws = sheets.Item(i);
                    string nombre = (string)ws.Name;
                    SoporteCom.Liberar(ws);
                    if (string.Equals(nombre, hoja, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
                return false;
            }
            finally
            {
                SoporteCom.Liberar(sheets);
            }
        }

        private void PrepararHoja(dynamic ws, string hoja)
        {
            if (_hojasListas.Contains(hoja))
            {
                return;
            }

            foreach (string celda in SoportesConstants.CELDAS_FECHA_TEXTO)
            {
                dynamic rango = ws.Range(celda);
                try { rango.NumberFormat = "@"; }
                finally { SoporteCom.Liberar(rango); }
            }

            dynamic objeto = ws.Range(SoportesConstants.CELDA_OBJETO);
            try
            {
                objeto.WrapText = true;
                objeto.VerticalAlignment = -4160;
            }
            finally
            {
                SoporteCom.Liberar(objeto);
            }

            _hojasListas.Add(hoja);
        }

        private static void Escribir(dynamic ws, SoporteFila fila)
        {
            if (fila.FechaExpedicion.HasValue)
            {
                string dd;
                string mm;
                string aa;
                SoporteTexto.PartesFecha(fila.FechaExpedicion.Value, out dd, out mm, out aa);
                EscribirTexto(ws, SoportesConstants.CELDA_EXP_DD, dd);
                EscribirTexto(ws, SoportesConstants.CELDA_EXP_MM, mm);
                EscribirTexto(ws, SoportesConstants.CELDA_EXP_AA, aa);
            }

            if (fila.FechaInicial.HasValue)
            {
                string dd;
                string mm;
                string aa;
                SoporteTexto.PartesFecha(fila.FechaInicial.Value, out dd, out mm, out aa);
                EscribirTexto(ws, SoportesConstants.CELDA_INI_DD, dd);
                EscribirTexto(ws, SoportesConstants.CELDA_INI_MM, mm);
                EscribirTexto(ws, SoportesConstants.CELDA_INI_AA, aa);
            }

            if (fila.FechaFinal.HasValue)
            {
                string dd;
                string mm;
                string aa;
                SoporteTexto.PartesFecha(fila.FechaFinal.Value, out dd, out mm, out aa);
                EscribirTexto(ws, SoportesConstants.CELDA_FIN_DD, dd);
                EscribirTexto(ws, SoportesConstants.CELDA_FIN_MM, mm);
                EscribirTexto(ws, SoportesConstants.CELDA_FIN_AA, aa);
            }

            EscribirTexto(ws, SoportesConstants.CELDA_NOMBRE, SoporteTexto.NombreComisionado(fila));
            EscribirTexto(ws, SoportesConstants.CELDA_SOLICITUD, fila.Solicitud);
            EscribirTexto(ws, SoportesConstants.CELDA_CEDULA, fila.Cedula);
            EscribirTexto(ws, SoportesConstants.CELDA_RP, fila.Rp);
            EscribirTexto(ws, SoportesConstants.CELDA_DEPENDENCIA, fila.Dependencia);
            EscribirTexto(ws, SoportesConstants.CELDA_DIRECTOR, fila.Director);
            EscribirTexto(ws, SoportesConstants.CELDA_DESTINO, SoporteTexto.Colapsar(fila.Rutas));
            EscribirTexto(ws, SoportesConstants.CELDA_OBJETO, SoporteTexto.Objeto(fila));
            EscribirTexto(ws, SoportesConstants.CELDA_INFORME, SoporteTexto.TextoInformeExcel(fila));
            EscribirNumero(ws, SoportesConstants.CELDA_VALOR, fila.ValorViatico);
        }

        private static void EscribirTexto(dynamic ws, string celda, string valor)
        {
            dynamic rango = ws.Range(celda);
            try
            {
                rango.Value2 = valor ?? string.Empty;
            }
            finally
            {
                SoporteCom.Liberar(rango);
            }
        }

        private static void EscribirNumero(dynamic ws, string celda, decimal? valor)
        {
            dynamic rango = ws.Range(celda);
            try
            {
                if (!valor.HasValue)
                {
                    rango.Value2 = string.Empty;
                }
                else
                {
                    rango.Value2 = (double)valor.Value;
                }
            }
            finally
            {
                SoporteCom.Liberar(rango);
            }
        }

        public void Dispose()
        {
            if (_cerrada)
            {
                return;
            }
            _cerrada = true;

            if (_libro != null)
            {
                try { _libro.Close(false); } catch { }
                SoporteCom.Liberar(_libro);
                _libro = null;
            }

            SoporteCom.Cerrar(_excel);

            try
            {
                if (File.Exists(_temporal))
                {
                    File.Delete(_temporal);
                }
            }
            catch
            {
                // Ignorar fallo al borrar archivo temporal.
            }
        }
    }
}
