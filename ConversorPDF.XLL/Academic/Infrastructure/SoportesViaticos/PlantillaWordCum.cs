using System;
using System.IO;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Genera el CUM (GF-FO-031) en PDF usando una instancia propia de Word sobre copias temporales.
    /// </summary>
    internal sealed class PlantillaWordCum : IDisposable
    {
        private const int WdExportFormatPdf = 17;
        private const int WdDoNotSaveChanges = 0;

        private readonly dynamic _word;
        private bool _cerrada;

        public PlantillaWordCum()
        {
            _word = SoporteCom.Crear("Word.Application");
            try { _word.Visible = false; } catch { }
            try { _word.DisplayAlerts = 0; } catch { }
            try { _word.ScreenUpdating = false; } catch { }
            try { _word.Options.ConfirmConversions = false; } catch { }
            try { _word.Options.SaveNormalPrompt = false; } catch { }
            try { _word.Options.PrintBackground = false; } catch { }
            try { _word.AutomationSecurity = 3; } catch { }
        }

        public void Generar(string rutaPlantilla, SoporteFila fila, string rutaPdf)
        {
            string temporal = Path.Combine(
                Path.GetTempPath(),
                "cum_" + Guid.NewGuid().ToString("N") + Path.GetExtension(rutaPlantilla));

            File.Copy(rutaPlantilla, temporal, true);

            dynamic doc = null;
            try
            {
                doc = _word.Documents.Open(temporal, false, false);
                ReemplazarParrafos(doc, fila);
                doc.ExportAsFixedFormat(rutaPdf, WdExportFormatPdf);
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(WdDoNotSaveChanges); } catch { }
                    SoporteCom.Liberar(doc);
                }

                try
                {
                    if (File.Exists(temporal))
                    {
                        File.Delete(temporal);
                    }
                }
                catch
                {
                    // Ignorar fallo al borrar archivo temporal.
                }
            }
        }

        private static void ReemplazarParrafos(dynamic doc, SoporteFila fila)
        {
            string frase = SoporteTexto.ParrafoCum(fila);
            string constancia = SoporteTexto.ParrafoConstancia(fila);

            dynamic parrafos = doc.Paragraphs;
            try
            {
                int total = parrafos.Count;
                int objetivo = 0;

                for (int i = 1; i <= total; i++)
                {
                    dynamic p = parrafos.Item(i);
                    string texto = SoporteTexto.Colapsar((string)p.Range.Text);
                    SoporteCom.Liberar(p);

                    if (texto.StartsWith(SoportesConstants.TEXTO_A_REEMPLAZAR, StringComparison.OrdinalIgnoreCase))
                    {
                        objetivo = i;
                        break;
                    }
                }

                if (objetivo == 0)
                {
                    throw new InvalidOperationException(
                        "No se encontró el párrafo '" + SoportesConstants.TEXTO_A_REEMPLAZAR + "' en la plantilla.");
                }

                try
                {
                    dynamic par = null;
                    try
                    {
                        par = parrafos.Item(objetivo);
                        par.Range.Text = frase + "\r\r" + constancia + "\r";
                    }
                    finally
                    {
                        SoporteCom.Liberar(par);
                    }
                }
                catch
                {
                    dynamic rango = doc.Content;
                    dynamic buscar = null;
                    try
                    {
                        buscar = rango.Find;
                        buscar.ClearFormatting();
                        buscar.Replacement.ClearFormatting();
                        buscar.Text = SoportesConstants.TEXTO_A_REEMPLAZAR;
                        buscar.Replacement.Text = frase + "\r\r" + constancia;
                        buscar.Execute(frase, true, false, false, false, false, true, 1, false, string.Empty, 2);
                    }
                    finally
                    {
                        SoporteCom.Liberar(buscar);
                        SoporteCom.Liberar(rango);
                    }
                }

                BorrarPuntoSuelto(parrafos, objetivo, total);
                VerificarParrafo(parrafos, objetivo, fila);
            }
            finally
            {
                SoporteCom.Liberar(parrafos);
            }
        }

        private static void BorrarPuntoSuelto(dynamic parrafos, int objetivo, int totalOriginal)
        {
            int limite = Math.Min((int)parrafos.Count, totalOriginal + 4);
            for (int i = objetivo + 1; i <= limite; i++)
            {
                dynamic p = parrafos.Item(i);
                string texto = SoporteTexto.Colapsar((string)p.Range.Text);

                if (texto == ".")
                {
                    p.Range.Delete();
                    SoporteCom.Liberar(p);
                    return;
                }

                SoporteCom.Liberar(p);
                if (i > objetivo + 2)
                {
                    return;
                }
            }
        }

        private static void VerificarParrafo(dynamic parrafos, int objetivo, SoporteFila fila)
        {
            dynamic par = parrafos.Item(objetivo);
            string texto = SoporteTexto.Colapsar((string)par.Range.Text);
            SoporteCom.Liberar(par);

            if (texto.IndexOf(fila.Cedula, StringComparison.Ordinal) < 0)
            {
                throw new InvalidOperationException(
                    "El párrafo reemplazado no contiene la cédula; revise la plantilla.");
            }
        }

        public void Dispose()
        {
            if (_cerrada)
            {
                return;
            }
            _cerrada = true;
            SoporteCom.Cerrar(_word);
        }
    }
}
