using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Administra la impresora predeterminada de Windows durante la exportación de PDFs Office.
    /// </summary>
    internal static class SoporteImpresora
    {
        private static readonly string[] CANDIDATAS =
        {
            "Microsoft Print to PDF",
            "Microsoft XPS Document Writer",
            "Fax"
        };

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool SetDefaultPrinter(string pszPrinter);

        [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool GetDefaultPrinter(StringBuilder pszBuffer, ref int pcchBuffer);

        public static string Actual()
        {
            var sb = new StringBuilder(512);
            int largo = sb.Capacity;
            return GetDefaultPrinter(sb, ref largo) ? sb.ToString() : null;
        }

        public static string Fijar(string preferida)
        {
            var candidatas = new List<string>();
            if (!string.IsNullOrWhiteSpace(preferida))
            {
                candidatas.Add(preferida.Trim());
            }
            candidatas.AddRange(CANDIDATAS);

            foreach (string candidata in candidatas.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (SetDefaultPrinter(candidata))
                {
                    return candidata;
                }
            }

            return null;
        }

        public static void Restaurar(string anterior)
        {
            if (string.IsNullOrWhiteSpace(anterior))
            {
                return;
            }

            try
            {
                SetDefaultPrinter(anterior);
            }
            catch
            {
                // Ignorar error al restaurar impresora previa.
            }
        }
    }
}
