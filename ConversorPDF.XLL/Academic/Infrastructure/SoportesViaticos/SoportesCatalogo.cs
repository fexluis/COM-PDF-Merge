using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Catálogo de plantillas Word/Excel y mapeo de directores para soportes CUM/INF.
    /// </summary>
    internal static class SoportesCatalogo
    {
        public static string TemplatesDir
        {
            get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ExcelTemplates"); }
        }

        public static bool TryDirector(string aj, out string doc, out string hoja)
        {
            doc = string.Empty;
            hoja = string.Empty;

            if (string.IsNullOrWhiteSpace(aj))
            {
                return false;
            }

            string clave = SoporteTexto.NormalizarClave(aj);
            KeyValuePair<string, string> par;
            if (!SoportesConstants.DIRECTORES.TryGetValue(clave, out par))
            {
                return false;
            }

            doc = par.Key;
            hoja = par.Value;
            return true;
        }

        public static bool ValidarRecursos(out string detalle)
        {
            return ValidarRecursos(TemplatesDir, out detalle);
        }

        public static bool ValidarRecursos(string templatesDir, out string detalle)
        {
            var faltantes = new List<string>();
            var archivos = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                SoportesConstants.DOC_ULDY,
                SoportesConstants.DOC_CARMEN,
                SoportesConstants.DOC_JACINTO,
                SoportesConstants.DOC_MAURICIO,
                SoportesConstants.PLANTILLA_XLSX
            };

            foreach (string nombre in archivos)
            {
                string ruta = Path.Combine(templatesDir, nombre);
                if (!File.Exists(ruta))
                {
                    faltantes.Add(nombre);
                }
            }

            if (faltantes.Count > 0)
            {
                detalle = "Faltan plantillas en '" + templatesDir + "': " + string.Join(", ", faltantes);
                return false;
            }

            detalle = string.Empty;
            return true;
        }

        public static string PestanasConocidas()
        {
            return string.Join(", ", SoportesConstants.DIRECTORES.Values.Select(v => v.Value).Distinct());
        }
    }
}
