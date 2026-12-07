using ConversorPDF.XLL.Core.Helpers;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Fábrica de entrada para el generador de soportes CUM/INF y su carpeta destino.
    /// </summary>
    internal static class SoportesFactory
    {
        public static string CarpetaSalidaNueva()
        {
            return ViaticosHelper.CrearCarpetaDestinoCumplidos();
        }

        public static GeneradorSoportesService Crear()
        {
            return new GeneradorSoportesService(SoportesCatalogo.TemplatesDir);
        }
    }
}
