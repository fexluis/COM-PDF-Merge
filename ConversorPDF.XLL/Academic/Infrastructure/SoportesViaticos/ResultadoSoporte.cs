namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Resultado individual de la generación de un soporte (CUM o INF).
    /// </summary>
    internal sealed class ResultadoSoporte
    {
        public int Fila { get; set; }
        public bool EsGlobal { get; set; }
        public TipoSoporte Tipo { get; set; }
        public string Pdf { get; set; } = string.Empty;
        public string Estado { get; set; } = string.Empty;
        public string Mensaje { get; set; } = string.Empty;
    }
}
