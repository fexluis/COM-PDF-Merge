using System;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Opciones de filtrado y generación para una corrida de soportes CUM/INF.
    /// </summary>
    internal sealed class OpcionesSoportes
    {
        public OpcionesSoportes()
        {
            Sobrescribir = true;
            Cdp = string.Empty;
        }

        public DateTime? FechaInicio { get; set; }
        public DateTime? FechaFin { get; set; }
        public string Cdp { get; set; }
        public int Fila { get; set; }
        public bool Sobrescribir { get; set; }
    }
}
