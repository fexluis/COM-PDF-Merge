using System;
using System.Collections.Generic;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Resumen agregado de una corrida de generación de soportes CUM/INF.
    /// </summary>
    internal sealed class ResultadoSoportes
    {
        public List<ResultadoSoporte> Detalles { get; } = new List<ResultadoSoporte>();
        public HashSet<int> FilasConProblema { get; } = new HashSet<int>();
        public int Leidas { get; set; }
        public int NoSeleccionadas { get; set; }
        public int FueraDeRango { get; set; }
        public int FechaInvalida { get; set; }
        public int Generados { get; set; }
        public int GeneradosCum { get; set; }
        public int GeneradosInf { get; set; }
        public int Omitidos { get; set; }
        public int SinPlantilla { get; set; }
        public int ErroresFilas { get { return FilasConProblema.Count; } }
        public int ErroresDocumentos { get; set; }
        public int FilasAfectadas { get { return FilasConProblema.Count; } }
        public bool HayIncidencias
        {
            get
            {
                return FilasAfectadas > 0
                    || ErroresDocumentos > 0
                    || !string.IsNullOrEmpty(MensajeCorrida);
            }
        }
        public string CarpetaSalida { get; set; } = string.Empty;
        public string MensajeCorrida { get; set; } = string.Empty;

        public string Resumen()
        {
            string baseResumen = "Soportes generados: " + Generados
                + " (CUM " + GeneradosCum + " | INF " + GeneradosInf + ")"
                + " · leídas " + Leidas
                + (NoSeleccionadas > 0 ? " · no seleccionadas " + NoSeleccionadas : string.Empty)
                + (FueraDeRango > 0 ? " · fuera de rango " + FueraDeRango : string.Empty)
                + (FechaInvalida > 0 ? " · fecha inválida " + FechaInvalida : string.Empty)
                + (SinPlantilla > 0 ? " · sin plantilla " + SinPlantilla : string.Empty)
                + (Omitidos > 0 ? " · omitidos " + Omitidos : string.Empty)
                + (ErroresFilas > 0 || ErroresDocumentos > 0
                    ? " · errores " + ErroresFilas + " fila(s) / " + ErroresDocumentos + " documento(s)"
                    : string.Empty);

            if (!string.IsNullOrEmpty(CarpetaSalida))
            {
                baseResumen += Environment.NewLine + "Carpeta: " + CarpetaSalida;
            }

            if (!string.IsNullOrEmpty(MensajeCorrida))
            {
                baseResumen += Environment.NewLine + "Error: " + MensajeCorrida;
            }

            return baseResumen;
        }
    }
}
