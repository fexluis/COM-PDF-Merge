using System;
using System.Collections.Generic;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Representa una fila de la hoja CONSULTAS con los datos requeridos para CUM e INF.
    /// </summary>
    internal sealed class SoporteFila
    {
        public int Fila { get; set; }
        public string Solicitud { get; set; } = string.Empty;
        public string Informe { get; set; } = string.Empty;
        public string Dependencia { get; set; } = string.Empty;
        public string Cedula { get; set; } = string.Empty;
        public string Comisionado { get; set; } = string.Empty;
        public string Rutas { get; set; } = string.Empty;
        public DateTime? FechaInicial { get; set; }
        public DateTime? FechaFinal { get; set; }
        public string Rp { get; set; } = string.Empty;
        public string Cdp { get; set; } = string.Empty;
        public decimal? ValorViatico { get; set; }
        public string CargoTercero { get; set; } = string.Empty;
        public string Objeto { get; set; } = string.Empty;
        public string Director { get; set; } = string.Empty;

        public DateTime? FechaExpedicion
        {
            get
            {
                return FechaFinal.HasValue
                    ? FechaFinal.Value.AddDays(SoportesConstants.DIAS_EXPEDICION)
                    : (DateTime?)null;
            }
        }

        public bool RequiereCum
        {
            get
            {
                return string.Equals(Informe, SoportesConstants.ESTADO_SIN_INFORME, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(Informe, SoportesConstants.ESTADO_FALTA_CUM, StringComparison.OrdinalIgnoreCase);
            }
        }

        public bool RequiereInf
        {
            get
            {
                return string.Equals(Informe, SoportesConstants.ESTADO_SIN_INFORME, StringComparison.OrdinalIgnoreCase)
                    || string.Equals(Informe, SoportesConstants.ESTADO_FALTA_INF, StringComparison.OrdinalIgnoreCase);
            }
        }

        public bool TryObtenerPlantilla(out string doc, out string hoja)
        {
            return SoportesCatalogo.TryDirector(Director, out doc, out hoja);
        }

        public string Validar()
        {
            var faltan = new List<string>();

            if (string.IsNullOrEmpty(Solicitud)) faltan.Add("solicitud (B)");
            if (string.IsNullOrEmpty(Cedula)) faltan.Add("cedula (J)");
            if (string.IsNullOrEmpty(Comisionado)) faltan.Add("comisionado (K)");
            if (string.IsNullOrEmpty(Rutas)) faltan.Add("rutas (L)");
            if (!FechaInicial.HasValue) faltan.Add("fecha inicial (M)");
            if (!FechaFinal.HasValue) faltan.Add("fecha final (N)");
            if (string.IsNullOrEmpty(Objeto)) faltan.Add("objeto (AF)");

            return faltan.Count == 0
                ? string.Empty
                : "faltan datos: " + string.Join(", ", faltan);
        }

        /// <summary>
        /// Evalúa si la fila entra en las opciones de corrida o indica el motivo de descarte.
        /// </summary>
        public MotivoDescarte EvaluarFiltro(OpcionesSoportes op)
        {
            if (op == null)
            {
                return MotivoDescarte.Ninguno;
            }

            if (op.Fila > 0)
            {
                return Fila == op.Fila ? MotivoDescarte.Ninguno : MotivoDescarte.OtraFila;
            }

            bool filtraFecha = op.FechaInicio.HasValue || op.FechaFin.HasValue;
            if (filtraFecha && !FechaInicial.HasValue)
            {
                return MotivoDescarte.FechaInvalida;
            }

            if (op.FechaInicio.HasValue && FechaInicial.Value.Date < op.FechaInicio.Value.Date)
            {
                return MotivoDescarte.FueraDeRango;
            }

            if (op.FechaFin.HasValue && FechaInicial.Value.Date > op.FechaFin.Value.Date)
            {
                return MotivoDescarte.FueraDeRango;
            }

            if (!string.IsNullOrEmpty(op.Cdp)
                && !string.Equals(SoporteTexto.SoloDigitos(Cdp), SoporteTexto.SoloDigitos(op.Cdp), StringComparison.Ordinal))
            {
                return MotivoDescarte.CdpDistinto;
            }

            return MotivoDescarte.Ninguno;
        }

        public bool PasaFiltros(OpcionesSoportes op)
        {
            return EvaluarFiltro(op) == MotivoDescarte.Ninguno;
        }
    }
}
