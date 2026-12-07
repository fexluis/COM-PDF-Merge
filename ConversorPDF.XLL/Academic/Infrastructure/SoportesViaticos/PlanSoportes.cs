using System.Collections.Generic;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Política pura de planificación de tareas viables y descartadas (sin dependencias COM) para soportes CUM/INF.
    /// </summary>
    internal static class PlanSoportes
    {
        public static PlanSoportesResultado Construir(IEnumerable<SoporteFila> pendientes)
        {
            var r = new PlanSoportesResultado();
            if (pendientes == null)
            {
                return r;
            }

            foreach (SoporteFila f in pendientes)
            {
                if (!string.IsNullOrEmpty(f.Validar()))
                {
                    r.DescartadasPorDatos++;
                    r.Descartadas.Add(new KeyValuePair<SoporteFila, MotivoPlan>(f, MotivoPlan.DatosIncompletos));
                    continue;
                }

                string doc;
                string hoja;
                if (!f.TryObtenerPlantilla(out doc, out hoja))
                {
                    r.DescartadasPorPlantilla++;
                    r.Descartadas.Add(new KeyValuePair<SoporteFila, MotivoPlan>(f, MotivoPlan.SinPlantilla));
                    continue;
                }

                if (f.RequiereInf)
                {
                    r.Viables.Add(new KeyValuePair<SoporteFila, TipoSoporte>(f, TipoSoporte.Inf));
                }

                if (f.RequiereCum)
                {
                    r.Viables.Add(new KeyValuePair<SoporteFila, TipoSoporte>(f, TipoSoporte.Cum));
                }
            }

            return r;
        }
    }
}
