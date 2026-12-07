using System.Collections.Generic;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Plan completo de tareas viables y filas descartadas producido por PlanSoportes.
    /// </summary>
    internal sealed class PlanSoportesResultado
    {
        public List<KeyValuePair<SoporteFila, TipoSoporte>> Viables { get; } = new List<KeyValuePair<SoporteFila, TipoSoporte>>();
        public List<KeyValuePair<SoporteFila, MotivoPlan>> Descartadas { get; } = new List<KeyValuePair<SoporteFila, MotivoPlan>>();
        public int DescartadasPorDatos { get; set; }
        public int DescartadasPorPlantilla { get; set; }
    }
}
