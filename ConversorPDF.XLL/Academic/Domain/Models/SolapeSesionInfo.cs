using System;
using ConversorPDF.XLL.Academic.Domain.Enums;

namespace ConversorPDF.XLL.Academic.Domain.Models
{
    /// <summary>
    /// Detalle de un solape de programación detectado respecto a una sesión contraparte
    /// para la alerta visual y tooltip de la vista por asignaturas (Ronda 610, Fase 2664).
    /// </summary>
    public class SolapeSesionInfo
    {
        /// <summary>Identificador de la sesión contraparte con la que ocurre el solape.</summary>
        public int IdSesionContraparte { get; set; }

        /// <summary>Tipo de solape detectado (<see cref="TipoSolapeSesion.MismaCohorte"/>, <see cref="TipoSolapeSesion.MismoSalon"/> o <see cref="TipoSolapeSesion.Ambos"/>).</summary>
        public TipoSolapeSesion Tipo { get; set; }

        /// <summary>Fecha del día en el que ocurre el solape.</summary>
        public DateTime Fecha { get; set; }

        /// <summary>Horario textual de la sesión contraparte.</summary>
        public string HorarioContraparte { get; set; }

        /// <summary>Nombre de la asignatura de la sesión contraparte.</summary>
        public string AsignaturaContraparte { get; set; }

        /// <summary>Semestre/grupo de la sesión contraparte (ej. "I-A").</summary>
        public string SemestreContraparte { get; set; }

        /// <summary>Sede o ciudad de la sesión contraparte.</summary>
        public string SedeContraparte { get; set; }

        /// <summary>Identificador de sede de la sesión contraparte para desambiguar sedes homónimas (Fase 2691).</summary>
        public int IdSedeContraparte { get; set; }

        /// <summary>Abreviatura o nombre del programa de la sesión contraparte (Fase 2688).</summary>
        public string ProgramaContraparte { get; set; }

        /// <summary>Nombre del docente de la sesión contraparte.</summary>
        public string DocenteContraparte { get; set; }

        /// <summary>Identificador del salón físico de la contraparte (<c>"AULA:{IdAula}"</c>) o cadena vacía si no tiene aula física asignada (Fase 2671).</summary>
        public string SalonContraparte { get; set; }
    }
}
