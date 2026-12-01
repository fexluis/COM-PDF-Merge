using System;

namespace ConversorPDF.XLL.Academic.Domain.Enums
{
    /// <summary>
    /// Clasificación combinable de solapes de programación entre dos sesiones no-Plataforma
    /// en la misma fecha con franjas horarias traslapadas (Ronda 610, Fase 2664).
    /// </summary>
    [Flags]
    public enum TipoSolapeSesion
    {
        /// <summary>Sin solape detectado.</summary>
        Ninguno = 0,

        /// <summary>Misma cohorte académica (periodo, subunidad, sede, programa y semestre) con distinta asignatura.</summary>
        MismaCohorte = 1,

        /// <summary>Mismo salón físico (<c>IdAula &gt; 0</c>) compartido en franja traslapada.</summary>
        MismoSalon = 2,

        /// <summary>Coincide simultáneamente la misma cohorte (distinta asignatura) y el mismo salón físico.</summary>
        Ambos = MismaCohorte | MismoSalon
    }
}
