namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories
{
    /// <summary>
    /// Estrategia de evaluación de exclusiones de asignaturas del AG disponible en el vault, resuelta una única
    /// vez por operación (Fases 2789 y 2793). Vive en la capa de persistencia porque describe qué objeto de
    /// esquema (vista o tablas base) se usa para filtrar, no una regla de dominio.
    /// </summary>
    internal enum AgModoExclusion
    {
        /// <summary>La vista <c>ag_asignaturas_excluidas</c> (V88) está disponible.</summary>
        Vista,

        /// <summary>Falta la vista, pero existen <c>ag_exclusion_asignatura</c>, <c>programas</c> y <c>asignaturas</c> con columnas válidas.</summary>
        TablasBase,

        /// <summary>Vault pre-V88 o esquema incompleto sin catálogo de exclusiones aplicable.</summary>
        SinExclusion
    }
}
