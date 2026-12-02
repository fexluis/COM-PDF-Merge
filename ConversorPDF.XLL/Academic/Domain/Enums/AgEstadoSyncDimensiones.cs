namespace ConversorPDF.XLL.Academic.Domain.Enums
{
    /// <summary>
    /// Resultado tipado de la sincronización de dimensiones de decisión de un aula en <c>ag_aula</c> (Fase 2736).
    /// Distingue el estado normal <see cref="NoPersistida"/> de un fallo técnico real (SQL/lock).
    /// </summary>
    public enum AgEstadoSyncDimensiones
    {
        /// <summary>La fila en <c>ag_aula</c> existía y al menos una dimensión fue actualizada.</summary>
        Actualizada,

        /// <summary>La fila en <c>ag_aula</c> existía y sus dimensiones ya coincidían con las solicitadas.</summary>
        SinCambios,

        /// <summary>No existe fila persistida para la identidad <c>(aula_ref, subunidad)</c>; no constituye error técnico.</summary>
        NoPersistida
    }
}
