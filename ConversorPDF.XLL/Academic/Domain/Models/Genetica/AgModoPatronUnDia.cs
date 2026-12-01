namespace ConversorPDF.XLL.Academic.Domain.Models.Genetica
{
    /// <summary>
    /// Modo de resolución cuando se detecta un patrón de un solo día en entrada/catálogo (Fase 2575).
    /// </summary>
    public enum AgModoPatronUnDia
    {
        /// <summary>
        /// Rechaza la asignación con un fallo explícito (política por defecto).
        /// </summary>
        Rechazar,

        /// <summary>
        /// Completa determinísticamente el segundo día más cercano dentro de la ventana del aula.
        /// </summary>
        Completar
    }
}
