namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Motivo por el cual una fila de CONSULTAS queda excluida de una corrida de soportes.
    /// </summary>
    internal enum MotivoDescarte
    {
        Ninguno,
        OtraFila,
        FechaInvalida,
        FueraDeRango,
        CdpDistinto
    }
}
