using System;
using System.Runtime.InteropServices;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Utilidades COM para crear instancias propias de Office, liberar referencias y cerrarlas de forma segura.
    /// </summary>
    internal static class SoporteCom
    {
        public static dynamic Crear(string progId)
        {
            Type tipo = Type.GetTypeFromProgID(progId, false);
            if (tipo == null)
            {
                throw new InvalidOperationException("No está instalado '" + progId + "' en este equipo.");
            }

            object instancia = Activator.CreateInstance(tipo);
            if (instancia == null)
            {
                throw new InvalidOperationException("No se pudo crear la instancia de '" + progId + "'.");
            }

            return instancia;
        }

        public static void Liberar(object objeto)
        {
            if (objeto == null)
            {
                return;
            }

            try
            {
                if (Marshal.IsComObject(objeto))
                {
                    Marshal.ReleaseComObject(objeto);
                }
            }
            catch
            {
                // Si el objeto COM ya fue liberado o cerrado, no hay nada que hacer.
            }
        }

        public static void Cerrar(object aplicacion)
        {
            if (aplicacion == null)
            {
                return;
            }

            try
            {
                ((dynamic)aplicacion).Quit();
            }
            catch
            {
                // Word/Excel pueden negarse a cerrar si quedó un diálogo abierto.
            }

            Liberar(aplicacion);
        }
    }
}
