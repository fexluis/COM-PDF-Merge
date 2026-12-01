using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Models;

namespace ConversorPDF.XLL.Academic.Application.Services
{
    /// <summary>
    /// Formateador puro de sufijo de jornada (<c>"M"</c> / <c>"T"</c>) para celdas de horas
    /// en exportación de calendarios. Centraliza la regla de negocio de sufijación: solo aplica
    /// a sábados con exactamente 4 h totales y una única franja canónica de 4 h
    /// (<c>08:00–12:00</c> → <c>"4M"</c>, <c>13:00–17:00</c> → <c>"4T"</c>); cualquier otro caso
    /// permanece numérico sin sufijo (Rondas 620–621, Fases 2707, 2709 y 2711).
    /// Declarado <c>internal</c> para evitar su exportación automática como UDF en Excel-DNA
    /// (<c>ExplicitExports="false"</c>).
    /// </summary>
    internal static class JornadaHorasFormatter
    {
        private static readonly TimeSpan InicioM = new TimeSpan(8, 0, 0);
        private static readonly TimeSpan FinM4 = new TimeSpan(12, 0, 0);
        private static readonly TimeSpan InicioT = new TimeSpan(13, 0, 0);
        private static readonly TimeSpan FinT4 = new TimeSpan(17, 0, 0);

        /// <summary>
        /// Construye el valor a volcar en la celda del calendario para un día concreto (Fase 2711).
        /// Devuelve <c>"4M"</c> o <c>"4T"</c> únicamente cuando <paramref name="fecha"/> es sábado,
        /// el total del día es exactamente 4 h y todas las sesiones del día comparten la misma
        /// franja canónica de 4 h (<c>08:00–12:00</c> o <c>13:00–17:00</c>); en cualquier otro caso
        /// devuelve el total numérico (<see cref="double"/>) o <c>null</c> si no hay sesiones.
        /// </summary>
        /// <param name="fecha">Fecha de la columna evaluada.</param>
        /// <param name="sesionesDia">Sesiones de la vinculación correspondientes a <paramref name="fecha"/>.</param>
        /// <returns><c>"4M"</c>, <c>"4T"</c>, <see cref="double"/> con las horas del día o <c>null</c>.</returns>
        internal static object ConstruirValorCeldaDia(DateTime fecha, IReadOnlyList<SesionListItem> sesionesDia)
        {
            if (sesionesDia == null || sesionesDia.Count == 0)
            {
                return null;
            }

            double horasDia = sesionesDia.Sum(s => s.Horas);

            // Único caso con sufijo: sábado, exactamente 4 h y una sola franja canónica de 4 h.
            if (fecha.DayOfWeek == DayOfWeek.Saturday && Math.Abs(horasDia - 4.0) < 0.001)
            {
                var sufijos = sesionesDia
                    .Select(s => ObtenerSufijo(fecha, s.HorarioSesion))
                    .Distinct()
                    .ToList();

                if (sufijos.Count == 1 && sufijos[0] != null)
                {
                    return Formatear(horasDia, sufijos[0]);
                }
            }

            return horasDia;
        }

        /// <summary>
        /// Devuelve <c>"M"</c> o <c>"T"</c> únicamente cuando <paramref name="fecha"/> es sábado
        /// y <paramref name="horarioSesion"/> corresponde exactamente a una franja canónica de 4 h
        /// (<c>08:00–12:00</c> o <c>13:00–17:00</c>); devuelve <c>null</c> en cualquier otro caso.
        /// </summary>
        /// <param name="fecha">Fecha de la sesión evaluada.</param>
        /// <param name="horarioSesion">Texto del horario de la sesión (ej. <c>"08:00 A 12:00"</c>).</param>
        /// <returns><c>"M"</c>, <c>"T"</c> o <c>null</c>.</returns>
        internal static string ObtenerSufijo(DateTime fecha, string horarioSesion)
        {
            if (fecha.DayOfWeek != DayOfWeek.Saturday)
            {
                return null;
            }

            var franja = HorarioSesionParser.TryParse(horarioSesion);
            if (franja.IsFailure)
            {
                return null;
            }

            var f = franja.Value;
            if (f.Inicio == InicioM && f.Fin == FinM4)
            {
                return "M";
            }

            if (f.Inicio == InicioT && f.Fin == FinT4)
            {
                return "T";
            }

            return null;
        }

        /// <summary>
        /// Formatea las horas con cultura invariante concatenadas al sufijo de jornada.
        /// </summary>
        /// <param name="horas">Cantidad de horas del día.</param>
        /// <param name="sufijo">Sufijo de jornada (<c>"M"</c> o <c>"T"</c>).</param>
        /// <returns>Representación textual (ej. <c>"4M"</c>, <c>"4T"</c>).</returns>
        internal static string Formatear(double horas, string sufijo)
        {
            return horas.ToString("0.#", CultureInfo.InvariantCulture) + sufijo;
        }
    }
}
