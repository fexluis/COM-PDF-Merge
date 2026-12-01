using System;
using System.Text.RegularExpressions;
using ConversorPDF.XLL.Academic.Domain.Models;
using CSharpFunctionalExtensions;

namespace ConversorPDF.XLL.Academic.Application.Services
{
    /// <summary>
    /// Servicio de aplicación para parsear cadenas de horario en estructuras FranjaHoraria.
    /// Soporta separadores <c>A</c>, <c>A LAS</c> y guiones (<c>-</c>, <c>–</c>, <c>—</c>),
    /// así como designadores <c>AM</c>/<c>PM</c>/<c>A.M.</c>/<c>P.M.</c>/<c>M</c> con o sin espacio (Fase 2714).
    /// </summary>
    public static class HorarioSesionParser
    {
        // Fase 2714: separador tolerante ("A", "A LAS" delimitados por espacios para no partir "AM", o guiones "-", "–", "—").
        private static readonly Regex RangoRegex = new Regex(
            @"^(.*?)(?:\s+A(?:\s+LAS)?\s+|\s*[-–—]\s*)(.*?)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// Intenta extraer la franja horaria desde una cadena de texto como
        /// <c>"6:00 PM A 10:00 PM"</c>, <c>"8:00AM A 12:00M"</c>, <c>"08:00-12:00"</c> o <c>"13:00–17:00"</c>.
        /// </summary>
        public static Result<FranjaHoraria> TryParse(string horarioText)
        {
            if (string.IsNullOrWhiteSpace(horarioText))
            {
                return Result.Failure<FranjaHoraria>("El texto del horario está vacío.");
            }

            // Limpieza básica y normalización de designadores (Fase 2714)
            string cleanedText = horarioText.Trim().ToUpperInvariant();
            cleanedText = Regex.Replace(cleanedText, @"A\.M\.", "AM", RegexOptions.IgnoreCase);
            cleanedText = Regex.Replace(cleanedText, @"P\.M\.", "PM", RegexOptions.IgnoreCase);

            // Reemplazar variaciones de "12:00 M", "12:00M", "12 M", "12:30 M" por "PM"
            // Se asume que "M" en este contexto significa Mediodía/PM.
            cleanedText = Regex.Replace(cleanedText, @"\b(12(?::[0-5][0-9])?)\s*M\b", "$1 PM", RegexOptions.IgnoreCase);

            // Insertar espacio único entre dígito y designador AM/PM (ej. "8:00AM" -> "8:00 AM")
            cleanedText = Regex.Replace(cleanedText, @"(?<=\d)\s*(AM|PM)\b", " $1", RegexOptions.IgnoreCase);

            // Buscar el patrón "INICIO <sep> FIN"
            var match = RangoRegex.Match(cleanedText);
            if (!match.Success)
            {
                return Result.Failure<FranjaHoraria>($"Formato no reconocido: '{horarioText}'.");
            }

            string startStr = match.Groups[1].Value.Trim();
            string endStr = match.Groups[2].Value.Trim();

            // Formatos permitidos (incluye variantes sin espacio antes de AM/PM)
            string[] formats = new[] { "h:mm tt", "hh:mm tt", "H:mm", "HH:mm", "h tt", "hh tt", "h:mmtt", "hh:mmtt" };

            if (!DateTime.TryParseExact(startStr, formats, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out DateTime startDt))
            {
                return Result.Failure<FranjaHoraria>($"No se pudo parsear la hora de inicio: '{startStr}'.");
            }

            if (!DateTime.TryParseExact(endStr, formats, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out DateTime endDt))
            {
                return Result.Failure<FranjaHoraria>($"No se pudo parsear la hora de fin: '{endStr}'.");
            }

            try
            {
                var franja = new FranjaHoraria(startDt.TimeOfDay, endDt.TimeOfDay);
                return Result.Success(franja);
            }
            catch (ArgumentException ex)
            {
                return Result.Failure<FranjaHoraria>(ex.Message);
            }
        }
    }
}
