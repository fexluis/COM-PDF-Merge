using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Utilidades puras de formato, normalización, fechas y nombres de archivo para soportes CUM/INF.
    /// </summary>
    internal static class SoporteTexto
    {
        private static readonly string[] MESES =
        {
            "enero", "febrero", "marzo", "abril", "mayo", "junio",
            "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
        };

        private static readonly string[] DIAS_LETRAS =
        {
            "cero", "un", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve",
            "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis", "diecisiete",
            "dieciocho", "diecinueve", "veinte", "veintiuno", "veintidós", "veintitrés",
            "veinticuatro", "veinticinco", "veintiséis", "veintisiete", "veintiocho",
            "veintinueve", "treinta", "treinta y uno"
        };

        private static readonly string[] FORMATOS_FECHA =
        {
            "dd/MM/yyyy", "d/M/yyyy", "dd-MM-yyyy", "d-M-yyyy",
            "yyyy-MM-dd", "dd/MM/yy", "d/M/yy"
        };

        public static string Colapsar(string texto)
        {
            return Regex.Replace(texto ?? string.Empty, @"\s+", " ").Trim();
        }

        public static string SoloDigitos(string texto)
        {
            return Regex.Replace(texto ?? string.Empty, @"\D", string.Empty);
        }

        public static string NormalizarClave(string texto)
        {
            string plano = Colapsar(texto);
            string sinTildes = plano.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(sinTildes.Length);
            foreach (char c in sinTildes)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark)
                {
                    continue;
                }
                sb.Append(c);
            }
            return sb.ToString().ToUpperInvariant().Trim();
        }

        public static string FechaCorta(DateTime? fecha)
        {
            return fecha.HasValue
                ? fecha.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                : string.Empty;
        }

        public static void PartesFecha(DateTime fecha, out string dia, out string mes, out string anio)
        {
            dia = fecha.ToString("dd", CultureInfo.InvariantCulture);
            mes = fecha.ToString("MM", CultureInfo.InvariantCulture);
            anio = fecha.ToString("yy", CultureInfo.InvariantCulture);
        }

        public static string FechaLarga(DateTime fecha)
        {
            int dia = fecha.Day;
            string letras = DIAS_LETRAS[dia];
            string plural = dia == 1 ? "día" : "días";
            return string.Format(
                CultureInfo.InvariantCulture,
                "{0} ({1:00}) {2} del mes de {3} del año {4}",
                letras, dia, plural, MESES[fecha.Month - 1], fecha.Year);
        }

        public static string NombreComisionado(SoporteFila f)
        {
            return Colapsar(f.Comisionado);
        }

        public static string Objeto(SoporteFila f)
        {
            return Colapsar(f.Objeto).TrimEnd('.', ' ');
        }

        public static string ParrafoCum(SoporteFila f)
        {
            string cargo = Colapsar(f.CargoTercero);
            string trasCedula = cargo.Length == 0 ? "," : ", " + cargo + ",";

            return "Que el señor " + NombreComisionado(f)
                + ", identificado con la cédula de ciudadanía No. " + f.Cedula + trasCedula
                + " cumplió con el desplazamiento autorizado mediante No. de autorización " + f.Solicitud
                + " y fecha de expedición " + FechaCorta(f.FechaExpedicion)
                + " con destino " + Colapsar(f.Rutas) + ","
                + " durante el período comprendido entre el " + FechaCorta(f.FechaInicial)
                + " y el " + FechaCorta(f.FechaFinal) + ","
                + " con el objeto de " + Objeto(f) + ".";
        }

        public static string ParrafoConstancia(SoporteFila f)
        {
            if (!f.FechaExpedicion.HasValue)
            {
                return string.Empty;
            }
            return "Para constancia, se firma en Santiago de Cali, a los " + FechaLarga(f.FechaExpedicion.Value) + ".";
        }

        public static string TextoInformeExcel(SoporteFila f)
        {
            string cargo = Colapsar(f.CargoTercero);
            string trasCedula = cargo.Length == 0 ? "," : " " + cargo + ",";

            return NombreComisionado(f)
                + ", identificado con la cédula de ciudadanía No. " + f.Cedula + trasCedula
                + " realizó el desplazamiento autorizado mediante No. de autorización " + f.Solicitud
                + " y fecha de expedición " + FechaCorta(f.FechaExpedicion)
                + " con destino " + Colapsar(f.Rutas) + ","
                + " en el período comprendido entre el " + FechaCorta(f.FechaInicial)
                + " y el " + FechaCorta(f.FechaFinal) + ","
                + " con el fin de " + Objeto(f) + ".";
        }

        public static string Sanitizar(string texto, int maximo = 150)
        {
            string v = Regex.Replace(texto ?? string.Empty, "[\\\\/:*?\"<>|\\r\\n\\t]", "_");
            v = Regex.Replace(v, @"\s{2,}", " ").Trim();
            v = v.Trim('_', ' ', '.');
            if (v.Length > maximo)
            {
                v = v.Substring(0, maximo).TrimEnd(' ', '_', '-', '.');
            }
            return v;
        }

        public static string NombrePdf(SoporteFila f, string tipo)
        {
            string bruto = f.Solicitud + "-" + f.Cedula + "-" + tipo + "-" + NombreComisionado(f);
            return Sanitizar(bruto) + ".pdf";
        }

        public static DateTime? Fecha(object valor)
        {
            if (valor == null || valor == DBNull.Value)
            {
                return null;
            }

            if (valor is DateTime dt)
            {
                return dt.Date;
            }

            if (valor is double serialNum)
            {
                return FromOaSerial(serialNum);
            }

            if (valor is int || valor is long || valor is decimal || valor is float)
            {
                return FromOaSerial(Convert.ToDouble(valor, CultureInfo.InvariantCulture));
            }

            string v = Convert.ToString(valor, CultureInfo.InvariantCulture);
            if (string.IsNullOrWhiteSpace(v))
            {
                return null;
            }
            v = v.Trim();

            double parsedSerial;
            if (double.TryParse(v, NumberStyles.Any, CultureInfo.InvariantCulture, out parsedSerial))
            {
                DateTime? oa = FromOaSerial(parsedSerial);
                if (oa.HasValue)
                {
                    return oa;
                }
            }

            DateTime exacta;
            if (DateTime.TryParseExact(v, FORMATOS_FECHA, CultureInfo.InvariantCulture, DateTimeStyles.None, out exacta))
            {
                return exacta.Date;
            }

            DateTime libre;
            if (DateTime.TryParse(v, new CultureInfo("es-CO"), DateTimeStyles.None, out libre))
            {
                return libre.Date;
            }

            return null;
        }

        private static DateTime? FromOaSerial(double serial)
        {
            if (serial <= 20000 || serial >= 80000)
            {
                return null;
            }

            try
            {
                return DateTime.FromOADate(serial).Date;
            }
            catch
            {
                return null;
            }
        }
    }
}
