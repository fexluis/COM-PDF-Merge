using System.Globalization;
using System.Text;

namespace ConversorPDF.XLL.Academic.Domain.Models.Genetica
{
    /// <summary>
    /// Clave canónica de subunidad compartida por migraciones, repositorio, fábrica y sincronización de dimensiones (Fase 2739).
    /// Elimina divergencias por espacios, caja (<c>'Valle'</c> vs <c>'VALLE'</c>) y diacríticos (<c>'Boyacá'</c> vs <c>'BOYACA'</c>).
    /// </summary>
    public static class AgSubunidadKey
    {
        /// <summary>
        /// Normaliza una subunidad a su forma canónica comparable: recorte de espacios, remoción de diacríticos Unicode
        /// y conversión a mayúsculas invariantes. Retorna cadena vacía si el valor es nulo o solo espacios.
        /// Nombre sin colisión con otras funciones estáticas públicas para el registro de Excel-DNA 1.8 (Fase 2759).
        /// </summary>
        /// <param name="valor">Subunidad cruda proveniente de BD, nodo o contexto.</param>
        /// <returns>Clave canónica normalizada o <see cref="string.Empty"/>.</returns>
        public static string NormalizarSubunidad(string valor)
        {
            if (string.IsNullOrWhiteSpace(valor))
            {
                return string.Empty;
            }

            string descompuesto = valor.Trim().Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(descompuesto.Length);
            for (int i = 0; i < descompuesto.Length; i++)
            {
                char c = descompuesto[i];
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                {
                    sb.Append(c);
                }
            }

            return sb.ToString().Normalize(NormalizationForm.FormC).ToUpperInvariant();
        }
    }
}
