using System;
using System.Collections.Generic;

namespace ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos
{
    /// <summary>
    /// Constantes de columnas, celdas, estados, directores y rutas para la generación de soportes CUM/INF.
    /// </summary>
    internal static class SoportesConstants
    {
        public const string SHEET_CONSULTAS = "CONSULTAS";

        public const int COL_SOLICITUD = 2;      // B
        public const int COL_VALOR = 4;          // D
        public const int COL_INFORME = 8;        // H
        public const int COL_DEPENDENCIA = 9;    // I
        public const int COL_CEDULA = 10;        // J
        public const int COL_COMISIONADO = 11;   // K
        public const int COL_RUTAS = 12;         // L
        public const int COL_F_INICIAL = 13;     // M
        public const int COL_F_FINAL = 14;       // N
        public const int COL_CDP = 18;           // R
        public const int COL_RP = 19;            // S
        public const int COL_CARGO_TERCERO = 27; // AA
        public const int COL_OBJETO = 32;        // AF
        public const int COL_DIRECTOR = 36;      // AJ
        public const int COL_MAX = 36;

        public const int FILA_ENCABEZADO = 1;
        public const string TEXTO_B1_ESPERADO = "SOLICITUD";
        public const int DIAS_EXPEDICION = 4;

        public const string ESTADO_SIN_INFORME = "SIN INFORME";
        public const string ESTADO_FALTA_CUM = "FALTA CUM";
        public const string ESTADO_FALTA_INF = "FALTA INF";

        public static readonly string[] ESTADOS_IGNORADOS =
        {
            "VERIFICADO", "ANULADA", "REVOCADA", "RECHAZADA", "REINTEGRO"
        };

        public const string TIPO_CUM = "CUM";
        public const string TIPO_INF = "INF";

        public const string PLANTILLA_XLSX = "GF-FO-032V2.xlsx";

        // Cada director tiene su propia plantilla certificada (GF-FO-031V2-<DIRECTOR>.doc).
        // NO mapear ningun director a una plantilla compartida: "GF-FO-031V2.doc" es la
        // plantilla generica historica, se conserva solo como respaldo y NO se usa en DIRECTORES.
        public const string DOC_ULDY = "GF-FO-031V2-ULDY.doc";
        public const string DOC_CARMEN = "GF-FO-031V2-CARMEN.doc";
        public const string DOC_JACINTO = "GF-FO-031V2-JACINTO.doc";
        public const string DOC_MAURICIO = "GF-FO-031V2-MAURICIO.doc";

        public static readonly Dictionary<string, KeyValuePair<string, string>> DIRECTORES =
            new Dictionary<string, KeyValuePair<string, string>>(StringComparer.Ordinal)
            {
                { "ULDY MARINA CABAS", new KeyValuePair<string, string>(DOC_ULDY, "ULDY") },
                { "CARMEN MARLENE ROJAS", new KeyValuePair<string, string>(DOC_CARMEN, "CAPACITACION") },
                { "JACINTO PINEDA JIMENEZ", new KeyValuePair<string, string>(DOC_JACINTO, "JACINTO") },
                { "MAURICIO GOLDMAN SANDACZ", new KeyValuePair<string, string>(DOC_MAURICIO, "MAURICIO") }
            };

        public const string CELDA_EXP_DD = "D7";
        public const string CELDA_EXP_MM = "E7";
        public const string CELDA_EXP_AA = "F7";
        public const string CELDA_NOMBRE = "D8";
        public const string CELDA_SOLICITUD = "M7";
        public const string CELDA_CEDULA = "D10";
        public const string CELDA_RP = "M10";
        public const string CELDA_DEPENDENCIA = "D12";
        public const string CELDA_DIRECTOR = "M12";
        public const string CELDA_INI_DD = "B19";
        public const string CELDA_INI_MM = "C19";
        public const string CELDA_INI_AA = "D19";
        public const string CELDA_FIN_DD = "F19";
        public const string CELDA_FIN_MM = "G19";
        public const string CELDA_FIN_AA = "H19";
        public const string CELDA_DESTINO = "J19";
        public const string CELDA_VALOR = "N28";
        public const string CELDA_OBJETO = "B26";
        public const string CELDA_INFORME = "B32";

        public static readonly string[] CELDAS_FECHA_TEXTO =
        {
            CELDA_EXP_DD, CELDA_EXP_MM, CELDA_EXP_AA,
            CELDA_INI_DD, CELDA_INI_MM, CELDA_INI_AA,
            CELDA_FIN_DD, CELDA_FIN_MM, CELDA_FIN_AA
        };

        public const string TEXTO_A_REEMPLAZAR = "Que el señor";
        public const long TAMANO_MINIMO_PDF = 2000;
    }
}
