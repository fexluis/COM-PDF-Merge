using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text.RegularExpressions;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Core.Helpers;
using Dapper;

namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations
{
    /// <summary>
    /// V87: Garantiza la identidad única lógica <c>(aula_ref, subunidad)</c> en <c>ag_aula</c> (Fases 2733, 2739, 2740, 2751, 2753 y 2755).
    /// Normaliza <c>subunidad</c> mediante la clave canónica <see cref="AgSubunidadKey.NormalizarSubunidad"/> (espacios, caja y diacríticos)
    /// y <c>aula_ref</c> con <c>TRIM</c> + <c>UPPER</c> invariante tanto en <c>ag_aula</c> como en <c>ag_arbol_nodo</c>
    /// (resolviendo colisiones de <c>uq_ag_arbol_nodo</c>); descubre dinámicamente las tablas hijas con columnas <c>id_aula</c>/<c>idaula</c>
    /// y sus restricciones PK/UNIQUE vía <c>PRAGMA table_info</c>/<c>PRAGMA index_list</c>/<c>PRAGMA index_info</c>;
    /// deduplica filas con <c>aula_ref</c> no vacío reasignando referencias antes de eliminar duplicados; y crea el índice
    /// único parcial <c>ux_ag_aula_ref_subunidad</c> (<c>WHERE aula_ref &lt;&gt; ''</c>) para preservar aulas DEMO/legacy.
    /// Al ser <see cref="IMigrationTolerante"/> con <see cref="Aditiva"/> = <c>true</c>, propaga fallos transitorios o de
    /// esquema indeterminado para que <see cref="SchemaMigrator"/> omita registrar la versión 87 y reintente en el próximo arranque.
    /// </summary>
    public sealed class MigrationV87_IdentidadAulaRef : IMigration, IMigrationTolerante
    {
        private static readonly Regex IdentificadorSeguro =
            new Regex(@"^[A-Za-z_][A-Za-z0-9_]{0,127}$", RegexOptions.Compiled);

        private sealed class FilaNormalizacion
        {
            public long Id { get; set; }
            public string AulaRef { get; set; }
            public string Subunidad { get; set; }
        }

        private sealed class ParDuplicado
        {
            public string AulaRef { get; set; }
            public string Subunidad { get; set; }
        }

        private sealed class ReferenciaHija
        {
            public string Tabla { get; set; }
            public string Columna { get; set; }
            public List<List<string>> ClavesUnicasOtrasColumnas { get; set; }

            /// <summary>
            /// Indica que la tabla posee un índice único total (o PK) compuesto únicamente por la columna de aula
            /// (relación 1-a-1). Sólo en ese caso la fusión debe eliminar la fila del aula descartada.
            /// Los índices parciales no cuentan: permiten duplicados históricos fuera del predicado.
            /// </summary>
            public bool TieneUnicoTotalSoloColumna { get; set; }
        }

        /// <inheritdoc />
        public int Version => 87;

        /// <inheritdoc />
        public string Name => "IdentidadAulaRef";

        /// <inheritdoc />
        public bool Aditiva => true;

        /// <summary>
        /// Normaliza <c>subunidad</c> (<see cref="AgSubunidadKey.NormalizarSubunidad"/>) y <c>aula_ref</c>, descubre dinámicamente
        /// todas las tablas hijas con columnas <c>id_aula</c>/<c>idaula</c>, fusiona duplicados de <c>(aula_ref, subunidad)</c>
        /// conservando la fila prioritaria (referenciada por <c>ag_corrida</c>, dimensiones más completas, menor <c>id</c>)
        /// con resolución genérica de colisiones PK/UNIQUE, y crea el índice único parcial <c>ux_ag_aula_ref_subunidad</c>.
        /// </summary>
        /// <param name="connection">Conexión SQLite abierta.</param>
        /// <param name="transaction">Transacción activa opcional.</param>
        public void Up(IDbConnection connection, IDbTransaction transaction = null)
        {
            var estadoTabla = SqliteHelper.TablaExiste(connection, "ag_aula", transaction);
            if (estadoTabla == ExistenciaSql.Indeterminada)
            {
                throw new InvalidOperationException(
                    "[V87] Esquema indeterminado al verificar existencia de 'ag_aula'.");
            }

            if (estadoTabla == ExistenciaSql.NoExiste)
            {
                return;
            }

            var estadoAulaRef = SqliteHelper.ColumnaExiste(connection, "ag_aula", "aula_ref", transaction);
            var estadoSubunidad = SqliteHelper.ColumnaExiste(connection, "ag_aula", "subunidad", transaction);
            if (estadoAulaRef == ExistenciaSql.Indeterminada || estadoSubunidad == ExistenciaSql.Indeterminada)
            {
                throw new InvalidOperationException(
                    "[V87] Esquema indeterminado al verificar columnas 'aula_ref'/'subunidad' en 'ag_aula'.");
            }

            if (estadoAulaRef == ExistenciaSql.NoExiste || estadoSubunidad == ExistenciaSql.NoExiste)
            {
                return;
            }

            // 1) Normalizar subunidad con la clave canónica AgSubunidadKey (TRIM + sin diacríticos + UPPER invariante)
            //    y aula_ref con TRIM + UPPER en ag_aula y ag_arbol_nodo (Fases 2739, 2753 y 2755).
            NormalizarClavesAgAula(connection, transaction);
            NormalizarClavesAgArbolNodo(connection, transaction);

            // 2) Descubrir dinámicamente todas las tablas/columnas que referencian ag_aula.id y sus índices PK/UNIQUE (Fase 2740)
            var referenciasHijas = DescubrirReferenciasHijas(connection, transaction);
            var refCorrida = referenciasHijas.FirstOrDefault(r =>
                string.Equals(r.Tabla, "ag_corrida", StringComparison.OrdinalIgnoreCase));

            bool tieneJornada = SqliteHelper.ColumnaExiste(connection, "ag_aula", "jornada", transaction) == ExistenciaSql.Existe;
            bool tieneDiasVentana = SqliteHelper.ColumnaExiste(connection, "ag_aula", "dias_ventana", transaction) == ExistenciaSql.Existe;
            bool tieneHorasDia = SqliteHelper.ColumnaExiste(connection, "ag_aula", "horas_dia", transaction) == ExistenciaSql.Existe;

            var duplicados = connection.Query<ParDuplicado>(@"
SELECT aula_ref AS AulaRef, subunidad AS Subunidad
FROM ag_aula
WHERE aula_ref <> ''
GROUP BY aula_ref, subunidad
HAVING COUNT(*) > 1;",
                transaction: transaction).ToList();

            if (duplicados.Count > 0)
            {
                string ordenCorrida = refCorrida != null
                    ? $"CASE WHEN EXISTS (SELECT 1 FROM \"{refCorrida.Tabla}\" c WHERE c.\"{refCorrida.Columna}\" = a.id) THEN 0 ELSE 1 END ASC,"
                    : string.Empty;

                var terminosDimensiones = new List<string>();
                if (tieneJornada)
                {
                    terminosDimensiones.Add("CASE WHEN TRIM(COALESCE(a.jornada, '')) <> '' THEN 1 ELSE 0 END");
                }
                if (tieneDiasVentana)
                {
                    terminosDimensiones.Add("CASE WHEN TRIM(COALESCE(a.dias_ventana, '')) <> '' THEN 1 ELSE 0 END");
                }
                if (tieneHorasDia)
                {
                    terminosDimensiones.Add("CASE WHEN COALESCE(a.horas_dia, 0) > 0 THEN 1 ELSE 0 END");
                }

                string ordenDimensiones = terminosDimensiones.Count > 0
                    ? $"({string.Join(" + ", terminosDimensiones)}) DESC,"
                    : string.Empty;

                string sqlOrdenarIds = $@"
SELECT a.id
FROM ag_aula a
WHERE a.aula_ref = @Ref AND a.subunidad = @Sub
ORDER BY
    {ordenCorrida}
    {ordenDimensiones}
    a.id ASC;";

                foreach (var par in duplicados)
                {
                    var ids = connection.Query<long>(
                        sqlOrdenarIds,
                        new { Ref = par.AulaRef, Sub = par.Subunidad },
                        transaction: transaction).ToList();

                    if (ids.Count <= 1)
                    {
                        continue;
                    }

                    long idConservado = ids[0];
                    var idsDescartados = ids.Skip(1).ToList();

                    foreach (var refHija in referenciasHijas)
                    {
                        ReasignarReferenciaHija(connection, transaction, refHija, idConservado, idsDescartados);
                    }

                    connection.Execute(
                        "DELETE FROM ag_aula WHERE id IN @IdsDescartados;",
                        new { IdsDescartados = idsDescartados },
                        transaction: transaction);

                    LoggerHelper.Warning(
                        $"[V87] Aulas duplicadas fusionadas para ('{par.AulaRef}', '{par.Subunidad}'): conservado id={idConservado}, fusionados=[{string.Join(",", idsDescartados)}].");
                }
            }

            // 3) Verificar que no persistan duplicados y crear siempre el índice único (Fase 2751):
            //    nunca registrar versión 87 sin la garantía de identidad (aula_ref, subunidad).
            int duplicadosRestantes = connection.ExecuteScalar<int>(@"
SELECT COUNT(*)
FROM (
    SELECT 1
    FROM ag_aula
    WHERE aula_ref <> ''
    GROUP BY aula_ref, subunidad
    HAVING COUNT(*) > 1
);",
                transaction: transaction);

            if (duplicadosRestantes > 0)
            {
                throw new InvalidOperationException(
                    $"[V87] Persisten {duplicadosRestantes} par(es) duplicado(s) en ag_aula tras la fusión; se aborta para no registrar la versión sin índice único.");
            }

            connection.Execute(@"
CREATE UNIQUE INDEX IF NOT EXISTS ux_ag_aula_ref_subunidad
ON ag_aula(aula_ref, subunidad)
WHERE aula_ref <> '';",
                transaction: transaction);
        }

        private static void NormalizarClavesAgAula(IDbConnection connection, IDbTransaction transaction)
        {
            var filas = connection.Query<FilaNormalizacion>(
                "SELECT id AS Id, aula_ref AS AulaRef, subunidad AS Subunidad FROM ag_aula;",
                transaction: transaction).ToList();

            const string sqlUpdate = "UPDATE ag_aula SET aula_ref = @AulaRef, subunidad = @Subunidad WHERE id = @Id;";

            foreach (var fila in filas)
            {
                // Fase 2753: normalizar también caja de aula_ref (segmentos ASCII en mayúsculas invariantes)
                string refNorm = (fila.AulaRef ?? string.Empty).Trim().ToUpperInvariant();
                string subNorm = AgSubunidadKey.NormalizarSubunidad(fila.Subunidad);

                bool cambio = fila.AulaRef == null
                    || fila.Subunidad == null
                    || !string.Equals(fila.AulaRef, refNorm, StringComparison.Ordinal)
                    || !string.Equals(fila.Subunidad, subNorm, StringComparison.Ordinal);

                if (cambio)
                {
                    connection.Execute(
                        sqlUpdate,
                        new { Id = fila.Id, AulaRef = refNorm, Subunidad = subNorm },
                        transaction: transaction);
                }
            }
        }

        /// <summary>
        /// Canoniza <c>ag_arbol_nodo.aula_ref</c> a mayúsculas invariantes en pareja con <c>ag_aula</c>,
        /// resolviendo previamente cualquier colisión contra <c>uq_ag_arbol_nodo(idarbol, aula_ref)</c> (Fase 2755).
        /// </summary>
        private static void NormalizarClavesAgArbolNodo(IDbConnection connection, IDbTransaction transaction)
        {
            var estadoTabla = SqliteHelper.TablaExiste(connection, "ag_arbol_nodo", transaction);
            if (estadoTabla == ExistenciaSql.Indeterminada)
            {
                throw new InvalidOperationException(
                    "[V87] Esquema indeterminado al verificar existencia de 'ag_arbol_nodo'.");
            }

            if (estadoTabla == ExistenciaSql.NoExiste)
            {
                return;
            }

            var estadoRef = SqliteHelper.ColumnaExiste(connection, "ag_arbol_nodo", "aula_ref", transaction);
            var estadoArbol = SqliteHelper.ColumnaExiste(connection, "ag_arbol_nodo", "idarbol", transaction);
            if (estadoRef == ExistenciaSql.Indeterminada || estadoArbol == ExistenciaSql.Indeterminada)
            {
                throw new InvalidOperationException(
                    "[V87] Esquema indeterminado al verificar columnas 'idarbol'/'aula_ref' en 'ag_arbol_nodo'.");
            }

            if (estadoRef != ExistenciaSql.Existe || estadoArbol != ExistenciaSql.Existe)
            {
                return;
            }

            // Fase 2757: acotar la deduplicación y canonización únicamente a filas con aula_ref no vacío,
            // preservando todos los nodos legítimos sin aula_ref (simétrico con ag_aula).
            int eliminados = connection.Execute(@"
DELETE FROM ag_arbol_nodo
WHERE TRIM(COALESCE(aula_ref, '')) <> ''
  AND id NOT IN (
      SELECT MIN(id)
      FROM ag_arbol_nodo
      WHERE TRIM(COALESCE(aula_ref, '')) <> ''
      GROUP BY idarbol, UPPER(TRIM(COALESCE(aula_ref, '')))
  );",
                transaction: transaction);

            if (eliminados > 0)
            {
                LoggerHelper.Warning(
                    $"[V87] Eliminados {eliminados} nodo(s) duplicado(s) en ag_arbol_nodo por colisión de caja en (idarbol, aula_ref).");
            }

            connection.Execute(@"
UPDATE ag_arbol_nodo
SET aula_ref = UPPER(TRIM(COALESCE(aula_ref, '')))
WHERE TRIM(COALESCE(aula_ref, '')) <> ''
  AND aula_ref <> UPPER(TRIM(COALESCE(aula_ref, '')));",
                transaction: transaction);
        }

        private static List<ReferenciaHija> DescubrirReferenciasHijas(IDbConnection connection, IDbTransaction transaction)
        {
            var tablas = connection.Query<string>(@"
SELECT name
FROM sqlite_master
WHERE type = 'table'
  AND name <> 'ag_aula'
  AND name NOT GLOB 'sqlite_*'
  AND name NOT GLOB 'crsql_*'
  AND substr(name, 1, 2) <> '__'
ORDER BY name ASC;",
                transaction: transaction).ToList();

            var resultado = new List<ReferenciaHija>();

            foreach (string tabla in tablas)
            {
                if (string.IsNullOrWhiteSpace(tabla) || !IdentificadorSeguro.IsMatch(tabla))
                {
                    continue;
                }

                var infoCols = connection.Query($"PRAGMA table_info(\"{tabla}\");", transaction: transaction).ToList();
                var colsAula = new List<string>();
                var colsPk = new List<string>();

                foreach (var row in infoCols)
                {
                    var dict = (IDictionary<string, object>)row;
                    string colName = dict.TryGetValue("name", out var nVal) ? nVal?.ToString() : null;
                    if (string.IsNullOrWhiteSpace(colName) || !IdentificadorSeguro.IsMatch(colName))
                    {
                        continue;
                    }

                    if (string.Equals(colName, "id_aula", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(colName, "idaula", StringComparison.OrdinalIgnoreCase))
                    {
                        colsAula.Add(colName);
                    }

                    if (dict.TryGetValue("pk", out var pkVal) && pkVal != null && Convert.ToInt32(pkVal) > 0)
                    {
                        colsPk.Add(colName);
                    }
                }

                if (colsAula.Count == 0)
                {
                    continue;
                }

                // Recolectar los índices únicos totales (no parciales) de la tabla vía PRAGMA index_list + PRAGMA index_info (Fase 2745)
                var indicesUnicos = new List<List<string>>();
                var idxList = connection.Query($"PRAGMA index_list(\"{tabla}\");", transaction: transaction).ToList();
                foreach (var idxRow in idxList)
                {
                    var dict = (IDictionary<string, object>)idxRow;
                    bool esUnico = dict.TryGetValue("unique", out var uVal) && uVal != null && Convert.ToInt32(uVal) == 1;
                    bool esParcial = dict.TryGetValue("partial", out var pVal) && pVal != null && Convert.ToInt32(pVal) == 1;
                    if (!esUnico || esParcial)
                    {
                        continue;
                    }

                    string idxName = dict.TryGetValue("name", out var nameVal) ? nameVal?.ToString() : null;
                    if (string.IsNullOrWhiteSpace(idxName) || !IdentificadorSeguro.IsMatch(idxName))
                    {
                        continue;
                    }

                    var idxCols = new List<string>();
                    var idxInfo = connection.Query($"PRAGMA index_info(\"{idxName}\");", transaction: transaction).ToList();
                    foreach (var colRow in idxInfo)
                    {
                        var colDict = (IDictionary<string, object>)colRow;
                        string cName = colDict.TryGetValue("name", out var cnVal) ? cnVal?.ToString() : null;
                        if (!string.IsNullOrWhiteSpace(cName) && IdentificadorSeguro.IsMatch(cName))
                        {
                            idxCols.Add(cName);
                        }
                    }

                    if (idxCols.Count > 0)
                    {
                        indicesUnicos.Add(idxCols);
                    }
                }

                // Respaldo para tablas WITHOUT ROWID cuya PK no genere autoindex en index_list
                if (colsPk.Count > 0)
                {
                    indicesUnicos.Add(colsPk);
                }

                foreach (string colAula in colsAula)
                {
                    var clavesOtras = new List<List<string>>();
                    var firmas = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    bool tieneUnicoTotalSoloColumna = false;

                    foreach (var idxCols in indicesUnicos)
                    {
                        if (!idxCols.Any(c => string.Equals(c, colAula, StringComparison.OrdinalIgnoreCase)))
                        {
                            continue;
                        }

                        var otras = idxCols
                            .Where(c => !string.Equals(c, colAula, StringComparison.OrdinalIgnoreCase))
                            .Distinct(StringComparer.OrdinalIgnoreCase)
                            .ToList();

                        // Índice único total compuesto sólo por la columna de aula => relación 1-a-1 (Fase 2751).
                        // Los índices parciales nunca llegan aquí (excluidos en index_list): no fuerzan borrado.
                        if (otras.Count == 0)
                        {
                            tieneUnicoTotalSoloColumna = true;
                            continue;
                        }

                        string firma = string.Join("|", otras.OrderBy(c => c, StringComparer.OrdinalIgnoreCase));
                        if (firmas.Add(firma))
                        {
                            clavesOtras.Add(otras);
                        }
                    }

                    resultado.Add(new ReferenciaHija
                    {
                        Tabla = tabla,
                        Columna = colAula,
                        ClavesUnicasOtrasColumnas = clavesOtras,
                        TieneUnicoTotalSoloColumna = tieneUnicoTotalSoloColumna
                    });
                }
            }

            return resultado;
        }

        private static void ReasignarReferenciaHija(
            IDbConnection connection,
            IDbTransaction transaction,
            ReferenciaHija refHija,
            long idConservado,
            List<long> idsDescartados)
        {
            int colisionesBorradas = 0;
            int filasReasignadas = 0;

            foreach (long idDesc in idsDescartados)
            {
                // Fase 2751: índice único total sólo sobre la columna de aula => relación 1-a-1.
                // La fila del aula descartada se elimina únicamente si el aula conservada ya tiene fila;
                // si no la tiene, la fila se preserva y se reasigna más abajo.
                if (refHija.TieneUnicoTotalSoloColumna)
                {
                    colisionesBorradas += connection.Execute($@"
DELETE FROM ""{refHija.Tabla}""
WHERE ""{refHija.Columna}"" = @IdDesc
  AND EXISTS (
      SELECT 1 FROM ""{refHija.Tabla}"" ex
      WHERE ex.""{refHija.Columna}"" = @IdConservado
  );",
                        new { IdDesc = idDesc, IdConservado = idConservado },
                        transaction: transaction);
                }

                foreach (var otrasCols in refHija.ClavesUnicasOtrasColumnas)
                {
                    string predicadoOtros = " AND " + string.Join(" AND ", otrasCols.Select(c => $"ex.\"{c}\" IS \"{refHija.Tabla}\".\"{c}\""));

                    string sqlDeleteColision = $@"
DELETE FROM ""{refHija.Tabla}""
WHERE ""{refHija.Columna}"" = @IdDesc
  AND EXISTS (
      SELECT 1 FROM ""{refHija.Tabla}"" ex
      WHERE ex.""{refHija.Columna}"" = @IdConservado{predicadoOtros}
  );";

                    colisionesBorradas += connection.Execute(
                        sqlDeleteColision,
                        new { IdDesc = idDesc, IdConservado = idConservado },
                        transaction: transaction);
                }

                filasReasignadas += connection.Execute(
                    $"UPDATE \"{refHija.Tabla}\" SET \"{refHija.Columna}\" = @IdConservado WHERE \"{refHija.Columna}\" = @IdDesc;",
                    new { IdDesc = idDesc, IdConservado = idConservado },
                    transaction: transaction);
            }

            if (filasReasignadas > 0 || colisionesBorradas > 0)
            {
                LoggerHelper.Warning(
                    $"[V87] Reasignada FK '{refHija.Tabla}.{refHija.Columna}' -> id_aula={idConservado}: actualizadas={filasReasignadas}, colisionesEliminadas={colisionesBorradas}.");
            }
        }
    }
}
