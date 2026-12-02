using System;
using System.Data;
using ConversorPDF.XLL.Core.Helpers;
using Dapper;

namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations
{
    /// <summary>
    /// V88: Configura exclusiones de asignaturas del AG por clave académica (<c>programa</c>, <c>semestre</c>,
    /// <c>abreviatura</c>) sin modificar el catálogo replicado (Fases 2765, 2766, 2772, 2776 y 2778).
    /// Implementa <see cref="IMigrationTolerante"/> con <see cref="Aditiva"/> = <c>true</c>: lanza
    /// <see cref="InvalidOperationException"/> si el esquema está indeterminado o si <c>asignaturas</c>/<c>programas</c>
    /// aún no existen, para que <see cref="SchemaMigrator"/> omita registrar la versión 88 y reintente al existir el
    /// catálogo (evitando sellar v88 sin vista ni siembra). Crea primero la tabla y la vista dinámica
    /// <c>ag_asignaturas_excluidas</c>, verifica la post-condición <c>type = 'view'</c> en <c>sqlite_master</c>,
    /// y luego siembra dinámicamente desde el catálogo todos los programas con <c>abreviatura</c> no vacía que
    /// contengan <c>CUPRO</c> en semestre X/10, sin literales hardcodeados.
    /// </summary>
    public sealed class MigrationV88_ExcluirAsignaturasAg : IMigration, IMigrationTolerante
    {
        /// <inheritdoc />
        public int Version => 88;

        /// <inheritdoc />
        public string Name => "ExcluirAsignaturasAg";

        /// <inheritdoc />
        public bool Aditiva => true;

        /// <summary>
        /// Valida la existencia del catálogo base (<c>asignaturas</c> y <c>programas</c>), crea la tabla
        /// <c>ag_exclusion_asignatura</c> y la vista dinámica <c>ag_asignaturas_excluidas</c>, comprueba la
        /// post-condición de existencia de la vista (<c>type = 'view'</c>) y siembra dinámicamente los programas
        /// válidos que poseen <c>CUPRO</c> en semestre X/10 (Fases 2772, 2776 y 2778).
        /// </summary>
        /// <param name="connection">Conexión SQLite abierta.</param>
        /// <param name="transaction">Transacción activa opcional.</param>
        public void Up(IDbConnection connection, IDbTransaction transaction = null)
        {
            var estadoAsignaturas = SqliteHelper.TablaExiste(connection, "asignaturas", transaction);
            var estadoProgramas = SqliteHelper.TablaExiste(connection, "programas", transaction);

            if (estadoAsignaturas == ExistenciaSql.Indeterminada || estadoProgramas == ExistenciaSql.Indeterminada)
            {
                throw new InvalidOperationException(
                    "[V88] Esquema indeterminado al verificar existencia de 'asignaturas'/'programas'.");
            }

            // Fase 2778: No sellar la versión 88 sin catálogo base; al ser Aditiva=true, SchemaMigrator omite
            // registrar v88 sin abortar el arranque y reintenta cuando existan 'asignaturas' y 'programas'.
            if (estadoAsignaturas == ExistenciaSql.NoExiste || estadoProgramas == ExistenciaSql.NoExiste)
            {
                throw new InvalidOperationException(
                    "[V88] Catálogo base ('asignaturas'/'programas') ausente; no se registra la versión 88 para reintentar al existir el catálogo.");
            }

            // Fase 2772: Crear la tabla y la vista crítica ANTES de la siembra dinámica para garantizar su existencia.
            const string sqlDdl = @"
CREATE TABLE IF NOT EXISTS ag_exclusion_asignatura (
    programa TEXT NOT NULL,
    semestre TEXT NOT NULL,
    abreviatura TEXT NOT NULL,
    PRIMARY KEY (programa, semestre, abreviatura)
);

CREATE VIEW IF NOT EXISTS ag_asignaturas_excluidas AS
SELECT a.id, a.abreviatura
FROM asignaturas a
JOIN programas p ON p.id = a.idprograma
JOIN ag_exclusion_asignatura e
    ON e.programa = UPPER(TRIM(p.abreviatura))
   AND e.semestre = CASE UPPER(TRIM(a.semestre))
       WHEN '1' THEN 'I' WHEN '2' THEN 'II' WHEN '3' THEN 'III'
       WHEN '4' THEN 'IV' WHEN '5' THEN 'V' WHEN '6' THEN 'VI'
       WHEN '7' THEN 'VII' WHEN '8' THEN 'VIII' WHEN '9' THEN 'IX'
       WHEN '10' THEN 'X' WHEN '11' THEN 'XI' WHEN '12' THEN 'XII'
       ELSE UPPER(TRIM(a.semestre)) END
   AND e.abreviatura = UPPER(TRIM(a.abreviatura));";
            connection.Execute(sqlDdl, transaction: transaction);

            // Fase 2778: Post-condición explícita sobre type='view' (TablaExiste solo consulta type='table').
            int vistaCreada = connection.ExecuteScalar<int>(
                "SELECT COUNT(*) FROM sqlite_master WHERE type = 'view' AND name = 'ag_asignaturas_excluidas';",
                transaction: transaction);
            if (vistaCreada <= 0)
            {
                throw new InvalidOperationException("[V88] La vista ag_asignaturas_excluidas no quedó creada.");
            }

            // Fases 2766, 2772 y 2776: Siembra estrictamente dinámica desde catálogo, filtrando programas sin abreviatura.
            const string sqlSeed = @"
INSERT OR IGNORE INTO ag_exclusion_asignatura (programa, semestre, abreviatura)
SELECT DISTINCT UPPER(TRIM(p.abreviatura)), 'X', 'CUPRO'
FROM asignaturas a
JOIN programas p ON p.id = a.idprograma
WHERE UPPER(TRIM(a.abreviatura)) = 'CUPRO'
  AND UPPER(TRIM(a.semestre)) IN ('X', '10')
  AND p.abreviatura IS NOT NULL AND TRIM(p.abreviatura) <> '';";
            int insertadas = connection.Execute(sqlSeed, transaction: transaction);
            if (insertadas == 0)
            {
                int existentes = connection.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM ag_exclusion_asignatura WHERE semestre = 'X' AND abreviatura = 'CUPRO';",
                    transaction: transaction);
                if (existentes == 0)
                {
                    LoggerHelper.Warning("[V88] Sin programas con CUPRO en X/10: revisar catálogo 'programas'/'asignaturas'.");
                }
            }
        }
    }
}
