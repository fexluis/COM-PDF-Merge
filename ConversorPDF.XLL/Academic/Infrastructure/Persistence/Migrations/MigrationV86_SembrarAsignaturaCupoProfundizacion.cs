using System;
using System.Data;
using ConversorPDF.XLL.Core.Helpers;
using Dapper;

namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations
{
    /// <summary>
    /// V86: Siembra de forma idempotente y determinista para CRDT la asignatura canónica
    /// «Curso de Profundización» (id=308, programa=1, semestre='X', abreviatura='CUPRO') en vaults
    /// existentes y normaliza únicamente la errata histórica «Profundizacón» si ya fue sembrada
    /// previamente (Fases 2721, 2725, 2728, 2730). Si id=308 está ocupado por otra asignatura y
    /// CUPRO no existe, preserva la fila ajena e inserta CUPRO con el id de respaldo determinista
    /// 2000308 para evitar duplicados entre réplicas CRDT. Al ser <see cref="IMigrationTolerante"/>
    /// con <see cref="Aditiva"/> = <c>true</c>, propaga errores transitorios o colisión doble para
    /// que <see cref="SchemaMigrator"/> omita registrar la versión 86 y reintente en el próximo arranque.
    /// </summary>
    public sealed class MigrationV86_SembrarAsignaturaCupoProfundizacion : IMigration, IMigrationTolerante
    {
        private const int IdAsignaturaCanonica = 308;
        private const int IdRespaldoDeterminista = 2000308;
        private const int IdProgramaCanonico = 1;
        private const string AbreviaturaCanonica = "CUPRO";
        private const string NombreCanonico = "Curso de Profundización";
        private const string ErrataNombre = "Profundizacón";

        /// <inheritdoc />
        public int Version => 86;

        /// <inheritdoc />
        public string Name => "SembrarAsignaturaCupoProfundizacion";

        /// <inheritdoc />
        public bool Aditiva => true;

        /// <summary>
        /// Ejecuta la siembra o normalización de la asignatura CUPRO dentro de la transacción activa.
        /// Retorna limpiamente si las tablas <c>asignaturas</c>/<c>programas</c> o el programa id=1
        /// no existen (casos "no aplica"). Si la fila no existe la inserta con id=308 y <c>subunidad = ''</c>;
        /// si ya existe CUPRO (en 308, 2000308 u otro id) con la errata, actualiza solo <c>nombre</c>;
        /// si id=308 está ocupado por otra asignatura y CUPRO no existe, inserta con id=2000308.
        /// Lanza <see cref="InvalidOperationException"/> ante esquema indeterminado o colisión doble
        /// (308 y 2000308 ocupados) y propaga excepciones SQLite para que <see cref="SchemaMigrator"/>
        /// no registre la versión 86 y reintente al siguiente arranque (Fase 2730).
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
                    "[V86] Esquema indeterminado al verificar existencia de 'asignaturas'/'programas'.");
            }

            if (estadoAsignaturas == ExistenciaSql.NoExiste || estadoProgramas == ExistenciaSql.NoExiste)
            {
                return;
            }

            int existePrograma = connection.ExecuteScalar<int>(
                "SELECT COUNT(*) FROM programas WHERE id = @IdPrograma;",
                new { IdPrograma = IdProgramaCanonico },
                transaction: transaction);

            if (existePrograma == 0)
            {
                LoggerHelper.Info("[V86] Programa id=1 ausente; siembra de asignatura CUPRO omitida.");
                return;
            }

            // Priorizar la coincidencia canónica por clave de negocio (programa/semestre/abreviatura)
            // sobre id=308 y el id de respaldo determinista 2000308 para garantizar idempotencia por PK
            // y convergencia entre réplicas CRDT (Fase 2728).
            const string sqlBuscar = @"
SELECT id, abreviatura, nombre
FROM asignaturas
WHERE id = @Id OR id = @IdRespaldo
   OR (idprograma = @IdPrograma AND semestre = 'X' AND abreviatura = @Abreviatura)
ORDER BY CASE
    WHEN idprograma = @IdPrograma AND semestre = 'X' AND abreviatura = @Abreviatura THEN 0
    WHEN id = @Id THEN 1
    ELSE 2 END, id ASC
LIMIT 1;";

            dynamic existente = connection.QueryFirstOrDefault(
                sqlBuscar,
                new
                {
                    Id = IdAsignaturaCanonica,
                    IdRespaldo = IdRespaldoDeterminista,
                    IdPrograma = IdProgramaCanonico,
                    Abreviatura = AbreviaturaCanonica
                },
                transaction: transaction);

            long idExistente = existente != null ? Convert.ToInt64(existente.id) : 0;
            string abreviatura = existente != null ? existente.abreviatura as string : null;
            string nombre = existente != null ? existente.nombre as string : null;
            bool esCupRo = string.Equals(abreviatura, AbreviaturaCanonica, StringComparison.OrdinalIgnoreCase);

            if (existente == null || !esCupRo)
            {
                // Si id=308 está ocupado por otra asignatura, usar id determinista 2000308;
                // si id=308 está libre (incluyendo caso donde 2000308 esté ocupado), usar id=308.
                int idDestino = (existente != null && idExistente == IdAsignaturaCanonica)
                    ? IdRespaldoDeterminista
                    : IdAsignaturaCanonica;

                const string sqlInsert = @"
INSERT OR IGNORE INTO asignaturas (
    id, idprograma, semestre, num_nivel, cod_unidad, cod_materia,
    uni_teorica, metodologia, abreviatura, nucleo, nombre,
    creditos, int_horaria, tipoasignatura, tipocredito, prerequisito, subunidad
) VALUES (
    @Id, @IdPrograma, @Semestre, @NumNivel, @CodUnidad, @CodMateria,
    @UniTeorica, @Metodologia, @Abreviatura, @Nucleo, @Nombre,
    @Creditos, @IntHoraria, @TipoAsignatura, @TipoCredito, @Prerequisito, @Subunidad
);";

                int insertadas = connection.Execute(
                    sqlInsert,
                    new
                    {
                        Id = idDestino,
                        IdPrograma = IdProgramaCanonico,
                        Semestre = "X",
                        NumNivel = 10,
                        CodUnidad = "PT011",
                        CodMateria = "APT56-CRD",
                        UniTeorica = 7,
                        Metodologia = "A Distancia",
                        Abreviatura = AbreviaturaCanonica,
                        Nucleo = "LE",
                        Nombre = NombreCanonico,
                        Creditos = 7,
                        IntHoraria = 112,
                        TipoAsignatura = "PROFUNDIZACION",
                        TipoCredito = "Teorico - Práctico",
                        Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                        Subunidad = string.Empty
                    },
                    transaction: transaction);

                if (insertadas == 0)
                {
                    // Fase 2730: No registrar la versión 86; SchemaMigrator tolera el fallo aditivo y reintenta al siguiente arranque.
                    throw new InvalidOperationException(
                        $"[V86] ids {IdAsignaturaCanonica} y {IdRespaldoDeterminista} ocupados por otras asignaturas; no se pudo sembrar CUPRO.");
                }

                if (idDestino == IdRespaldoDeterminista)
                {
                    LoggerHelper.Info($"[V86] id={IdAsignaturaCanonica} ocupado por '{abreviatura}'; CUPRO sembrada con id determinista {IdRespaldoDeterminista}.");
                    return;
                }

                LoggerHelper.Info($"[V86] Asignatura CUPRO (id={idDestino}) sembrada.");
                return;
            }

            // Normaliza únicamente la errata en filas CUPRO; preserva ediciones del usuario y materias ajenas.
            if (nombre != null && nombre.IndexOf(ErrataNombre, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                connection.Execute(
                    "UPDATE asignaturas SET nombre = @Nombre WHERE id = @Id;",
                    new { Nombre = NombreCanonico, Id = idExistente },
                    transaction: transaction);

                LoggerHelper.Info($"[V86] Nombre de asignatura CUPRO (id={idExistente}) normalizado a «{NombreCanonico}».");
                return;
            }

            LoggerHelper.Info($"[V86] Asignatura CUPRO ya presente (id={idExistente}); sin cambios.");
        }
    }
}
