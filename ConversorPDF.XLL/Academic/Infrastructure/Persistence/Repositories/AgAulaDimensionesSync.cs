using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using CSharpFunctionalExtensions;
using ConversorPDF.XLL.Core.Helpers;
using Dapper;

namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories
{
    /// <summary>
    /// Sincroniza en tiempo real las dimensiones de decisión (Jornada, Horas/Día, Días de Ventana)
    /// seleccionadas en la interfaz de usuario directamente con los registros de <c>ag_aula</c> en base de datos
    /// usando la clave canónica <see cref="AgSubunidadKey.NormalizarSubunidad"/> sin tolerancia legacy que absorba filas vacías
    /// (Fases 1193, 2736 y 2739).
    /// </summary>
    public sealed class AgAulaDimensionesSync
    {
        private sealed class AulaIdentidadRow
        {
            public long Id { get; set; }
            public string Subunidad { get; set; }
        }

        private readonly Func<IDbConnection> _connectionFactory;

        public AgAulaDimensionesSync(Func<IDbConnection> connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        /// <summary>
        /// Localiza los identificadores de <c>ag_aula</c> cuya identidad <c>(aula_ref, subunidad)</c> coincide exactamente
        /// bajo <see cref="AgSubunidadKey.NormalizarSubunidad"/> (insensible a caja/diacríticos; no absorbe filas <c>''</c> bajo
        /// subunidades concretas — Fase 2739).
        /// </summary>
        private static async Task<List<long>> BuscarIdsPorIdentidadAsync(
            IDbConnection conn,
            IDbTransaction tx,
            string aulaRefNorm,
            string subunidadNorm,
            CancellationToken ct)
        {
            const string sqlCandidatos = @"
SELECT id AS Id, subunidad AS Subunidad
FROM ag_aula
WHERE UPPER(TRIM(COALESCE(aula_ref, ''))) = @Ref;";

            var filas = await conn.QueryAsync<AulaIdentidadRow>(new CommandDefinition(
                sqlCandidatos,
                new { Ref = aulaRefNorm },
                transaction: tx,
                cancellationToken: ct)).ConfigureAwait(false);

            return filas
                .Where(f => string.Equals(AgSubunidadKey.NormalizarSubunidad(f.Subunidad), subunidadNorm, StringComparison.Ordinal))
                .Select(f => f.Id)
                .ToList();
        }

        /// <summary>
        /// Actualiza las columnas jornada, horas_dia y dias_ventana en <c>ag_aula</c> para la identidad canónica
        /// <c>(aula_ref, subunidad)</c>, únicamente si los valores en BD difieren de los seleccionados (Fases 1198 y 2739).
        /// </summary>
        public async Task<int> SincronizarAsync(string aulaRef, string jornada, int horasDia, string diasVentana, string subunidad, CancellationToken ct)
        {
            if (string.IsNullOrWhiteSpace(aulaRef))
            {
                return 0;
            }

            string refNorm = aulaRef.Trim().ToUpperInvariant();
            string subNorm = AgSubunidadKey.NormalizarSubunidad(subunidad);

            try
            {
                using (var conn = _connectionFactory())
                {
                    if (conn.State != ConnectionState.Open)
                    {
                        conn.Open();
                    }

                    var ids = await BuscarIdsPorIdentidadAsync(conn, null, refNorm, subNorm, ct).ConfigureAwait(false);
                    if (ids.Count == 0)
                    {
                        return 0;
                    }

                    const string sql = @"
UPDATE ag_aula
SET jornada      = COALESCE(NULLIF(@J, ''), jornada),      -- Fase 1246: no borrar dimensión legacy
    horas_dia    = CASE WHEN @H > 0 THEN @H ELSE horas_dia END,
    dias_ventana = COALESCE(NULLIF(@D, ''), dias_ventana)
WHERE id IN @Ids
  -- Fase 1248: el predicado compara contra el valor EFECTIVO, no contra el crudo
  AND (COALESCE(jornada, '')      <> COALESCE(NULLIF(@J, ''), COALESCE(jornada, ''))
    OR COALESCE(horas_dia, -1)    <> CASE WHEN @H > 0 THEN @H ELSE COALESCE(horas_dia, -1) END
    OR COALESCE(dias_ventana, '') <> COALESCE(NULLIF(@D, ''), COALESCE(dias_ventana, '')));";

                    int n = await conn.ExecuteAsync(new CommandDefinition(
                        sql,
                        new
                        {
                            J = (jornada ?? string.Empty).Trim(),
                            H = horasDia,
                            D = (diasVentana ?? string.Empty).Trim(),
                            Ids = ids
                        },
                        cancellationToken: ct)).ConfigureAwait(false);

                    if (n > 0)
                    {
                        try
                        {
                            ConversorPDF.XLL.Core.Sync.SyncContext.Scheduler?.MarkDirty();
                        }
                        catch (Exception ex)
                        {
                            LoggerHelper.Warning($"[AgAulaDimensionesSync] MarkDirty falló tras UPDATE en '{refNorm}': {ex.Message}");
                        }
                    }

                    return n;
                }
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning($"[AgAulaDimensionesSync] Error al sincronizar aula '{refNorm}': {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// Sincroniza las dimensiones en <c>ag_aula</c> devolviendo un contrato tipado (Fases 2736 y 2739):
        /// - <see cref="AgEstadoSyncDimensiones.NoPersistida"/> si la identidad canónica <c>(aula_ref, subunidad)</c>
        ///   no existe aún en BD (estado normal del flujo, no error; no absorbe filas con <c>subunidad=''</c>).
        /// - <see cref="AgEstadoSyncDimensiones.Actualizada"/> si existía y se modificó al menos una dimensión.
        /// - <see cref="AgEstadoSyncDimensiones.SinCambios"/> si existía y los valores ya coincidían.
        /// - <c>Result.Failure</c> únicamente ante entrada inválida o fallo técnico real (SQL/lock).
        /// </summary>
        public async Task<Result<AgEstadoSyncDimensiones>> SincronizarDimensionesAsync(
            string aulaRef,
            string jornada,
            int horasDia,
            string diasVentana,
            string subunidad,
            CancellationToken ct)
        {
            if (string.IsNullOrWhiteSpace(aulaRef))
            {
                return Result.Failure<AgEstadoSyncDimensiones>("El aula_ref especificado es nulo o vacío.");
            }

            string refNorm = aulaRef.Trim().ToUpperInvariant();
            string subNorm = AgSubunidadKey.NormalizarSubunidad(subunidad);

            try
            {
                using (var conn = _connectionFactory())
                {
                    if (conn.State != ConnectionState.Open)
                    {
                        conn.Open();
                    }

                    var ids = await BuscarIdsPorIdentidadAsync(conn, null, refNorm, subNorm, ct).ConfigureAwait(false);
                    if (ids.Count == 0)
                    {
                        return Result.Success(AgEstadoSyncDimensiones.NoPersistida);
                    }

                    const string sql = @"
UPDATE ag_aula
SET jornada      = COALESCE(NULLIF(@J, ''), jornada),
    horas_dia    = CASE WHEN @H > 0 THEN @H ELSE horas_dia END,
    dias_ventana = COALESCE(NULLIF(@D, ''), dias_ventana)
WHERE id IN @Ids
  AND (COALESCE(jornada, '')      <> COALESCE(NULLIF(@J, ''), COALESCE(jornada, ''))
    OR COALESCE(horas_dia, -1)    <> CASE WHEN @H > 0 THEN @H ELSE COALESCE(horas_dia, -1) END
    OR COALESCE(dias_ventana, '') <> COALESCE(NULLIF(@D, ''), COALESCE(dias_ventana, '')));";

                    int n = await conn.ExecuteAsync(new CommandDefinition(
                        sql,
                        new
                        {
                            J = (jornada ?? string.Empty).Trim(),
                            H = horasDia,
                            D = (diasVentana ?? string.Empty).Trim(),
                            Ids = ids
                        },
                        cancellationToken: ct)).ConfigureAwait(false);

                    if (n > 0)
                    {
                        try
                        {
                            ConversorPDF.XLL.Core.Sync.SyncContext.Scheduler?.MarkDirty();
                        }
                        catch (Exception ex)
                        {
                            LoggerHelper.Warning($"[AgAulaDimensionesSync] MarkDirty falló tras UPDATE en '{refNorm}': {ex.Message}");
                        }

                        return Result.Success(AgEstadoSyncDimensiones.Actualizada);
                    }

                    return Result.Success(AgEstadoSyncDimensiones.SinCambios);
                }
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning($"[AgAulaDimensionesSync] Error al sincronizar dimensiones de '{refNorm}': {ex.Message}");
                return Result.Failure<AgEstadoSyncDimensiones>($"Error al sincronizar dimensiones para el aula '{refNorm}': {ex.Message}");
            }
        }

        /// <summary>
        /// Sincroniza en base de datos de forma atómica (transacción única) un lote de aulas
        /// que presentan diferencias respecto al perfil usando identidad canónica <see cref="AgSubunidadKey.NormalizarSubunidad"/>
        /// (Fases 2306, 2308 y 2739).
        /// </summary>
        public async Task<Result<int>> SincronizarLoteAsync(
            IEnumerable<(string AulaRef, string Jornada, int HorasDia, string DiasVentana, string Subunidad)> diffs,
            CancellationToken ct)
        {
            if (diffs == null)
            {
                return Result.Success(0);
            }

            const string sqlUpdate = @"
UPDATE ag_aula
SET jornada      = COALESCE(NULLIF(@J, ''), jornada),
    horas_dia    = CASE WHEN @H > 0 THEN @H ELSE horas_dia END,
    dias_ventana = COALESCE(NULLIF(@D, ''), dias_ventana)
WHERE id IN @Ids
  AND (COALESCE(jornada, '')      <> COALESCE(NULLIF(@J, ''), COALESCE(jornada, ''))
    OR COALESCE(horas_dia, -1)    <> CASE WHEN @H > 0 THEN @H ELSE COALESCE(horas_dia, -1) END
    OR COALESCE(dias_ventana, '') <> COALESCE(NULLIF(@D, ''), COALESCE(dias_ventana, '')));";

            try
            {
                using (var conn = _connectionFactory())
                {
                    if (conn.State != ConnectionState.Open)
                    {
                        conn.Open();
                    }

                    using (var tx = conn.BeginTransaction())
                    {
                        int totalActualizadas = 0;
                        foreach (var item in diffs)
                        {
                            ct.ThrowIfCancellationRequested();

                            string refNorm = (item.AulaRef ?? string.Empty).Trim().ToUpperInvariant();
                            string subNorm = AgSubunidadKey.NormalizarSubunidad(item.Subunidad);

                            // Fase 2313 & Fase 2739: Verificación de existencia previa bajo identidad canónica exacta
                            var ids = await BuscarIdsPorIdentidadAsync(conn, tx, refNorm, subNorm, ct).ConfigureAwait(false);
                            if (ids.Count == 0)
                            {
                                tx.Rollback();
                                return Result.Failure<int>($"El aula '{refNorm}' no existe en la base de datos.");
                            }

                            int n = await conn.ExecuteAsync(new CommandDefinition(
                                sqlUpdate,
                                new
                                {
                                    J = (item.Jornada ?? string.Empty).Trim(),
                                    H = item.HorasDia,
                                    D = (item.DiasVentana ?? string.Empty).Trim(),
                                    Ids = ids
                                },
                                transaction: tx,
                                cancellationToken: ct)).ConfigureAwait(false);

                            totalActualizadas += n;
                        }

                        tx.Commit();

                        // Fase 2314: MarkDirty post-commit tolerante a excepciones
                        try
                        {
                            if (totalActualizadas > 0)
                            {
                                ConversorPDF.XLL.Core.Sync.SyncContext.Scheduler?.MarkDirty();
                            }
                        }
                        catch (Exception ex)
                        {
                            LoggerHelper.Warning($"[AgAulaDimensionesSync] MarkDirty falló tras commit: {ex.Message}");
                        }

                        return Result.Success(totalActualizadas);
                    }
                }
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning($"[AgAulaDimensionesSync] Error en SincronizarLoteAsync: {ex.Message}");
                return Result.Failure<int>($"Error al sincronizar lote de dimensiones: {ex.Message}");
            }
        }
    }
}
