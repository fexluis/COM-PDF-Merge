using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Core.Helpers;
using Dapper;

namespace ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations
{
    /// <summary>
    /// V85: Normaliza patrones de un solo día en ag_aula_asignatura completándolos a un mínimo de 2 días (Fase 2576).
    /// Evita que asignaturas explícitas queden restringidas a un único día sobre ventanas de 3, 5 o 7 días.
    /// Migración aditiva y tolerante: no borra registros ni altera patrones válidos de 2 o más días.
    /// </summary>
    public sealed class MigrationV85_NormalizarDiasPatronUnDia : IMigration, IMigrationTolerante
    {
        public int Version => 85;
        public string Name => "NormalizarDiasPatronUnDia";
        public bool Aditiva => true;

        public void Up(IDbConnection connection, IDbTransaction transaction = null)
        {
            try
            {
                var estadoTablaAa = SqliteHelper.TablaExiste(connection, "ag_aula_asignatura", transaction);
                var estadoTablaA = SqliteHelper.TablaExiste(connection, "ag_aula", transaction);

                if (estadoTablaAa != ExistenciaSql.Existe || estadoTablaA != ExistenciaSql.Existe)
                {
                    return;
                }

                const string sqlSelect = @"
SELECT aa.id_aula AS IdAula, aa.id_asignatura AS IdAsignatura,
       aa.dias_patron AS DiasPatron, aa.origen_patron AS OrigenPatron, a.dias_ventana AS DiasVentana
FROM ag_aula_asignatura aa
INNER JOIN ag_aula a ON a.id = aa.id_aula
WHERE COALESCE(TRIM(aa.dias_patron), '') <> ''
  AND UPPER(COALESCE(aa.origen_patron, '')) <> 'AUTOMATICO';";

                var filas = connection.Query(sqlSelect, transaction: transaction).ToList();
                int actualizados = 0;

                const string sqlUpdate = @"
UPDATE ag_aula_asignatura
SET dias_patron = @nuevoPatron
WHERE id_aula = @idAula AND id_asignatura = @idAsignatura;";

                foreach (var fila in filas)
                {
                    string diasPatronRaw = fila.DiasPatron as string ?? string.Empty;
                    string diasVentanaRaw = fila.DiasVentana as string ?? string.Empty;

                    var diasEntrada = AgDiasVentana.Dias(diasPatronRaw);
                    if (diasEntrada.Count > 0)
                    {
                        var ventana = AgDiasVentana.Dias(diasVentanaRaw);
                        if (ventana.Count >= AgPatronDiasMinimos.MinimoDias)
                        {
                            // Fase 2581 & Fase 2587: Medir insuficiencia sobre los días efectivos en ventana
                            var diasDentro = diasEntrada
                                .Where(d => ventana.Contains(d))
                                .Distinct()
                                .OrderBy(d => d)
                                .ToList();

                            if (AgPatronDiasMinimos.EsInsuficiente(diasDentro))
                            {
                                int diaBase = diasDentro.Count == 0 ? ventana[0] : diasDentro[0];
                                if (AgPatronDiasMinimos.TryCompletar(diaBase, ventana, out var completos) &&
                                    completos.Count == AgPatronDiasMinimos.MinimoDias &&
                                    completos.All(d => ventana.Contains(d)))
                                {
                                    string nuevoPatron = string.Join(",", completos);
                                    connection.Execute(sqlUpdate, new
                                    {
                                        nuevoPatron,
                                        idAula = (long)fila.IdAula,
                                        idAsignatura = (int)fila.IdAsignatura
                                    }, transaction: transaction);

                                    actualizados++;
                                    LoggerHelper.Info($"[V85] Patrón normalizado aula={fila.IdAula} asig={fila.IdAsignatura} (origen={fila.OrigenPatron}): '{diasPatronRaw}' -> '{nuevoPatron}'");
                                }
                            }
                        }
                    }
                }

                LoggerHelper.Info($"[V85] Migración NormalizarDiasPatronUnDia finalizada. Patrones de un solo día corregidos: {actualizados}.");
            }
            catch (Exception ex)
            {
                LoggerHelper.Warning($"[V85] Normalización de patrones de un solo día omitida o con error: {ex.Message}");
            }
        }
    }
}
