using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories;
using Dapper;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Persistence
{
    /// <summary>
    /// Pruebas de persistencia y no-mutación para políticas de patrón mínimo de dos días (Fase 2611 / Fase 2612 / Fase 2613).
    /// </summary>
    public class AgScheduleRepositoryPatronMinimoTests : IDisposable
    {
        private readonly string _dbPath;
        private readonly string _connectionString;
        private readonly AgScheduleRepository _sut;

        public AgScheduleRepositoryPatronMinimoTests()
        {
            _dbPath = Path.Combine(Path.GetTempPath(), "AgScheduleRepoPatronMinimo_" + Guid.NewGuid().ToString("N") + ".sqlite");
            SQLiteConnection.CreateFile(_dbPath);
            _connectionString = $"Data Source={_dbPath};Version=3;";

            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                conn.Execute(@"
                    CREATE TABLE ag_aula (
                        id INTEGER PRIMARY KEY,
                        dias_ventana TEXT NOT NULL DEFAULT ''
                    );
                    CREATE TABLE ag_aula_asignatura (
                        id_aula INTEGER NOT NULL,
                        id_asignatura INTEGER NOT NULL,
                        dias_patron TEXT NOT NULL DEFAULT '',
                        origen_patron TEXT NOT NULL DEFAULT 'LEGADO',
                        PRIMARY KEY (id_aula, id_asignatura)
                    );");
            }

            _sut = new AgScheduleRepository(() => new SQLiteConnection(_connectionString));
        }

        public void Dispose()
        {
            SQLiteConnection.ClearAllPools();
            if (File.Exists(_dbPath))
            {
                try { File.Delete(_dbPath); } catch { }
            }
        }

        [Fact]
        public async Task DesactivarRelacionesAulaAsignaturaAsync_WhenRelacionUnDiaConAlternativa_ShouldPersistirEliminacionEnCatalogo()
        {
            // Arrange (Fase 2611 / Fase 2613): aula 1 con patrón "6" (1 día) y aula 2 con patrón "2,3" (viable)
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                conn.Execute("INSERT INTO ag_aula (id, dias_ventana) VALUES (1, '5,6'), (2, '2,3,4,5');");
                conn.Execute(@"
                    INSERT INTO ag_aula_asignatura (id_aula, id_asignatura, dias_patron, origen_patron)
                    VALUES (1, 10, '6', 'MANUAL'), (2, 10, '2,3', 'MANUAL');");
            }

            var validador = new AgValidadorVentana();
            var contexto = new AgContexto
            {
                Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 3, 31), AgOrigenVentana.Presencial).Value
            };
            contexto.Aulas.Add(new AgAula { Id = 1, Estado = AgEstadoAula.Disponible, DiasVentana = "5,6", Capacidad = 30 });
            contexto.Aulas.Add(new AgAula { Id = 2, Estado = AgEstadoAula.Disponible, DiasVentana = "2,3,4,5", Capacidad = 30 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, Activo = 1, DuracionHoras = 4 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 3, Activo = 1, DuracionHoras = 4 });
            contexto.Docentes.Add(new Tercero { Id = 1, Nombre = "Profesor X", Activo = 1 });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Química", Horas = 32 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "6", OrigenPatron = "MANUAL" });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 2, IdAsignatura = 10, DiasPatron = "2,3", OrigenPatron = "MANUAL" });

            // Act: 1) Preflight puro no muta memoria ni catálogo; reporta relación inválida
            var factibilidad = validador.ValidarFactibilidad(contexto);

            // Assert preflight sin efectos secundarios
            factibilidad.IsSuccess.Should().BeTrue();
            contexto.AulaAsignaturas.Should().HaveCount(2);
            factibilidad.Value.RelacionesPatronUnDiaInvalidas.Should().ContainSingle(r => r.IdAula == 1 && r.IdAsignatura == 10);

            // Act: 2) Capa de entrada persiste desactivación transaccional en ag_aula_asignatura
            var aDesactivar = factibilidad.Value.RelacionesPatronUnDiaInvalidas
                .Select(r => ((long)r.IdAula, r.IdAsignatura))
                .ToList();
            var resDesact = await _sut.DesactivarRelacionesAulaAsignaturaAsync(aDesactivar, CancellationToken.None);

            // Assert catálogo sincronizado: fila inválida eliminada, fila viable intacta
            resDesact.IsSuccess.Should().BeTrue();
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                var filas = conn.Query<AgAulaAsignatura>(
                    "SELECT id_aula AS IdAula, id_asignatura AS IdAsignatura, dias_patron AS DiasPatron, origen_patron AS OrigenPatron FROM ag_aula_asignatura ORDER BY id_aula;")
                    .ToList();
                filas.Should().BeEquivalentTo(
                    new[] { new AgAulaAsignatura { IdAula = 2, IdAsignatura = 10, DiasPatron = "2,3", OrigenPatron = "MANUAL" } },
                    opts => opts.Including(x => x.IdAula).Including(x => x.IdAsignatura).Including(x => x.DiasPatron).Including(x => x.OrigenPatron));
            }
        }

        [Fact]
        public async Task NormalizarPatron_WhenOrigenPatronAutomatico_ShouldNoModificarMemoriaNiBase()
        {
            // Arrange (Fase 2612): registro AUTOMATICO con un solo día legado no debe alterarse ni en memoria ni en catálogo
            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                conn.Execute("INSERT INTO ag_aula (id, dias_ventana) VALUES (1, '5,6,7');");
                conn.Execute("INSERT INTO ag_aula_asignatura (id_aula, id_asignatura, dias_patron, origen_patron) VALUES (1, 20, '5', 'AUTOMATICO');");
            }

            var aula = new AgAula { Id = 1, DiasVentana = "5,6,7" };
            var aa = new AgAulaAsignatura { IdAula = 1, IdAsignatura = 20, DiasPatron = "5", OrigenPatron = "AUTOMATICO" };

            // Act
            var resMem = AgScheduleRepository.NormalizarPatronEntrada(aula, aa, AgModoPatronUnDia.Completar);
            var resDb = await _sut.NormalizarPatronAulaAsignaturaAsync(1, 20, AgModoPatronUnDia.Completar, CancellationToken.None);

            // Assert: sin divergencia entre memoria y base
            resMem.IsSuccess.Should().BeTrue();
            resDb.IsSuccess.Should().BeTrue();
            aa.DiasPatron.Should().Be("5");

            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                var patronDb = conn.QuerySingle<string>(
                    "SELECT dias_patron FROM ag_aula_asignatura WHERE id_aula = 1 AND id_asignatura = 20;");
                patronDb.Should().Be("5");
            }
        }
    }
}
