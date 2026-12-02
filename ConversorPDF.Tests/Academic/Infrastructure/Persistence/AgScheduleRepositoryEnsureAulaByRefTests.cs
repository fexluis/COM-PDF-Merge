using System;
using System.Data;
using System.Data.SQLite;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using ConversorPDF.XLL.Academic.Application.DTOs;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories;
using Dapper;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Persistence
{
    public class AgScheduleRepositoryEnsureAulaByRefTests : IDisposable
    {
        private readonly string _dbPath;
        private readonly string _connectionString;
        private readonly AgScheduleRepository _sut;

        public AgScheduleRepositoryEnsureAulaByRefTests()
        {
            _dbPath = Path.Combine(Path.GetTempPath(), "EnsureAulaByRefTest_" + Guid.NewGuid().ToString("N") + ".sqlite");
            SQLiteConnection.CreateFile(_dbPath);
            _connectionString = $"Data Source={_dbPath};Version=3;";

            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                conn.Execute(@"
CREATE TABLE ag_aula (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    idsede INTEGER NOT NULL DEFAULT 0,
    idperiodo INTEGER NOT NULL DEFAULT 0,
    idprograma INTEGER NOT NULL DEFAULT 0,
    codigo TEXT NOT NULL DEFAULT '',
    nombre TEXT NOT NULL DEFAULT '',
    capacidad INTEGER NOT NULL DEFAULT 0,
    tipo_aula TEXT NOT NULL DEFAULT 'ESTANDAR',
    es_virtual INTEGER NOT NULL DEFAULT 0,
    estado INTEGER NOT NULL DEFAULT 1,
    caracteristicas_json TEXT NOT NULL DEFAULT '{}',
    semestre TEXT NOT NULL DEFAULT '',
    grupo TEXT NOT NULL DEFAULT '',
    modalidadVinculacion TEXT NOT NULL DEFAULT 'Presencial',
    fecha_inicio TEXT NOT NULL DEFAULT '',
    fecha_fin TEXT NOT NULL DEFAULT '',
    semestre_inicio TEXT NOT NULL DEFAULT '',
    semestre_fin TEXT NOT NULL DEFAULT '',
    ventana_origen TEXT NOT NULL DEFAULT '',
    aula_ref TEXT NOT NULL DEFAULT '',
    subunidad TEXT NOT NULL DEFAULT '',
    jornada TEXT NOT NULL DEFAULT '',
    horas_dia INTEGER NOT NULL DEFAULT 0,
    dias_ventana TEXT NOT NULL DEFAULT ''
);");
                new MigrationV87_IdentidadAulaRef().Up(conn, null);
            }

            _sut = new AgScheduleRepository(CreateConnection);
        }

        public void Dispose()
        {
            try
            {
                if (File.Exists(_dbPath))
                {
                    File.Delete(_dbPath);
                }
            }
            catch
            {
                // Limpieza defensiva
            }
        }

        private IDbConnection CreateConnection()
        {
            return new SQLiteConnection(_connectionString);
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenCalledTwiceForSameIdentity_ShouldKeepSingleRowAndUpdateDimensions()
        {
            // Arrange
            const string aulaRef = "5|10|1|III|B|PRESENCIAL";
            var primera = new AgAula
            {
                IdPeriodo = 5,
                IdSede = 10,
                IdPrograma = 1,
                Codigo = aulaRef,
                Nombre = aulaRef,
                Capacidad = 0,
                TipoAula = "ESTANDAR",
                Estado = AgEstadoAula.Disponible,
                Semestre = "III",
                Grupo = "B",
                ModalidadVinculacion = "Presencial",
                AulaRef = aulaRef,
                Subunidad = "NORTE",
                Jornada = "MANANA",
                HorasDia = 4,
                DiasVentana = "MAR-VIE"
            };
            var segunda = new AgAula
            {
                IdPeriodo = 5,
                IdSede = 10,
                IdPrograma = 1,
                Codigo = aulaRef,
                Nombre = aulaRef,
                Capacidad = 0,
                TipoAula = "ESTANDAR",
                Estado = AgEstadoAula.Disponible,
                Semestre = "III",
                Grupo = "B",
                ModalidadVinculacion = "Presencial",
                AulaRef = aulaRef,
                Subunidad = "NORTE",
                Jornada = "NOCHE",
                HorasDia = 8,
                DiasVentana = "LUN-VIE"
            };

            // Act
            var res1 = await _sut.EnsureAulaByRefAsync(primera, CancellationToken.None);
            var res2 = await _sut.EnsureAulaByRefAsync(segunda, CancellationToken.None);

            // Assert
            res1.IsSuccess.Should().BeTrue();
            res2.IsSuccess.Should().BeTrue();
            res2.Value.Should().Be(res1.Value);

            using (var conn = CreateConnection())
            {
                conn.Open();
                int total = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM ag_aula WHERE aula_ref = @Ref AND subunidad = 'NORTE';",
                    new { Ref = aulaRef });
                total.Should().Be(1);

                var row = conn.QuerySingle<(string Jornada, int HorasDia, string DiasVentana)>(
                    "SELECT jornada, horas_dia, dias_ventana FROM ag_aula WHERE id = @Id;",
                    new { Id = res2.Value });
                row.Should().BeEquivalentTo(("NOCHE", 8, "LUN-VIE"));
            }
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenDifferentSubunidad_ShouldKeepSeparateRows()
        {
            // Arrange
            const string aulaRef = "5|10|1|IV|A|PRESENCIAL";
            var aulaNorte = new AgAula { AulaRef = aulaRef, Subunidad = "NORTE", Jornada = "MANANA", HorasDia = 4, DiasVentana = "MAR-VIE" };
            var aulaSur = new AgAula { AulaRef = aulaRef, Subunidad = "SUR", Jornada = "TARDE", HorasDia = 8, DiasVentana = "LUN-VIE" };

            // Act
            var resNorte = await _sut.EnsureAulaByRefAsync(aulaNorte, CancellationToken.None);
            var resSur = await _sut.EnsureAulaByRefAsync(aulaSur, CancellationToken.None);

            // Assert
            resNorte.IsSuccess.Should().BeTrue();
            resSur.IsSuccess.Should().BeTrue();
            resSur.Value.Should().NotBe(resNorte.Value);
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenAulaRefIsEmpty_ShouldReturnFailure()
        {
            // Arrange
            var aula = new AgAula { AulaRef = "   ", Subunidad = "CENTRAL" };

            // Act
            var result = await _sut.EnsureAulaByRefAsync(aula, CancellationToken.None);

            // Assert
            result.IsFailure.Should().BeTrue();
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenMaterializedFromTreeNodes_ShouldUseNodeSedeSubunidad()
        {
            // Arrange
            var k1 = new AgNodoArbolKey(1, 8, "2026-2", "2026-2");
            var k2 = new AgNodoArbolKey(2, 15, "Medellin", "Medellin");
            var k3 = new AgNodoArbolKey(3, 1, "APT", "APT");
            var k4 = new AgNodoArbolKey(4, 0, "VI", "VI");
            var k5 = new AgNodoArbolKey(5, 0, "B", "B");
            var k6 = new AgNodoArbolKey(6, 0, "Presencial", "Presencial")
            {
                Jornada = "TARDE",
                HorasDia = 8,
                DiasVentana = "LUN-VIE"
            };

            var aula = AgAulaFactory.DesdeNodosArbol(k1, k2, k3, k4, k5, k6, "ANTIOQUIA");

            // Act
            var res = await _sut.EnsureAulaByRefAsync(aula, CancellationToken.None);

            // Assert
            res.IsSuccess.Should().BeTrue();
            aula.Subunidad.Should().Be("ANTIOQUIA");
            aula.Capacidad.Should().Be(0);
            aula.TipoAula.Should().Be("ESTANDAR");
            aula.Estado.Should().Be(AgEstadoAula.Disponible);
            aula.Codigo.Should().Be(aula.AulaRef);
            aula.Nombre.Should().Be(aula.AulaRef);

            using (var conn = CreateConnection())
            {
                conn.Open();
                string persistedSub = conn.ExecuteScalar<string>(
                    "SELECT subunidad FROM ag_aula WHERE id = @Id;",
                    new { Id = res.Value });
                persistedSub.Should().Be("ANTIOQUIA");
            }
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenSubunidadDiffersOnlyInCaseOrDiacritics_ShouldKeepSingleCanonicalRow()
        {
            // Arrange (Fase 2739: 'Valle' vs 'VALLE' -> 1 fila)
            const string aulaRef = "5|10|1|V|A|PRESENCIAL";
            var a1 = new AgAula { AulaRef = aulaRef, Subunidad = "Valle", Jornada = "MANANA", HorasDia = 4, DiasVentana = "MAR-VIE" };
            var a2 = new AgAula { AulaRef = aulaRef, Subunidad = "VALLE", Jornada = "NOCHE", HorasDia = 8, DiasVentana = "LUN-VIE" };

            // Act
            var r1 = await _sut.EnsureAulaByRefAsync(a1, CancellationToken.None);
            var r2 = await _sut.EnsureAulaByRefAsync(a2, CancellationToken.None);

            // Assert
            r1.IsSuccess.Should().BeTrue();
            r2.IsSuccess.Should().BeTrue();
            r2.Value.Should().Be(r1.Value);

            using (var conn = CreateConnection())
            {
                conn.Open();
                int total = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula WHERE aula_ref = @Ref;", new { Ref = aulaRef });
                total.Should().Be(1);

                var row = conn.QuerySingle<(string Subunidad, string Jornada, int HorasDia, string DiasVentana)>(
                    "SELECT subunidad, jornada, horas_dia, dias_ventana FROM ag_aula WHERE id = @Id;",
                    new { Id = r2.Value });
                row.Should().BeEquivalentTo(("VALLE", "NOCHE", 8, "LUN-VIE"));
            }
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenV87UniqueIndexDoesNotExist_ShouldUpsertWithoutOnConflictError()
        {
            // Arrange (Fase 2741: vault restaurado sin índice parcial ux_ag_aula_ref_subunidad)
            string dbSinV87 = Path.Combine(Path.GetTempPath(), "EnsureAulaSinV87_" + Guid.NewGuid().ToString("N") + ".sqlite");
            try
            {
                SQLiteConnection.CreateFile(dbSinV87);
                string cs = $"Data Source={dbSinV87};Version=3;";
                using (var conn = new SQLiteConnection(cs))
                {
                    conn.Open();
                    conn.Execute(@"
CREATE TABLE ag_aula (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    idsede INTEGER NOT NULL DEFAULT 0,
    idperiodo INTEGER NOT NULL DEFAULT 0,
    idprograma INTEGER NOT NULL DEFAULT 0,
    codigo TEXT NOT NULL DEFAULT '',
    nombre TEXT NOT NULL DEFAULT '',
    capacidad INTEGER NOT NULL DEFAULT 0,
    tipo_aula TEXT NOT NULL DEFAULT 'ESTANDAR',
    es_virtual INTEGER NOT NULL DEFAULT 0,
    estado INTEGER NOT NULL DEFAULT 1,
    caracteristicas_json TEXT NOT NULL DEFAULT '{}',
    semestre TEXT NOT NULL DEFAULT '',
    grupo TEXT NOT NULL DEFAULT '',
    modalidadVinculacion TEXT NOT NULL DEFAULT 'Presencial',
    fecha_inicio TEXT NOT NULL DEFAULT '',
    fecha_fin TEXT NOT NULL DEFAULT '',
    semestre_inicio TEXT NOT NULL DEFAULT '',
    semestre_fin TEXT NOT NULL DEFAULT '',
    ventana_origen TEXT NOT NULL DEFAULT '',
    aula_ref TEXT NOT NULL DEFAULT '',
    subunidad TEXT NOT NULL DEFAULT '',
    jornada TEXT NOT NULL DEFAULT '',
    horas_dia INTEGER NOT NULL DEFAULT 0,
    dias_ventana TEXT NOT NULL DEFAULT ''
);");
                }

                var repo = new AgScheduleRepository(() => new SQLiteConnection(cs));
                const string aulaRef = "9|3|1|II|A|PRESENCIAL";

                // Act
                var r1 = await repo.EnsureAulaByRefAsync(
                    new AgAula { AulaRef = aulaRef, Subunidad = "Boyacá", Jornada = "MANANA", HorasDia = 4, DiasVentana = "MAR-VIE" },
                    CancellationToken.None);
                var r2 = await repo.EnsureAulaByRefAsync(
                    new AgAula { AulaRef = aulaRef, Subunidad = "BOYACA", Jornada = "TARDE", HorasDia = 8, DiasVentana = "LUN-VIE" },
                    CancellationToken.None);

                // Assert
                r1.IsSuccess.Should().BeTrue();
                r2.IsSuccess.Should().BeTrue();
                r2.Value.Should().Be(r1.Value);

                using (var conn = new SQLiteConnection(cs))
                {
                    conn.Open();
                    int total = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula WHERE aula_ref = @Ref;", new { Ref = aulaRef });
                    total.Should().Be(1);
                }
            }
            finally
            {
                try { if (File.Exists(dbSinV87)) File.Delete(dbSinV87); } catch { }
            }
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenExistingRowHasRawSubunidadCasing_ShouldUpdateDimensionsWithoutMutatingSubunidad()
        {
            // Arrange (Fase 2744: EnsureAulaByRefAsync no debe reescribir la columna subunidad de una fila existente)
            const string aulaRef = "9|4|1|III|A|PRESENCIAL";
            using (var conn = CreateConnection())
            {
                conn.Open();
                conn.Execute(@"
INSERT INTO ag_aula (aula_ref, subunidad, jornada, horas_dia, dias_ventana)
VALUES (@Ref, 'Valle', 'MANANA', 4, 'MAR-VIE');",
                    new { Ref = aulaRef });
            }

            // Act
            var res = await _sut.EnsureAulaByRefAsync(
                new AgAula { AulaRef = aulaRef, Subunidad = "VALLE", Jornada = "NOCHE", HorasDia = 8, DiasVentana = "LUN-VIE" },
                CancellationToken.None);

            // Assert
            res.IsSuccess.Should().BeTrue();

            using (var conn = CreateConnection())
            {
                conn.Open();
                var row = conn.QuerySingle<(string Subunidad, string Jornada, int HorasDia, string DiasVentana)>(
                    "SELECT subunidad, jornada, horas_dia, dias_ventana FROM ag_aula WHERE id = @Id;",
                    new { Id = res.Value });

                row.Should().BeEquivalentTo(("Valle", "NOCHE", 8, "LUN-VIE"));
            }
        }

        [Fact]
        public async Task EnsureAulaByRefAsync_WhenLegacyAulaRefDiffersInCase_ShouldMatchAndNotDuplicate()
        {
            // Arrange (Fase 2753: fila '3|2|1|IX|A|Presencial' + nodo '3|2|1|IX|A|PRESENCIAL' -> 1 sola fila)
            using (var conn = CreateConnection())
            {
                conn.Open();
                conn.Execute(@"
INSERT INTO ag_aula (aula_ref, subunidad, jornada, horas_dia, dias_ventana)
VALUES ('3|2|1|IX|A|Presencial', 'VALLE', 'MANANA', 4, 'MAR-VIE');");
            }

            // Act
            var res = await _sut.EnsureAulaByRefAsync(
                new AgAula
                {
                    AulaRef = "3|2|1|IX|A|PRESENCIAL",
                    Subunidad = "VALLE",
                    Jornada = "TARDE",
                    HorasDia = 8,
                    DiasVentana = "LUN-VIE"
                },
                CancellationToken.None);

            // Assert
            res.IsSuccess.Should().BeTrue();

            using (var conn = CreateConnection())
            {
                conn.Open();
                int total = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM ag_aula WHERE UPPER(aula_ref) = '3|2|1|IX|A|PRESENCIAL';");
                total.Should().Be(1);

                var row = conn.QuerySingle<(string Jornada, int HorasDia, string DiasVentana)>(
                    "SELECT jornada, horas_dia, dias_ventana FROM ag_aula WHERE id = @Id;",
                    new { Id = res.Value });
                row.Should().BeEquivalentTo(("TARDE", 8, "LUN-VIE"));
            }
        }
    }
}
