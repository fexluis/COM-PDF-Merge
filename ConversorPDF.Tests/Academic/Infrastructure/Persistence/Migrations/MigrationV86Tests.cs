using System;
using System.Data.SQLite;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations;
using Dapper;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Persistence.Migrations
{
    public class MigrationV86Tests
    {
        private readonly MigrationV86_SembrarAsignaturaCupoProfundizacion _sut;

        public MigrationV86Tests()
        {
            _sut = new MigrationV86_SembrarAsignaturaCupoProfundizacion();
        }

        [Fact]
        public void Up_WhenAsignaturaNoExiste_ShouldInsertRowWithExpectedValues()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var expected = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT011",
                    CodMateria = "APT56-CRD",
                    UniTeorica = 7,
                    Metodologia = "A Distancia",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundización",
                    Creditos = 7,
                    IntHoraria = 112,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Teorico - Práctico",
                    Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                    Subunidad = string.Empty
                };

                // Act
                _sut.Up(conn, null);

                // Assert
                var actual = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 308 });
                actual.Should().BeEquivalentTo(expected);
            }
        }

        [Fact]
        public void Up_WhenExecutedTwice_ShouldKeepSingleRow()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                // Act
                _sut.Up(conn, null);
                _sut.Up(conn, null);

                // Assert
                int count = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM asignaturas WHERE id = 308 OR abreviatura = 'CUPRO';");
                count.Should().Be(1);
            }
        }

        [Fact]
        public void Up_WhenProgramaMissing_ShouldNotInsertNorThrow()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: false))
            {
                // Act
                Action act = () => _sut.Up(conn, null);

                // Assert
                act.Should().NotThrow();
                int count = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;");
                count.Should().Be(0);
            }
        }

        [Fact]
        public void Up_WhenId308BelongsToOtherSubject_ShouldPreserveExistingAndInsertCupRoWithDeterministicId()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var existing = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "IX",
                    NumNivel = 9,
                    CodUnidad = "PT999",
                    CodMateria = "OTRA-99",
                    UniTeorica = 3,
                    Metodologia = "Presencial",
                    Abreviatura = "OTRA",
                    Nucleo = "C",
                    Nombre = "Asignatura Preexistente Ajena",
                    Creditos = 3,
                    IntHoraria = 48,
                    TipoAsignatura = "FUNDAMENTACION",
                    TipoCredito = "Teorico",
                    Prerequisito = "N. A.",
                    Subunidad = "VALLE"
                };

                var expectedCupRo = new AsignaturaRow
                {
                    Id = 2000308,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT011",
                    CodMateria = "APT56-CRD",
                    UniTeorica = 7,
                    Metodologia = "A Distancia",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundización",
                    Creditos = 7,
                    IntHoraria = 112,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Teorico - Práctico",
                    Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                    Subunidad = string.Empty
                };

                InsertarAsignatura(conn, existing);

                // Act (dos ejecuciones para verificar idempotencia por PK determinista 2000308)
                _sut.Up(conn, null);
                _sut.Up(conn, null);

                // Assert
                int totalCount = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;");
                totalCount.Should().Be(2);

                var actual308 = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 308 });
                actual308.Should().BeEquivalentTo(existing);

                var actualCupRo = conn.QuerySingle<AsignaturaRow>(
                    SqlSelectAsignaturaBase + " WHERE abreviatura = @Abreviatura;",
                    new { Abreviatura = "CUPRO" });
                actualCupRo.Id.Should().Be(2000308);
                actualCupRo.Should().BeEquivalentTo(expectedCupRo);
            }
        }

        [Fact]
        public void Up_WhenExistingCupRoHasTypo_ShouldNormalizeOnlyNombre()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var seededWithTypo = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT-EDIT",
                    CodMateria = "APT56-EDIT",
                    UniTeorica = 6,
                    Metodologia = "Presencial",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundizacón",
                    Creditos = 6,
                    IntHoraria = 96,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Práctico",
                    Prerequisito = "Edición local del usuario",
                    Subunidad = "VALLE"
                };

                InsertarAsignatura(conn, seededWithTypo);

                var expected = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT-EDIT",
                    CodMateria = "APT56-EDIT",
                    UniTeorica = 6,
                    Metodologia = "Presencial",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundización",
                    Creditos = 6,
                    IntHoraria = 96,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Práctico",
                    Prerequisito = "Edición local del usuario",
                    Subunidad = "VALLE"
                };

                // Act
                _sut.Up(conn, null);

                // Assert
                int count = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM asignaturas WHERE id = 308 OR abreviatura = 'CUPRO';");
                count.Should().Be(1);

                var actual = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 308 });
                actual.Should().BeEquivalentTo(expected);
            }
        }

        [Fact]
        public void Up_WhenCupRoExistsWithDifferentIdAndTypo_ShouldNormalizeThatRowWithoutInserting308()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var seededWithOtherId = new AsignaturaRow
                {
                    Id = 999,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT011",
                    CodMateria = "APT56-CRD",
                    UniTeorica = 7,
                    Metodologia = "A Distancia",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundizacón",
                    Creditos = 7,
                    IntHoraria = 112,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Teorico - Práctico",
                    Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                    Subunidad = "CAUCA"
                };

                InsertarAsignatura(conn, seededWithOtherId);

                var expected = new AsignaturaRow
                {
                    Id = 999,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT011",
                    CodMateria = "APT56-CRD",
                    UniTeorica = 7,
                    Metodologia = "A Distancia",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundización",
                    Creditos = 7,
                    IntHoraria = 112,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Teorico - Práctico",
                    Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                    Subunidad = "CAUCA"
                };

                // Act
                _sut.Up(conn, null);

                // Assert
                int totalCount = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;");
                totalCount.Should().Be(1);

                int count308 = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas WHERE id = 308;");
                count308.Should().Be(0);

                var actual = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 999 });
                actual.Should().BeEquivalentTo(expected);
            }
        }

        [Fact]
        public void Up_WhenFallbackIdOccupiedBut308Free_ShouldInsertWith308()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var otherOnFallback = new AsignaturaRow
                {
                    Id = 2000308,
                    IdPrograma = 1,
                    Semestre = "VIII",
                    NumNivel = 8,
                    CodUnidad = "PT888",
                    CodMateria = "OTRA-88",
                    UniTeorica = 2,
                    Metodologia = "Presencial",
                    Abreviatura = "OTRA2",
                    Nucleo = "C",
                    Nombre = "Otra Asignatura En Id Respaldo",
                    Creditos = 2,
                    IntHoraria = 32,
                    TipoAsignatura = "FUNDAMENTACION",
                    TipoCredito = "Teorico",
                    Prerequisito = "N. A.",
                    Subunidad = "VALLE"
                };

                var expectedCupRo = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "X",
                    NumNivel = 10,
                    CodUnidad = "PT011",
                    CodMateria = "APT56-CRD",
                    UniTeorica = 7,
                    Metodologia = "A Distancia",
                    Abreviatura = "CUPRO",
                    Nucleo = "LE",
                    Nombre = "Curso de Profundización",
                    Creditos = 7,
                    IntHoraria = 112,
                    TipoAsignatura = "PROFUNDIZACION",
                    TipoCredito = "Teorico - Práctico",
                    Prerequisito = "Haber cursado y aprobado el 85% de los créditos",
                    Subunidad = string.Empty
                };

                InsertarAsignatura(conn, otherOnFallback);

                // Act
                _sut.Up(conn, null);

                // Assert
                int totalCount = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;");
                totalCount.Should().Be(2);

                var actualFallback = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 2000308 });
                actualFallback.Should().BeEquivalentTo(otherOnFallback);

                var actualCupRo = conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 308 });
                actualCupRo.Should().BeEquivalentTo(expectedCupRo);
            }
        }

        [Fact]
        public void Up_WhenBothIdsOccupiedAndNoCupRo_ShouldThrowWithoutInserting()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria(incluirProgramaUno: true))
            {
                var otherOn308 = new AsignaturaRow
                {
                    Id = 308,
                    IdPrograma = 1,
                    Semestre = "IX",
                    NumNivel = 9,
                    CodUnidad = "PT999",
                    CodMateria = "OTRA-99",
                    UniTeorica = 3,
                    Metodologia = "Presencial",
                    Abreviatura = "OTRA1",
                    Nucleo = "C",
                    Nombre = "Asignatura Preexistente En 308",
                    Creditos = 3,
                    IntHoraria = 48,
                    TipoAsignatura = "FUNDAMENTACION",
                    TipoCredito = "Teorico",
                    Prerequisito = "N. A.",
                    Subunidad = "VALLE"
                };

                var otherOnFallback = new AsignaturaRow
                {
                    Id = 2000308,
                    IdPrograma = 1,
                    Semestre = "VIII",
                    NumNivel = 8,
                    CodUnidad = "PT888",
                    CodMateria = "OTRA-88",
                    UniTeorica = 2,
                    Metodologia = "Presencial",
                    Abreviatura = "OTRA2",
                    Nucleo = "C",
                    Nombre = "Asignatura Preexistente En 2000308",
                    Creditos = 2,
                    IntHoraria = 32,
                    TipoAsignatura = "FUNDAMENTACION",
                    TipoCredito = "Teorico",
                    Prerequisito = "N. A.",
                    Subunidad = "VALLE"
                };

                InsertarAsignatura(conn, otherOn308);
                InsertarAsignatura(conn, otherOnFallback);

                // Act
                Action act = () => _sut.Up(conn, null);

                // Assert
                act.Should().Throw<InvalidOperationException>();

                int cuproCount = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM asignaturas WHERE abreviatura = 'CUPRO';");
                cuproCount.Should().Be(0);

                int totalCount = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;");
                totalCount.Should().Be(2);

                conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 308 })
                    .Should().BeEquivalentTo(otherOn308);
                conn.QuerySingle<AsignaturaRow>(SqlSelectAsignaturaPorId, new { Id = 2000308 })
                    .Should().BeEquivalentTo(otherOnFallback);
            }
        }

        [Fact]
        public void Up_WhenSchemaCheckIndeterminate_ShouldThrow()
        {
            // Arrange (sin Open(): conn.State != Open => TablaExiste == ExistenciaSql.Indeterminada)
            using (var conn = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                // Act
                Action act = () => _sut.Up(conn, null);

                // Assert
                act.Should().Throw<InvalidOperationException>()
                    .WithMessage("*Esquema indeterminado*");
            }
        }

        private const string SqlSelectAsignaturaBase = @"
SELECT
    id AS Id,
    idprograma AS IdPrograma,
    semestre AS Semestre,
    num_nivel AS NumNivel,
    cod_unidad AS CodUnidad,
    cod_materia AS CodMateria,
    uni_teorica AS UniTeorica,
    metodologia AS Metodologia,
    abreviatura AS Abreviatura,
    nucleo AS Nucleo,
    nombre AS Nombre,
    creditos AS Creditos,
    int_horaria AS IntHoraria,
    tipoasignatura AS TipoAsignatura,
    tipocredito AS TipoCredito,
    prerequisito AS Prerequisito,
    subunidad AS Subunidad
FROM asignaturas";

        private const string SqlSelectAsignaturaPorId = SqlSelectAsignaturaBase + " WHERE id = @Id;";

        private static SQLiteConnection CrearBaseEnMemoria(bool incluirProgramaUno)
        {
            var conn = new SQLiteConnection("Data Source=:memory:;Version=3;");
            conn.Open();

            conn.Execute(@"
PRAGMA foreign_keys = ON;
CREATE TABLE programas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombreprograma TEXT,
    abreviatura TEXT,
    pensum INTEGER,
    actual INTEGER DEFAULT 0,
    activo INTEGER DEFAULT 0,
    modalidad TEXT,
    subunidad TEXT DEFAULT ''
);
CREATE TABLE asignaturas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    idprograma INTEGER,
    semestre TEXT,
    num_nivel INTEGER,
    cod_unidad TEXT,
    cod_materia TEXT,
    uni_teorica INTEGER,
    metodologia TEXT,
    abreviatura TEXT,
    nucleo TEXT,
    nombre TEXT,
    creditos INTEGER,
    int_horaria INTEGER,
    tipoasignatura TEXT,
    tipocredito TEXT,
    prerequisito TEXT,
    subunidad TEXT DEFAULT '',
    FOREIGN KEY(idprograma) REFERENCES programas(id)
);");

            if (incluirProgramaUno)
            {
                conn.Execute(
                    "INSERT INTO programas (id, nombreprograma, abreviatura, pensum, actual, activo, modalidad) " +
                    "VALUES (1, 'ADMINISTRACION PÚBLICA TERRITORIAL', 'APT-53', 53, 1, 1, 'PREGRADO');");
            }

            return conn;
        }

        private static void InsertarAsignatura(SQLiteConnection conn, AsignaturaRow row)
        {
            conn.Execute(@"
INSERT INTO asignaturas (
    id, idprograma, semestre, num_nivel, cod_unidad, cod_materia,
    uni_teorica, metodologia, abreviatura, nucleo, nombre,
    creditos, int_horaria, tipoasignatura, tipocredito, prerequisito, subunidad
) VALUES (
    @Id, @IdPrograma, @Semestre, @NumNivel, @CodUnidad, @CodMateria,
    @UniTeorica, @Metodologia, @Abreviatura, @Nucleo, @Nombre,
    @Creditos, @IntHoraria, @TipoAsignatura, @TipoCredito, @Prerequisito, @Subunidad
);", row);
        }

        private sealed class AsignaturaRow
        {
            public int Id { get; set; }
            public int IdPrograma { get; set; }
            public string Semestre { get; set; }
            public int NumNivel { get; set; }
            public string CodUnidad { get; set; }
            public string CodMateria { get; set; }
            public int UniTeorica { get; set; }
            public string Metodologia { get; set; }
            public string Abreviatura { get; set; }
            public string Nucleo { get; set; }
            public string Nombre { get; set; }
            public int Creditos { get; set; }
            public int IntHoraria { get; set; }
            public string TipoAsignatura { get; set; }
            public string TipoCredito { get; set; }
            public string Prerequisito { get; set; }
            public string Subunidad { get; set; }
        }
    }
}
