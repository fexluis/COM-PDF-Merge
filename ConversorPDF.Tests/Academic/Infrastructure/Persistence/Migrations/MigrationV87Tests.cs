using System;
using System.Data.SQLite;
using System.Linq;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations;
using Dapper;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Persistence.Migrations
{
    public class MigrationV87Tests
    {
        private readonly MigrationV87_IdentidadAulaRef _sut;

        public MigrationV87Tests()
        {
            _sut = new MigrationV87_IdentidadAulaRef();
        }

        [Fact]
        public void Up_WhenSubunidadIsNullOrWhitespace_ShouldNormalizeToEmpty()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (aula_ref, subunidad, jornada, horas_dia, dias_ventana)
VALUES ('1|1|1|I|A|PRESENCIAL', NULL, 'MANANA', 4, 'MAR-VIE'),
       ('1|1|1|II|A|PRESENCIAL', '   ', 'TARDE', 4, 'LUN-JUE'),
       ('  1|1|1|III|A|PRESENCIAL  ', ' NORTE ', 'NOCHE', 4, 'VIE-SAB');");

                // Act
                _sut.Up(conn, null);

                // Assert
                var filas = conn.Query<(string AulaRef, string Subunidad)>(
                    "SELECT aula_ref, subunidad FROM ag_aula ORDER BY id ASC;").ToList();

                filas.Should().BeEquivalentTo(new[]
                {
                    ("1|1|1|I|A|PRESENCIAL", string.Empty),
                    ("1|1|1|II|A|PRESENCIAL", string.Empty),
                    ("1|1|1|III|A|PRESENCIAL", "NORTE")
                });
            }
        }

        [Fact]
        public void Up_WhenDuplicatesExistWithCorridaReference_ShouldKeepCorridaRowAndReassignAllFks()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(10, '2|1|1|I|A|PRESENCIAL', 'CENTRAL', 'MANANA', 4, 'MAR-VIE'),
(20, '2|1|1|I|A|PRESENCIAL', 'CENTRAL', '', 0, ''),
(30, '2|1|1|I|A|PRESENCIAL', 'CENTRAL', 'NOCHE', 8, 'LUN-VIE');

INSERT INTO ag_corrida (id, idaula) VALUES (100, 20), (101, 30);
INSERT INTO ag_aula_asignatura (id_aula, id_asignatura) VALUES (10, 1), (10, 2), (20, 1), (30, 3);
INSERT INTO ag_gen (id, id_aula) VALUES (1, 10), (2, 30);
INSERT INTO ag_sesiones (id, id_aula) VALUES (1, 10), (2, 30);
INSERT INTO ag_promocion (id, idaula) VALUES (1, 10);
INSERT INTO ag_candidato_plan_aprobado (operacion, intento, id_aula) VALUES
('op1', 'int-1', 20),
('op2', 'int-1', 10),
('op3', 'int-2', 30);");

                // Act
                _sut.Up(conn, null);

                // Assert: id=20 y id=30 son referenciados por corrida; id=30 tiene 3 dimensiones vs 0 de id=20 -> conserva id=30
                var idsRestantes = conn.Query<long>(
                    "SELECT id FROM ag_aula WHERE aula_ref = '2|1|1|I|A|PRESENCIAL' AND subunidad = 'CENTRAL';").ToList();
                idsRestantes.Should().Equal(30L);

                var corridas = conn.Query<long>("SELECT DISTINCT idaula FROM ag_corrida;").ToList();
                corridas.Should().Equal(30L);

                var asigs = conn.Query<(long IdAula, int IdAsig)>(
                    "SELECT id_aula, id_asignatura FROM ag_aula_asignatura ORDER BY id_asignatura;").ToList();
                asigs.Should().BeEquivalentTo(new[] { (30L, 1), (30L, 2), (30L, 3) });

                conn.Query<long>("SELECT DISTINCT id_aula FROM ag_gen;").Should().Equal(30L);
                conn.Query<long>("SELECT DISTINCT id_aula FROM ag_sesiones;").Should().Equal(30L);
                conn.Query<long>("SELECT DISTINCT idaula FROM ag_promocion;").Should().Equal(30L);

                var candidatos = conn.Query<(string Intento, long IdAula)>(
                    "SELECT intento, id_aula FROM ag_candidato_plan_aprobado ORDER BY intento;").ToList();
                candidatos.Should().BeEquivalentTo(new[] { ("int-1", 30L), ("int-2", 30L) });
            }
        }

        [Fact]
        public void Up_WhenDuplicatesWithoutCorrida_ShouldKeepMostCompleteDimensionsThenLowestId()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(1, '3|1|1|I|A|PRESENCIAL', '', '', 0, ''),
(2, '3|1|1|I|A|PRESENCIAL', '', 'MANANA', 4, 'MAR-VIE'),
(3, '3|1|1|I|A|PRESENCIAL', '', 'TARDE', 8, 'LUN-VIE');");

                // Act
                _sut.Up(conn, null);

                // Assert: id=2 e id=3 empatan con 3 dimensiones completas -> gana id=2 por id ASC
                long idConservado = conn.ExecuteScalar<long>(
                    "SELECT id FROM ag_aula WHERE aula_ref = '3|1|1|I|A|PRESENCIAL' AND subunidad = '';");
                idConservado.Should().Be(2L);
            }
        }

        [Fact]
        public void Up_WhenMigrated_ShouldRejectDuplicateAulaRefAndSubunidadButPreserveDemoRows()
        {
            // Arrange
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (aula_ref, subunidad, codigo) VALUES
('', 'DEMO', 'A-101'),
('', 'DEMO', 'A-102'),
('4|1|1|I|A|PRESENCIAL', 'SUR', 'C1');");

                // Act
                _sut.Up(conn, null);

                // Assert: aulas demo con aula_ref='' se preservan intactas
                int demoCount = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM ag_aula WHERE subunidad = 'DEMO';");
                demoCount.Should().Be(2);

                // Assert: el índice único rechaza un duplicado (aula_ref, subunidad)
                Action insertDuplicado = () => conn.Execute(
                    "INSERT INTO ag_aula (aula_ref, subunidad, codigo) VALUES ('4|1|1|I|A|PRESENCIAL', 'SUR', 'C2');");
                insertDuplicado.Should().Throw<SQLiteException>();
            }
        }

        [Fact]
        public void Up_WhenSchemaCheckIndeterminate_ShouldThrow()
        {
            // Arrange: conexión cerrada -> TablaExiste == ExistenciaSql.Indeterminada
            using (var conn = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                // Act
                Action act = () => _sut.Up(conn, null);

                // Assert
                act.Should().Throw<InvalidOperationException>()
                    .WithMessage("*Esquema indeterminado*");
            }
        }

        [Fact]
        public void Up_WhenSubunidadDiffersInCaseOrDiacritics_ShouldDeduplicateIntoSingleCanonicalRow()
        {
            // Arrange (Fase 2739)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(1, '6|1|1|I|A|PRESENCIAL', 'Valle', '', 0, ''),
(2, '6|1|1|I|A|PRESENCIAL', 'VALLE', 'MANANA', 4, 'MAR-VIE'),
(3, '6|2|1|I|A|PRESENCIAL', 'Boyacá', 'TARDE', 8, 'LUN-VIE'),
(4, '6|2|1|I|A|PRESENCIAL', 'BOYACA', '', 0, '');");

                // Act
                _sut.Up(conn, null);

                // Assert
                var filas = conn.Query<(long Id, string AulaRef, string Subunidad)>(
                    "SELECT id, aula_ref, subunidad FROM ag_aula ORDER BY id ASC;").ToList();

                filas.Should().BeEquivalentTo(new[]
                {
                    (2L, "6|1|1|I|A|PRESENCIAL", "VALLE"),
                    (3L, "6|2|1|I|A|PRESENCIAL", "BOYACA")
                });
            }
        }

        [Fact]
        public void Up_WhenFutureChildTableHasIdAulaAndUniqueConstraint_ShouldDiscoverAndReassignDynamically()
        {
            // Arrange (Fase 2740: tabla hija no hardcodeada descubierta por esquema)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
CREATE TABLE ag_futura_auditoria (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    codigo TEXT NOT NULL,
    id_aula INTEGER NOT NULL,
    UNIQUE (codigo, id_aula)
);
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(100, '7|1|1|I|A|PRESENCIAL', 'VALLE', 'MANANA', 4, 'MAR-VIE'),
(101, '7|1|1|I|A|PRESENCIAL', 'Valle', '', 0, '');
INSERT INTO ag_futura_auditoria (codigo, id_aula) VALUES
('K1', 100),
('K1', 101),
('K2', 101);");

                // Act
                _sut.Up(conn, null);

                // Assert: tabla descubierta dinámicamente, colisión ('K1',101) eliminada, ('K2',101) reasignada a 100
                var filasHijas = conn.Query<(string Codigo, long IdAula)>(
                    "SELECT codigo, id_aula FROM ag_futura_auditoria ORDER BY codigo ASC;").ToList();

                filasHijas.Should().BeEquivalentTo(new[]
                {
                    ("K1", 100L),
                    ("K2", 100L)
                });
            }
        }

        [Fact]
        public void Up_WhenChildTableHasSingleColumnUniqueOnIdAula_ShouldResolveCollisionMigrateUnmatchedAndAlwaysCreateUniqueIndex()
        {
            // Arrange (Fase 2751: UNIQUE(id_aula) es 1 fila por aula -> si @IdConservado ya tiene fila se borra @IdDesc;
            // si solo @IdDesc tiene fila se migra a @IdConservado; el índice ux_ag_aula_ref_subunidad se crea siempre)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
CREATE TABLE ag_config_aula_1a1 (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    id_aula INTEGER NOT NULL UNIQUE,
    nota TEXT NOT NULL
);
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(100, '8|1|1|I|A|PRESENCIAL', 'VALLE', 'MANANA', 4, 'MAR-VIE'),
(101, '8|1|1|I|A|PRESENCIAL', 'Valle', '', 0, ''),
(200, '8|9|1|I|A|PRESENCIAL', 'SUR', 'TARDE', 8, 'LUN-VIE'),
(201, '8|9|1|I|A|PRESENCIAL', 'Sur', '', 0, '');
INSERT INTO ag_config_aula_1a1 (id_aula, nota) VALUES
(100, 'conservada'),
(101, 'descartada'),
(201, 'solo-en-descartada');");

                // Act
                _sut.Up(conn, null);

                // Assert: ambos pares fusionados a 1 fila cada uno
                conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula WHERE aula_ref = '8|1|1|I|A|PRESENCIAL';").Should().Be(1);
                conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula WHERE aula_ref = '8|9|1|I|A|PRESENCIAL';").Should().Be(1);

                // Assert: par 100/101 conserva 'conservada'; par 200/201 migra 'solo-en-descartada' a id=200
                var filas1a1 = conn.Query<(long IdAula, string Nota)>(
                    "SELECT id_aula, nota FROM ag_config_aula_1a1 ORDER BY id_aula ASC;").ToList();
                filas1a1.Should().BeEquivalentTo(new[]
                {
                    (100L, "conservada"),
                    (200L, "solo-en-descartada")
                });

                // Assert: índice único ux_ag_aula_ref_subunidad creado y activo
                Action dup = () => conn.Execute(
                    "INSERT INTO ag_aula (aula_ref, subunidad) VALUES ('8|1|1|I|A|PRESENCIAL', 'VALLE');");
                dup.Should().Throw<SQLiteException>();
            }
        }

        [Fact]
        public void Up_WhenChildTableHasPartialUniqueIndexOnIdAula_ShouldPreserveHistoricalRowsOnReassign()
        {
            // Arrange (Fase 2745: índice parcial WHERE activo=1 no debe provocar borrado masivo de filas históricas activo=0)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
CREATE TABLE ag_historial_parcial (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    id_aula INTEGER NOT NULL,
    activo INTEGER NOT NULL
);
CREATE UNIQUE INDEX ux_hist_parcial_activo ON ag_historial_parcial(id_aula) WHERE activo = 1;
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(100, '8|2|1|I|A|PRESENCIAL', 'VALLE', 'MANANA', 4, 'MAR-VIE'),
(101, '8|2|1|I|A|PRESENCIAL', 'Valle', '', 0, '');
INSERT INTO ag_historial_parcial (id_aula, activo) VALUES
(100, 1),
(101, 0),
(101, 0);");

                // Act
                _sut.Up(conn, null);

                // Assert: las 2 filas históricas inactivas se reasignan a 100 sin borrarse
                int total = conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_historial_parcial WHERE id_aula = 100;");
                total.Should().Be(3);
            }
        }

        [Fact]
        public void Up_WhenAulaRefDiffersOnlyInCase_ShouldNormalizeToUppercaseAndDeduplicateIntoSingleRow()
        {
            // Arrange (Fase 2753: '3|2|1|ix|a|Presencial' vs '3|2|1|IX|A|PRESENCIAL' -> 1 sola fila)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
INSERT INTO ag_aula (id, aula_ref, subunidad, jornada, horas_dia, dias_ventana) VALUES
(10, '3|2|1|ix|a|Presencial', 'VALLE', '', 0, ''),
(11, '3|2|1|IX|A|PRESENCIAL', 'VALLE', 'NOCHE', 4, 'MAR-VIE');");

                // Act
                _sut.Up(conn, null);

                // Assert
                var filas = conn.Query<(long Id, string AulaRef, string Subunidad)>(
                    "SELECT id, aula_ref, subunidad FROM ag_aula;").ToList();
                filas.Should().BeEquivalentTo(new[]
                {
                    (11L, "3|2|1|IX|A|PRESENCIAL", "VALLE")
                });
            }
        }

        [Fact]
        public void Up_WhenAgArbolNodoHasMixedCaseAulaRefDuplicates_ShouldResolveUniqueCollisionAndCanonicalize()
        {
            // Arrange (Fase 2755: ag_arbol_nodo con uq_ag_arbol_nodo(idarbol, aula_ref) y colisión de caja)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
CREATE TABLE ag_arbol_nodo (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    idarbol INTEGER NOT NULL,
    aula_ref TEXT NOT NULL DEFAULT ''
);
CREATE UNIQUE INDEX uq_ag_arbol_nodo ON ag_arbol_nodo(idarbol, aula_ref);
INSERT INTO ag_arbol_nodo (id, idarbol, aula_ref) VALUES
(1, 10, '3|2|1|ix|a|Presencial'),
(2, 10, '3|2|1|IX|A|PRESENCIAL'),
(3, 10, ' 3|2|1|v|b|Presencial ');");

                // Act
                _sut.Up(conn, null);

                // Assert: colisión resuelta (1 fila para IX|A) y todos los aula_ref en mayúsculas canónicas
                var nodos = conn.Query<(long Id, int IdArbol, string AulaRef)>(
                    "SELECT id, idarbol, aula_ref FROM ag_arbol_nodo ORDER BY id ASC;").ToList();
                nodos.Should().BeEquivalentTo(new[]
                {
                    (1L, 10, "3|2|1|IX|A|PRESENCIAL"),
                    (3L, 10, "3|2|1|V|B|PRESENCIAL")
                });
            }
        }

        [Fact]
        public void Up_WhenAgArbolNodoHasEmptyAulaRefRows_ShouldPreserveAllEmptyRowsWhileDeduplicatingNonEmpty()
        {
            // Arrange (Fase 2757: 3 filas con aula_ref='' mismo idarbol deben conservarse las 3; colisión no vacía -> 1)
            using (var conn = CrearBaseEnMemoria())
            {
                conn.Execute(@"
CREATE TABLE ag_arbol_nodo (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    idarbol INTEGER NOT NULL,
    aula_ref TEXT NOT NULL DEFAULT ''
);
INSERT INTO ag_arbol_nodo (id, idarbol, aula_ref) VALUES
(1, 20, ''),
(2, 20, ''),
(3, 20, ''),
(4, 20, '3|2|1|ix|a|Presencial'),
(5, 20, '3|2|1|IX|A|PRESENCIAL');");

                // Act
                _sut.Up(conn, null);

                // Assert: siguen las 3 filas con aula_ref='' y 1 sola fila canónica para la clave no vacía
                int vacias = conn.ExecuteScalar<int>(
                    "SELECT COUNT(*) FROM ag_arbol_nodo WHERE idarbol = 20 AND aula_ref = '';");
                vacias.Should().Be(3);

                var noVacias = conn.Query<string>(
                    "SELECT aula_ref FROM ag_arbol_nodo WHERE idarbol = 20 AND aula_ref <> '';").ToList();
                noVacias.Should().Equal("3|2|1|IX|A|PRESENCIAL");
            }
        }

        private static SQLiteConnection CrearBaseEnMemoria()
        {
            var conn = new SQLiteConnection("Data Source=:memory:;Version=3;");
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
    aula_ref TEXT DEFAULT '',
    subunidad TEXT DEFAULT '',
    jornada TEXT NOT NULL DEFAULT '',
    horas_dia INTEGER NOT NULL DEFAULT 0,
    dias_ventana TEXT NOT NULL DEFAULT ''
);
CREATE TABLE ag_corrida (id INTEGER PRIMARY KEY AUTOINCREMENT, idaula INTEGER DEFAULT 0);
CREATE TABLE ag_aula_asignatura (id_aula INTEGER NOT NULL, id_asignatura INTEGER NOT NULL, PRIMARY KEY (id_aula, id_asignatura));
CREATE TABLE ag_gen (id INTEGER PRIMARY KEY AUTOINCREMENT, id_aula INTEGER NOT NULL DEFAULT 0);
CREATE TABLE ag_sesiones (id INTEGER PRIMARY KEY AUTOINCREMENT, id_aula INTEGER NOT NULL DEFAULT 0);
CREATE TABLE ag_promocion (id INTEGER PRIMARY KEY AUTOINCREMENT, idaula INTEGER NOT NULL DEFAULT 0);
CREATE TABLE ag_candidato_plan_aprobado (operacion TEXT PRIMARY KEY NOT NULL, intento TEXT NOT NULL, id_aula INTEGER NOT NULL, UNIQUE (intento, id_aula));");
            return conn;
        }
    }
}
