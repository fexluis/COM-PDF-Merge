using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using System.Security;
using System.Threading;
using System.Threading.Tasks;
using ConversorPDF.XLL.Academic.Application.Interfaces;
using ConversorPDF.XLL.Academic.Application.Services;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Interfaces;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Context;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories;
using ConversorPDF.XLL.Academic.UI.Forms;
using CSharpFunctionalExtensions;
using Dapper;
using FluentAssertions;
using Moq;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Persistence
{
    public sealed class AgExclusionAsignaturasTests : IDisposable
    {
        private readonly string _archivo = Path.GetTempFileName();

        private SQLiteConnection CrearConexion()
            => new SQLiteConnection(new SQLiteConnectionStringBuilder { DataSource = _archivo, Pooling = false }.ConnectionString);

        public void Dispose()
        {
            try
            {
                if (File.Exists(_archivo))
                {
                    File.Delete(_archivo);
                }
            }
            catch
            {
                // Limpieza defensiva en Windows
            }
        }

        [Theory]
        [InlineData(847, "X", "CUPRO")]
        [InlineData(904, " 10 ", " cupro ")]
        public async Task CrearAulaAsociaSoloAsignaturasElegibles(int idCurso, string semestre, string abreviatura)
        {
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute(@"
INSERT INTO asignaturas VALUES
    (@IdCurso, 42, @Semestre, @Abreviatura, ''),
    (56, 42, 'X', 'OPGRA', ''),
    (75, 42, 'IX', 'CUPRO', ''),
    (76, 17, 'X', 'CUPRO', '');",
                    new { IdCurso = idCurso, Semestre = semestre, Abreviatura = abreviatura });
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                var repo = new AgScheduleRepository(CrearConexion);
                var resultado = await repo.InsertAulaConAsignaturasAsync(Aula(), CancellationToken.None);

                Assert.True(resultado.IsSuccess, resultado.IsFailure ? resultado.Error : string.Empty);
                Assert.Equal(new[] { 56 }, db.Query<int>(
                    "SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id;", new { Id = resultado.Value }));
                // Fase 2766: siembra dinámica desde catálogo excluye CUPRO en semestre X/10 tanto en APT-53 como en APT-52,
                // preservando CUPRO en semestre IX (id=75) y OPGRA en semestre X (id=56).
                Assert.Equal(new[] { 76, idCurso }.OrderBy(x => x),
                    db.Query<int>("SELECT id FROM ag_asignaturas_excluidas ORDER BY id;"));
                Assert.Equal(4, db.ExecuteScalar<int>("SELECT COUNT(*) FROM asignaturas;"));

                var rechazo = await repo.InsertAulaAsignaturasAsync(resultado.Value, new[] { idCurso }, CancellationToken.None);
                Assert.True(rechazo.IsFailure);
                Assert.Contains("CUPRO", rechazo.Error);
                Assert.Equal(new[] { 56 }, db.Query<int>(
                    "SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id;", new { Id = resultado.Value }));

                var staging = await repo.GuardarStagingAsync(1, 1,
                    new[] { new AgVinculacion { IdAsignatura = idCurso } }, Array.Empty<AgSesion>(), CancellationToken.None);
                Assert.True(staging.IsFailure);
                Assert.Contains("CUPRO", staging.Error);
                Assert.Equal(0, db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_vinculaciones;"));
            }
        }

        [Fact]
        public async Task CrearAulaSinMateriasElegiblesNoPersisteElAula()
        {
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute("INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);
                var antes = db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula;");

                var resultado = await new AgScheduleRepository(CrearConexion)
                    .InsertAulaConAsignaturasAsync(Aula(), CancellationToken.None);

                Assert.True(resultado.IsFailure);
                Assert.Contains("asignaturas elegibles", resultado.Error);
                Assert.Equal(antes, db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula;"));
            }
        }

        [Fact]
        public async Task EnsureAulaConAsignaturasAsync_WhenMonoCupro_ShouldFailAndNotPersistAula()
        {
            // Arrange (Fase 2762): la ruta viva de materialización individual debe rechazar aulas mono-CUPRO sin crear fila en ag_aula.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute("INSERT INTO asignaturas VALUES (847, 42, ' 10 ', ' cupro ', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);
                int antes = db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula;");

                var aula = Aula();
                aula.AulaRef = "1|1|42|X|A|PRESENCIAL";
                var repo = new AgScheduleRepository(CrearConexion);

                // Act
                var result = await repo.EnsureAulaConAsignaturasAsync(aula, CancellationToken.None);

                // Assert
                result.IsFailure.Should().BeTrue();
                result.Error.Should().Contain("asignaturas elegibles");
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula;").Should().Be(antes);
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula_asignatura;").Should().Be(0);
            }
        }

        [Fact]
        public async Task EnsureAulaConAsignaturasAsync_WhenSemestreHasSpacesAndMixedSubjects_ShouldPersistAndAssociateOnlyEligible()
        {
            // Arrange (Fases 2762 y 2767): normalización UPPER(TRIM(a.semestre)) incluye candidatas con espacios (' 10 ')
            // y excluye CUPRO al asociar ag_aula_asignatura dentro de la misma transacción.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute(@"
INSERT INTO asignaturas VALUES
    (904, 42, ' 10 ', ' cupro ', ''),
    (905, 42, ' 10 ', 'OPGRA', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                var aula = Aula();
                aula.AulaRef = "1|1|42|X|A|PRESENCIAL";
                var repo = new AgScheduleRepository(CrearConexion);

                // Act
                var result = await repo.EnsureAulaConAsignaturasAsync(aula, CancellationToken.None);

                // Assert
                result.IsSuccess.Should().BeTrue(result.IsFailure ? result.Error : string.Empty);
                var asociadas = db.Query<int>(
                    "SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id ORDER BY id_asignatura;",
                    new { Id = result.Value }).ToList();
                asociadas.Should().BeEquivalentTo(new[] { 905 });
            }
        }

        [Fact]
        public async Task EnsureAulaConAsignaturasAsync_WhenAulaAlreadyExists_ShouldUpdateDimensionsWithoutReseedingRelationsOrFailingOnEmptyCatalog()
        {
            // Arrange (Fase 2771): en aulas ya existentes, EnsureAulaConAsignaturasAsync solo actualiza dimensiones;
            // no re-siembra materias quitadas manualmente ni falla si el semestre carece de candidatas en catálogo.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute(@"
INSERT INTO asignaturas VALUES
    (56, 42, 'X', 'OPGRA', ''),
    (57, 42, 'X', 'ELECT', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                var repo = new AgScheduleRepository(CrearConexion);
                var aulaInicial = Aula();
                aulaInicial.AulaRef = "1|1|42|X|A|PRESENCIAL";
                aulaInicial.Jornada = "MANANA";
                aulaInicial.HorasDia = 4;
                aulaInicial.DiasVentana = "MAR-VIE";

                var creada = await repo.EnsureAulaConAsignaturasAsync(aulaInicial, CancellationToken.None);
                creada.IsSuccess.Should().BeTrue(creada.IsFailure ? creada.Error : string.Empty);

                // Usuario elimina manualmente la asignatura 57 del aula existente y luego cambia dimensiones
                db.Execute("DELETE FROM ag_aula_asignatura WHERE id_aula = @Id AND id_asignatura = 57;", new { Id = creada.Value });
                var aulaEditada = Aula();
                aulaEditada.AulaRef = aulaInicial.AulaRef;
                aulaEditada.Jornada = "NOCHE";
                aulaEditada.HorasDia = 4;
                aulaEditada.DiasVentana = "LUN-VIE";

                // Act 1: actualización de dimensiones en aula existente no debe re-sembrar 57
                var actualizada = await repo.EnsureAulaConAsignaturasAsync(aulaEditada, CancellationToken.None);

                // Assert 1
                actualizada.IsSuccess.Should().BeTrue(actualizada.IsFailure ? actualizada.Error : string.Empty);
                actualizada.Value.Should().Be(creada.Value);
                db.Query<int>("SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id ORDER BY id_asignatura;", new { Id = creada.Value })
                    .Should().BeEquivalentTo(new[] { 56 });
                db.ExecuteScalar<string>("SELECT jornada FROM ag_aula WHERE id = @Id;", new { Id = creada.Value })
                    .Should().Be("NOCHE");

                // Act 2: vaciar el catálogo de asignaturas y volver a actualizar dimensiones en aula existente
                db.Execute("DELETE FROM asignaturas;");
                var aulaSinCatalogo = Aula();
                aulaSinCatalogo.AulaRef = aulaInicial.AulaRef;
                aulaSinCatalogo.Jornada = "TARDE";
                aulaSinCatalogo.HorasDia = 4;
                aulaSinCatalogo.DiasVentana = "MAR-VIE";
                var actualizadaSinCatalogo = await repo.EnsureAulaConAsignaturasAsync(aulaSinCatalogo, CancellationToken.None);

                // Assert 2: sigue actualizando dimensiones sin fallar ni borrar relaciones
                actualizadaSinCatalogo.IsSuccess.Should().BeTrue(actualizadaSinCatalogo.IsFailure ? actualizadaSinCatalogo.Error : string.Empty);
                db.ExecuteScalar<string>("SELECT jornada FROM ag_aula WHERE id = @Id;", new { Id = creada.Value })
                    .Should().Be("TARDE");
            }
        }

        [Fact]
        public async Task SaveIndividuoAsync_WhenGeneHasExcludedCupro_ShouldReturnFailureAndNotPersist()
        {
            // Arrange (Fase 2769): impedir persistencia de genes con asignatura excluida (CUPRO).
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute("INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                var repo = new AgScheduleRepository(CrearConexion);
                var individuo = new AgIndividuo
                {
                    IdCorrida = 1,
                    Generacion = 1,
                    Subunidad = "VALLE",
                    Genes = new List<AgGen>
                    {
                        new AgGen { IdAsignatura = 847, IdPrograma = 42, IdSede = 1, Semestre = "X", Grupo = "A", Subunidad = "VALLE" }
                    }
                };

                // Act
                var result = await repo.SaveIndividuoAsync(individuo, CancellationToken.None);

                // Assert
                result.IsFailure.Should().BeTrue();
                result.Error.Should().Contain("CUPRO");
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_individuo;").Should().Be(0);
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_gen;").Should().Be(0);
            }
        }

        [Fact]
        public void ConstruirManifiesto_WhenCuproExcludedFromContexto_ShouldProduceZeroHoursAndExcludeCupro()
        {
            // Arrange (Fases 2763 y 2769): el manifiesto solo debe incluir relaciones elegibles (OPGRA),
            // nunca la asignatura excluida (CUPRO), y sus horas en el manifiesto deben ser cero.
            var contexto = new AgContexto
            {
                Subunidad = "VALLE",
                Aulas = new List<AgAula>
                {
                    new AgAula
                    {
                        Id = 10,
                        IdPeriodo = 1,
                        IdSede = 1,
                        IdPrograma = 42,
                        Semestre = "X",
                        Grupo = "A",
                        ModalidadVinculacion = "Presencial",
                        Estado = AgEstadoAula.Disponible,
                        Subunidad = "VALLE"
                    }
                },
                Asignaturas = new List<Asignatura>
                {
                    new Asignatura { Id = 56, IdPrograma = 42, Semestre = "X", Abreviatura = "OPGRA", IntHoraria = 48, Subunidad = "VALLE" }
                },
                AulaAsignaturas = new List<AgAulaAsignatura>
                {
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 56, Requerida = 1, HorasObjetivo = 48, Subunidad = "VALLE" }
                }
            };
            contexto.RegistrarAsignaturaExcluidaAula(10, "CUPRO");

            var sut = new AgConstructorManifiestoCobertura();

            // Act
            var result = sut.Construir(contexto, new[] { 10 }, 1, "VALLE", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30));

            // Assert
            result.IsSuccess.Should().BeTrue(result.IsFailure ? result.Error : string.Empty);
            result.Value.Relaciones.Should().HaveCount(1);
            result.Value.Relaciones.Should().NotContain(r => r.Clave.IdAsignatura == 847);
            result.Value.Relaciones.Where(r => r.Clave.IdAsignatura == 847).Sum(r => r.HorasEfectivas).Should().Be(0);
            contexto.AsignaturasExcluidasAbandonadas(new[] { 10 }).Should().Be("CUPRO");
        }

        [Fact]
        public void OcupacionesStaging_WhenCuproSessionIsApproved_ShouldRemainCountedAsOccupancy()
        {
            // Arrange (Fases 2764 y 2769): las sesiones de staging de un aula aprobada (estado=4) con CUPRO
            // deben conservarse y contarse como ocupación externa del docente.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute(@"
INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');
INSERT INTO ag_aula (id, idsede, idperiodo, idprograma, codigo, nombre, estado, semestre, grupo, subunidad, aula_ref)
VALUES (100, 1, 1, 42, 'A-100', 'APT X A', 4, 'X', 'A', 'VALLE', '1|1|42|X|A|PRESENCIAL');
INSERT INTO ag_vinculaciones (id, id_corrida, id_individuo, idtercero, idprograma, idsede, idasignatura, idperiodo, semestre, grupo, subunidad)
VALUES (500, 1, 1, 77, 42, 1, 847, 1, 'X', 'A', 'VALLE');
INSERT INTO ag_sesiones (idvinculacion, idtercero, id_aula, fechasesion, horariosesion, horas, subunidad)
VALUES (500, 77, 100, '2026-03-10', '08:00 - 12:00', 4.0, 'VALLE');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                // Act (Fases 2764 y 2775): ejercer directamente la constante productiva de AgFormGeneradorHorarios
                AgFormGeneradorHorarios.SqlOcupacionStaging.Should().NotContain("ag_asignaturas_excluidas");
                var filas = db.Query(AgFormGeneradorHorarios.SqlOcupacionStaging, new { fi = "2026-03-01", ff = "2026-03-31" }).ToList();

                var ocupacionesStaging = new List<(int IdTercero, DateTime Fecha, FranjaHoraria Franja)>();
                foreach (var s in filas)
                {
                    // Fase 2790: tipar explícitamente el resultado evita el enlace dinámico de Dapper en `.Should()`.
                    Result<FranjaHoraria> frRes = HorarioSesionParser.TryParse(s.HorarioSesion?.ToString());
                    frRes.IsSuccess.Should().BeTrue();
                    ocupacionesStaging.Add((Convert.ToInt32(s.IdTercero), DateTime.Parse(s.FechaSesion.ToString()), frRes.Value));
                }

                var contexto = new AgContexto();
                contexto.CargarOcupacionesIdentificadas(
                    Array.Empty<(long IdSesion, int IdTercero, DateTime Fecha, FranjaHoraria Franja)>(),
                    ocupacionesStaging);

                // Assert
                filas.Should().HaveCount(1);
                contexto.TerceroOcupado(77, new DateTime(2026, 3, 10), new FranjaHoraria(TimeSpan.FromHours(8), TimeSpan.FromHours(12)))
                    .Should().BeTrue();
            }
        }

        [Fact]
        public async Task PromoverAProduccionAsync_WhenPriorRunContainsCupro_ShouldReturnFailure()
        {
            // Arrange (Fase 2769): una corrida previa con CUPRO en genes o staging debe rechazarse al promover.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute("INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');");
                new MigrationV88_ExcluirAsignaturasAg().Up(db);

                var mockRepo = new Mock<IAgScheduleRepository>();
                var mockSalvedad = new Mock<IAgSalvedadRepository>();
                var mockSync = new Mock<ITerceroAsignaturaSyncService>();

                mockRepo.Setup(r => r.GetCorridaByIdAsync(1, It.IsAny<CancellationToken>()))
                    .ReturnsAsync(Result.Success(new AgCorrida { Id = 1, Estado = AgEstadoCorrida.Aprobada, IdAula = 0, Subunidad = "VALLE" }));
                mockRepo.Setup(r => r.GetIndividuoByIdAsync(10, It.IsAny<CancellationToken>()))
                    .ReturnsAsync(Result.Success(new AgIndividuo
                    {
                        Id = 10,
                        IdCorrida = 1,
                        HardViolations = 0,
                        Subunidad = "VALLE",
                        Genes = new List<AgGen> { new AgGen { Id = 1, IdAsignatura = 847, IdTercero = 77, EsVacante = 0 } }
                    }));
                mockRepo.Setup(r => r.GetVinculacionesStagingAsync(1, It.IsAny<CancellationToken>()))
                    .ReturnsAsync(Result.Success<IReadOnlyCollection<AgVinculacion>>(new[]
                    {
                        new AgVinculacion { Id = 1, IdCorrida = 1, IdAsignatura = 847, IdTercero = 77, Subunidad = "VALLE" }
                    }));
                mockRepo.Setup(r => r.GetSesionesStagingAsync(1, It.IsAny<CancellationToken>()))
                    .ReturnsAsync(Result.Success<IReadOnlyCollection<AgSesion>>(Array.Empty<AgSesion>()));

                var sut = new AgPromotorVinculaciones(() => CrearConexion(), mockRepo.Object, mockSalvedad.Object, mockSync.Object);

                // Act
                var result = await sut.PromoverAProduccionAsync(1, 10, "tester", CancellationToken.None);

                // Assert
                result.IsFailure.Should().BeTrue();
                result.Error.Should().Contain("CUPRO");
            }
        }

        [Fact]
        public void MigrationV88_WhenTablesMissingOrConnectionClosed_ShouldThrowForRetryAndSucceedOnceCatalogExists()
        {
            // Arrange (Fases 2765 y 2778): V88 es IMigrationTolerante (Aditiva = true); lanza InvalidOperationException
            // cuando faltan tablas base o la conexión está cerrada para no sellar v88, y crea vista + siembra al reintentar.
            var migracion = new MigrationV88_ExcluirAsignaturasAg();
            migracion.Aditiva.Should().BeTrue();

            using (var dbSinCatalogo = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                dbSinCatalogo.Open();
                Action ejecutarSinTablas = () => migracion.Up(dbSinCatalogo);
                ejecutarSinTablas.Should().Throw<InvalidOperationException>()
                    .WithMessage("*ausente*");
                AgScheduleRepository.TieneVistaExclusiones(dbSinCatalogo).Should().BeFalse();

                // Reintento una vez disponible el catálogo base: crea tabla, vista y siembra CUPRO
                dbSinCatalogo.Execute(@"
CREATE TABLE programas (id INTEGER PRIMARY KEY, abreviatura TEXT);
CREATE TABLE asignaturas (id INTEGER PRIMARY KEY, idprograma INTEGER, semestre TEXT, abreviatura TEXT, subunidad TEXT);
INSERT INTO programas VALUES (42, 'APT-53');
INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');");
                Action reintento = () => migracion.Up(dbSinCatalogo);
                reintento.Should().NotThrow();
                AgScheduleRepository.TieneVistaExclusiones(dbSinCatalogo).Should().BeTrue();
                dbSinCatalogo.Query<int>("SELECT id FROM ag_asignaturas_excluidas;").Should().Equal(847);
            }

            using (var dbCerrada = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                Action ejecutarCerrada = () => migracion.Up(dbCerrada);
                ejecutarCerrada.Should().Throw<InvalidOperationException>()
                    .WithMessage("*Esquema indeterminado*");
            }
        }

        [Fact]
        public void MigrationV88_WhenExecutedTwice_ShouldKeepSingleRowPerKeyAndVistaAvailable()
        {
            // Arrange (Fase 2781): doble ejecución Up(); Up() (ruta RepairBaseSchemaIfNeeded) debe ser idempotente.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquema(db);
                db.Execute("INSERT INTO asignaturas VALUES (847, 42, 'X', 'CUPRO', '');");

                var migracion = new MigrationV88_ExcluirAsignaturasAg();

                // Act
                migracion.Up(db);
                migracion.Up(db);

                // Assert
                AgScheduleRepository.TieneVistaExclusiones(db).Should().BeTrue();
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_exclusion_asignatura;").Should().Be(1);
                db.Query<int>("SELECT id FROM ag_asignaturas_excluidas;").Should().Equal(847);
            }
        }

        [Fact]
        public async Task CrearAula_WhenVistaAusente_ShouldStillExcludeCuproUsingBaseTables()
        {
            // Arrange (Fases 2783 y 2785): cuando falta la vista ag_asignaturas_excluidas pero existe
            // ag_exclusion_asignatura, creación individual/upsert y validación deben seguir excluyendo CUPRO.
            using (var db = CrearConexion())
            {
                db.Open();
                PrepararEsquemaSinVista(db);
                db.Execute(@"
INSERT INTO asignaturas VALUES
    (847, 42, 'X', 'CUPRO', ''),
    (56, 42, 'X', 'OPGRA', '');
INSERT INTO ag_exclusion_asignatura (programa, semestre, abreviatura) VALUES ('APT-53', 'X', 'CUPRO');");

                AgScheduleRepository.TieneVistaExclusiones(db).Should().BeFalse();
                AgScheduleRepository.TieneTablaExclusiones(db).Should().BeTrue();

                var repo = new AgScheduleRepository(CrearConexion);

                // Act 1: InsertAulaConAsignaturasAsync sobre tablas base
                var creada = await repo.InsertAulaConAsignaturasAsync(Aula(), CancellationToken.None);

                // Assert 1
                creada.IsSuccess.Should().BeTrue(creada.IsFailure ? creada.Error : string.Empty);
                db.Query<int>("SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id;", new { Id = creada.Value })
                    .Should().Equal(56);

                // Act 2: EnsureAulaConAsignaturasAsync sobre tablas base
                var aulaRef = Aula();
                aulaRef.AulaRef = "1|1|42|X|B|PRESENCIAL";
                aulaRef.Grupo = "B";
                var asegurada = await repo.EnsureAulaConAsignaturasAsync(aulaRef, CancellationToken.None);

                // Assert 2
                asegurada.IsSuccess.Should().BeTrue(asegurada.IsFailure ? asegurada.Error : string.Empty);
                db.Query<int>("SELECT id_asignatura FROM ag_aula_asignatura WHERE id_aula = @Id;", new { Id = asegurada.Value })
                    .Should().Equal(56);

                // Act 3: ValidarAsignaturasProgramablesAsync (vía InsertAulaAsignaturasAsync y SaveIndividuoAsync) sin vista
                var rechazoRel = await repo.InsertAulaAsignaturasAsync(creada.Value, new[] { 847 }, CancellationToken.None);
                rechazoRel.IsFailure.Should().BeTrue();
                rechazoRel.Error.Should().Contain("CUPRO");

                var rechazoInd = await repo.SaveIndividuoAsync(new AgIndividuo
                {
                    IdCorrida = 1,
                    Generacion = 1,
                    Subunidad = "VALLE",
                    Genes = new List<AgGen>
                    {
                        new AgGen { IdAsignatura = 847, IdPrograma = 42, IdSede = 1, Semestre = "X", Grupo = "A", Subunidad = "VALLE" }
                    }
                }, CancellationToken.None);
                rechazoInd.IsFailure.Should().BeTrue();
                rechazoInd.Error.Should().Contain("CUPRO");
            }
        }

        [Fact]
        public void TieneVistaExclusiones_WhenVaultReplacedOnSamePathWithoutVista_ShouldInvalidateCacheAndReturnFalse()
        {
            // Arrange (Fase 2787): el caché positivo incluye PRAGMA schema_version para invalidarse si se restaura
            // un vault sin vista V88 en la misma ruta (DataSource).
            string ruta = Path.Combine(Path.GetTempPath(), "V88CacheReplace_" + Guid.NewGuid().ToString("N") + ".sqlite");
            try
            {
                using (var db1 = new SQLiteConnection($"Data Source={ruta};Pooling=False;Version=3;"))
                {
                    db1.Open();
                    PrepararEsquema(db1);
                    AgScheduleRepository.TieneVistaExclusiones(db1).Should().BeTrue();
                }

                // Reemplazar el archivo en la misma ruta con un vault nuevo sin V88 (schema_version distinto)
                File.Delete(ruta);
                SQLiteConnection.CreateFile(ruta);
                using (var db2 = new SQLiteConnection($"Data Source={ruta};Pooling=False;Version=3;"))
                {
                    db2.Open();
                    db2.Execute("CREATE TABLE programas (id INTEGER PRIMARY KEY, abreviatura TEXT);");

                    // Act & Assert: no debe devolver true obsoleto ni lanzar
                    AgScheduleRepository.TieneVistaExclusiones(db2).Should().BeFalse();
                    AgScheduleRepository.ResolverModoExclusion(db2).Should().Be(AgModoExclusion.SinExclusion);
                }
            }
            finally
            {
                try { if (File.Exists(ruta)) File.Delete(ruta); } catch { }
            }
        }

        [Fact]
        public void TieneTablaExclusiones_WhenProgramasLacksAbreviaturaColumn_ShouldReturnFalseWithoutSqlError()
        {
            // Arrange (Fase 2788): si programas carece de la columna abreviatura, TieneTablaExclusiones debe devolver false
            // y ResolverModoExclusion caer a SinExclusion sin producir 'no such column: p.abreviatura'.
            using (var db = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                db.Open();
                db.Execute(@"
CREATE TABLE programas (id INTEGER PRIMARY KEY, nombreprograma TEXT);
CREATE TABLE asignaturas (id INTEGER PRIMARY KEY, idprograma INTEGER, semestre TEXT, abreviatura TEXT, subunidad TEXT);
CREATE TABLE ag_exclusion_asignatura (programa TEXT NOT NULL, semestre TEXT NOT NULL, abreviatura TEXT NOT NULL, PRIMARY KEY (programa, semestre, abreviatura));");

                // Act & Assert
                AgScheduleRepository.TieneTablaExclusiones(db).Should().BeFalse();
                AgScheduleRepository.ResolverModoExclusion(db).Should().Be(AgModoExclusion.SinExclusion);
                AgScheduleRepository.ConstruirFiltroNoExcluidaPorTabla(AgModoExclusion.SinExclusion, "a").Should().BeEmpty();
            }
        }

        [Fact]
        public void MigrationV88_WhenProgramaAbreviaturaIsNullOrEmpty_ShouldCreateViewWithoutThrowingOrSeedingGarbage()
        {
            // Arrange (Fases 2772 y 2776): programas con abreviatura NULL o vacía no deben romper la siembra ni insertar
            // claves basura; la vista ag_asignaturas_excluidas debe quedar creada y sin filas sembradas hardcodeadas.
            using (var db = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                db.Open();
                db.Execute(@"
CREATE TABLE programas (id INTEGER PRIMARY KEY, abreviatura TEXT);
CREATE TABLE asignaturas (id INTEGER PRIMARY KEY, idprograma INTEGER, semestre TEXT, abreviatura TEXT, subunidad TEXT);
INSERT INTO programas VALUES (1, NULL), (2, '   ');
INSERT INTO asignaturas VALUES (847, 1, 'X', 'CUPRO', ''), (848, 2, '10', 'CUPRO', '');");

                var migracion = new MigrationV88_ExcluirAsignaturasAg();

                // Act
                Action ejecutar = () => migracion.Up(db);

                // Assert
                ejecutar.Should().NotThrow();
                AgScheduleRepository.TieneVistaExclusiones(db).Should().BeTrue();
                db.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_exclusion_asignatura;").Should().Be(0);
                db.Query<int>("SELECT id FROM ag_asignaturas_excluidas;").Should().BeEmpty();
            }
        }

        [Fact]
        public void CrearAleatorio_WhenAulaMarkedInAulasSinAsignaturasElegibles_ShouldGenerateZeroGenesForThatAula()
        {
            // Arrange (Fase 2768): sin manifiesto, un aula marcada sin asignaturas elegibles no debe expandir todo el semestre.
            var contexto = new AgContexto
            {
                IdPeriodo = 1,
                IdPrograma = 42,
                IdSede = 1,
                Subunidad = "VALLE",
                Aulas = new List<AgAula>
                {
                    new AgAula
                    {
                        Id = 10,
                        IdPeriodo = 1,
                        IdSede = 1,
                        IdPrograma = 42,
                        Semestre = "X",
                        Grupo = "A",
                        Estado = AgEstadoAula.Disponible,
                        AulaRef = "1|1|42|X|A|PRESENCIAL",
                        Subunidad = "VALLE",
                        Jornada = "MANANA",
                        HorasDia = 4,
                        DiasVentana = "MAR-VIE"
                    }
                },
                Asignaturas = new List<Asignatura>
                {
                    new Asignatura { Id = 56, IdPrograma = 42, Semestre = "X", Abreviatura = "OPGRA", IntHoraria = 48, Subunidad = "VALLE" }
                },
                Programas = new List<Programa>
                {
                    new Programa { Id = 42, Abreviatura = "APT-53", Modalidad = "PREGRADO" }
                },
                AulaAsignaturas = new List<AgAulaAsignatura>()
            };
            contexto.AulasSinAsignaturasElegibles.Add(10);
            contexto.ConstruirIndices();

            var fabrica = new AgFabricaIndividuos(seed: 123);

            // Act
            var individuo = fabrica.CrearAleatorio(contexto, idCorrida: 99);

            // Assert
            individuo.Genes.Should().BeEmpty();
        }

        private static AgAula Aula() => new AgAula
        {
            IdPeriodo = 1,
            IdSede = 1,
            IdPrograma = 42,
            Semestre = "X",
            Nombre = "APT X A",
            Codigo = "APT-X-A",
            Grupo = "A",
            ModalidadVinculacion = "Presencial",
            Estado = AgEstadoAula.Disponible,
            Subunidad = "VALLE"
        };

        private static void PrepararEsquema(SQLiteConnection db)
        {
            PrepararEsquemaSinVista(db);
            new MigrationV88_ExcluirAsignaturasAg().Up(db);
        }

        private static void PrepararEsquemaSinVista(SQLiteConnection db)
        {
            db.Execute(@"
CREATE TABLE programas (id INTEGER PRIMARY KEY, abreviatura TEXT);
CREATE TABLE asignaturas (id INTEGER PRIMARY KEY, idprograma INTEGER, semestre TEXT, abreviatura TEXT, subunidad TEXT);
CREATE TABLE ag_arbol_nodo (id INTEGER PRIMARY KEY);
CREATE TABLE permisos (perfil TEXT, opcionespermitidas TEXT);
CREATE TABLE IF NOT EXISTS ag_exclusion_asignatura (
    programa TEXT NOT NULL,
    semestre TEXT NOT NULL,
    abreviatura TEXT NOT NULL,
    PRIMARY KEY (programa, semestre, abreviatura)
);
INSERT INTO programas VALUES (42, 'APT-53'), (17, 'APT-52');");
            new MigrationV49_AddAgHorariosTables().Up(db, null);
            new MigrationV55_AddAgGenPatronSemanal().Up(db, null);
            new MigrationV62_AddAgAulaVentanasYBloquesSemilla().Up(db, null);
            new MigrationV80_AddOrigenPatronAgAulaAsignatura().Up(db, null);
            new MigrationV81_AddAgGenFechasGen().Up(db, null);
            new MigrationV87_IdentidadAulaRef().Up(db, null);
        }
    }
}
