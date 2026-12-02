using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ConversorPDF.XLL.Academic.Application.DTOs;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Migrations;
using ConversorPDF.XLL.Academic.UI.Forms;
using ConversorPDF.XLL.Core.Sync;
using Dapper;
using FluentAssertions;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ConversorPDF.Tests.Academic.UI.Forms
{
    [TestClass]
    public class AgFormGeneradorHorariosDimensionesTests
    {
        private sealed class STATestMethodAttribute : TestMethodAttribute
        {
            public override TestResult[] Execute(ITestMethod testMethod)
            {
                if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
                {
                    return base.Execute(testMethod);
                }

                TestResult[] results = null;
                var thread = new Thread(() =>
                {
                    results = base.Execute(testMethod);
                });
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                thread.Join();
                return results;
            }
        }

        private string _dbPath;
        private string _connectionString;
        private string _subunidadPrevia;

        [TestInitialize]
        public void Setup()
        {
            _subunidadPrevia = SyncContext.ActiveSubunidad;
            _dbPath = Path.Combine(Path.GetTempPath(), "AgFormDimTest_" + Guid.NewGuid().ToString("N") + ".sqlite");
            SQLiteConnection.CreateFile(_dbPath);
            _connectionString = $"Data Source={_dbPath};Version=3;";

            using (var conn = new SQLiteConnection(_connectionString))
            {
                conn.Open();
                conn.Execute(@"
CREATE TABLE programas (
    id INTEGER PRIMARY KEY,
    abreviatura TEXT NOT NULL DEFAULT ''
);
CREATE TABLE asignaturas (
    id INTEGER PRIMARY KEY,
    idprograma INTEGER NOT NULL,
    semestre TEXT NOT NULL DEFAULT '',
    abreviatura TEXT NOT NULL DEFAULT '',
    subunidad TEXT NOT NULL DEFAULT ''
);
CREATE TABLE ag_aula_asignatura (
    id_aula INTEGER NOT NULL,
    id_asignatura INTEGER NOT NULL,
    exclusivo INTEGER NOT NULL DEFAULT 0,
    prioridad INTEGER NOT NULL DEFAULT 0,
    horas_objetivo REAL NOT NULL DEFAULT 0.0,
    orden_curricular INTEGER NOT NULL DEFAULT 0,
    requerida INTEGER NOT NULL DEFAULT 1,
    dias_patron TEXT NOT NULL DEFAULT '',
    subunidad TEXT NOT NULL DEFAULT '',
    origen_patron TEXT NOT NULL DEFAULT 'AUTOMATICO',
    PRIMARY KEY (id_aula, id_asignatura)
);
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
);
INSERT INTO programas (id, abreviatura) VALUES (1, 'APT-53');
INSERT INTO asignaturas (id, idprograma, semestre, abreviatura, subunidad) VALUES (101, 1, 'IV', 'GEPUB', '');");
                new MigrationV87_IdentidadAulaRef().Up(conn, null);
                new MigrationV88_ExcluirAsignaturasAg().Up(conn, null);
            }
        }

        [TestCleanup]
        public void Cleanup()
        {
            SetActiveSubunidad(_subunidadPrevia);
            try
            {
                if (!string.IsNullOrEmpty(_dbPath) && File.Exists(_dbPath))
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

        [STATestMethod]
        public async Task ProcesarClickDimensionNivel6_WhenAulaNoExiste_ShouldMaterializarAulaConSubunidadDelNodoSinDimError()
        {
            // Arrange: subunidad ambiental diferente de la subunidad propia de la sede del nodo
            SetActiveSubunidad("AMBIENTAL_DISTINTA");

            using (var form = new AgFormGeneradorHorarios(CreateConnection))
            {
                var handle = form.Handle;
                SetPrivateField(form, "_sedes", new List<Sede>
                {
                    new Sede { Id = 22, Ciudad = "Tunja", Subunidad = "BOYACA" }
                });

                var tree = GetPrivateField<TreeView>(form, "treeContextoAcademico");
                var n1 = new TreeNode("2026-2") { Tag = new AgNodoArbolKey(1, 7, "2026-2", "2026-2") };
                var n2 = new TreeNode("Tunja") { Tag = new AgNodoArbolKey(2, 22, "Tunja", "Tunja") };
                var n3 = new TreeNode("APT") { Tag = new AgNodoArbolKey(3, 1, "APT", "APT") };
                var n4 = new TreeNode("Semestre IV") { Tag = new AgNodoArbolKey(4, 0, "IV", "IV") };
                var n5 = new TreeNode("Grupo C") { Tag = new AgNodoArbolKey(5, 0, "C", "C") };
                var key6 = new AgNodoArbolKey(6, 0, "Presencial", "Presencial")
                {
                    Jornada = "MANANA",
                    HorasDia = 4,
                    DiasVentana = "MAR-VIE"
                };
                var n6 = new TreeNode("Presencial") { Tag = key6, Checked = true };

                n5.Nodes.Add(n6);
                n4.Nodes.Add(n5);
                n3.Nodes.Add(n4);
                n2.Nodes.Add(n3);
                n1.Nodes.Add(n2);
                tree.Nodes.Add(n1);

                var cols = InvokePrivateMethod<AgFormGeneradorHorarios.AgColumnasNivel6>(form, "CalcularColumnasNivel6", new object[] { null });

                // Act: clic en Jornada=NOCHE, luego flush único determinista
                InvokePrivateMethod(form, "ProcesarClickDimensionNivel6", new object[] { n6, key6, cols.DxNoche + 2 });
                var timer = GetPrivateField<System.Windows.Forms.Timer>(form, "_timerSyncDimensiones");
                timer.Stop();

                var flushRes = await form.FlushDimensionesPendientesAsync(CancellationToken.None);

                // Assert
                flushRes.IsSuccess.Should().BeTrue();
                flushRes.Value.Should().NotBeNull();
                flushRes.Value.Value.Should().NotBe(AgEstadoSyncDimensiones.NoPersistida);

                string expectedRef = AgAulaFactory.ConstruirAulaRef(7, 22, 1, "IV", "C", "Presencial");
                using (var conn = CreateConnection())
                {
                    conn.Open();
                    var fila = conn.QuerySingle<(string AulaRef, string Subunidad, string Jornada, int HorasDia, string DiasVentana)>(
                        "SELECT aula_ref, subunidad, jornada, horas_dia, dias_ventana FROM ag_aula WHERE aula_ref = @Ref;",
                        new { Ref = expectedRef });

                    fila.Should().BeEquivalentTo((expectedRef, "BOYACA", "NOCHE", 4, "MAR-VIE"));
                }

                var txtLog = GetPrivateField<TextBox>(form, "txtLogAG");
                txtLog.Text.Should().NotContain("[DIM ERROR]");

                // Segunda invocación de flush es no-op (pendiente limpio)
                var segundoFlush = await form.FlushDimensionesPendientesAsync(CancellationToken.None);
                segundoFlush.IsSuccess.Should().BeTrue();
                segundoFlush.Value.Should().BeNull();
            }
        }

        [STATestMethod]
        public async Task FlushDimensionesPendientesAsync_WhenAulaExistsAndSemesterHasNoCatalogSubjects_ShouldUpdateDimensionsWithoutFailing()
        {
            // Arrange (Fase 2771): aula ya persistida cuyo semestre no tiene asignaturas en catálogo;
            // el flush debe actualizar sus dimensiones sin fallar ni re-sembrar ag_aula_asignatura.
            string expectedRef = AgAulaFactory.ConstruirAulaRef(7, 22, 1, "X", "C", "Presencial");
            using (var conn = CreateConnection())
            {
                conn.Open();
                conn.Execute(@"
INSERT INTO ag_aula (idsede, idperiodo, idprograma, codigo, nombre, estado, semestre, grupo, modalidadVinculacion, aula_ref, subunidad, jornada, horas_dia, dias_ventana)
VALUES (22, 7, 1, @Ref, @Ref, 4, 'X', 'C', 'Presencial', @Ref, 'BOYACA', 'MANANA', 4, 'MAR-VIE');",
                    new { Ref = expectedRef });
            }

            SetActiveSubunidad("BOYACA");

            using (var form = new AgFormGeneradorHorarios(CreateConnection))
            {
                var handle = form.Handle;
                SetPrivateField(form, "_sedes", new List<Sede>
                {
                    new Sede { Id = 22, Ciudad = "Tunja", Subunidad = "BOYACA" }
                });

                var tree = GetPrivateField<TreeView>(form, "treeContextoAcademico");
                var n1 = new TreeNode("2026-2") { Tag = new AgNodoArbolKey(1, 7, "2026-2", "2026-2") };
                var n2 = new TreeNode("Tunja") { Tag = new AgNodoArbolKey(2, 22, "Tunja", "Tunja") };
                var n3 = new TreeNode("APT") { Tag = new AgNodoArbolKey(3, 1, "APT", "APT") };
                var n4 = new TreeNode("Semestre X") { Tag = new AgNodoArbolKey(4, 0, "X", "X") };
                var n5 = new TreeNode("Grupo C") { Tag = new AgNodoArbolKey(5, 0, "C", "C") };
                var key6 = new AgNodoArbolKey(6, 0, "Presencial", "Presencial")
                {
                    Jornada = "MANANA",
                    HorasDia = 4,
                    DiasVentana = "MAR-VIE"
                };
                var n6 = new TreeNode("Presencial") { Tag = key6, Checked = true };

                n5.Nodes.Add(n6);
                n4.Nodes.Add(n5);
                n3.Nodes.Add(n4);
                n2.Nodes.Add(n3);
                n1.Nodes.Add(n2);
                tree.Nodes.Add(n1);

                var cols = InvokePrivateMethod<AgFormGeneradorHorarios.AgColumnasNivel6>(form, "CalcularColumnasNivel6", new object[] { null });

                // Act: clic en Jornada=NOCHE en aula ya existente (semestre X sin materias en catálogo)
                InvokePrivateMethod(form, "ProcesarClickDimensionNivel6", new object[] { n6, key6, cols.DxNoche + 2 });
                GetPrivateField<System.Windows.Forms.Timer>(form, "_timerSyncDimensiones").Stop();

                var flushRes = await form.FlushDimensionesPendientesAsync(CancellationToken.None);

                // Assert
                flushRes.IsSuccess.Should().BeTrue(flushRes.IsFailure ? flushRes.Error : string.Empty);
                using (var conn = CreateConnection())
                {
                    conn.Open();
                    conn.ExecuteScalar<string>("SELECT jornada FROM ag_aula WHERE aula_ref = @Ref;", new { Ref = expectedRef })
                        .Should().Be("NOCHE");
                    conn.ExecuteScalar<int>("SELECT COUNT(*) FROM ag_aula_asignatura;").Should().Be(0);
                }
            }
        }

        [STATestMethod]
        public async Task FlushDimensionesPendientesAsync_WhenDbFails_ShouldClearPendingAndAvoidRetryDuplicate()
        {
            // Arrange: conexión sin tabla ag_aula para forzar fallo SQL real
            Func<IDbConnection> brokenFactory = () =>
            {
                var c = new SQLiteConnection("Data Source=:memory:;Version=3;");
                c.Open();
                return c;
            };

            using (var form = new AgFormGeneradorHorarios(brokenFactory))
            {
                var handle = form.Handle;
                SetPrivateField(form, "_sedes", new List<Sede>
                {
                    new Sede { Id = 1, Ciudad = "Bogota", Subunidad = "CENTRAL" }
                });

                var tree = GetPrivateField<TreeView>(form, "treeContextoAcademico");
                var n1 = new TreeNode("2026-2") { Tag = new AgNodoArbolKey(1, 1, "2026-2", "2026-2") };
                var n2 = new TreeNode("Bogota") { Tag = new AgNodoArbolKey(2, 1, "Bogota", "Bogota") };
                var n3 = new TreeNode("APT") { Tag = new AgNodoArbolKey(3, 1, "APT", "APT") };
                var n4 = new TreeNode("Semestre I") { Tag = new AgNodoArbolKey(4, 0, "I", "I") };
                var n5 = new TreeNode("Grupo A") { Tag = new AgNodoArbolKey(5, 0, "A", "A") };
                var key6 = new AgNodoArbolKey(6, 0, "Presencial", "Presencial")
                {
                    Jornada = "MANANA",
                    HorasDia = 4,
                    DiasVentana = "MAR-VIE"
                };
                var n6 = new TreeNode("Presencial") { Tag = key6, Checked = true };

                n5.Nodes.Add(n6);
                n4.Nodes.Add(n5);
                n3.Nodes.Add(n4);
                n2.Nodes.Add(n3);
                n1.Nodes.Add(n2);
                tree.Nodes.Add(n1);

                var cols = InvokePrivateMethod<AgFormGeneradorHorarios.AgColumnasNivel6>(form, "CalcularColumnasNivel6", new object[] { null });
                InvokePrivateMethod(form, "ProcesarClickDimensionNivel6", new object[] { n6, key6, cols.DxTarde + 2 });
                GetPrivateField<System.Windows.Forms.Timer>(form, "_timerSyncDimensiones").Stop();

                // Act
                var first = await form.FlushDimensionesPendientesAsync(CancellationToken.None);
                var second = await form.FlushDimensionesPendientesAsync(CancellationToken.None);

                // Assert: el primer flush reporta error técnico y limpia el pendiente; el segundo no reintenta ni duplica log
                first.IsFailure.Should().BeTrue();
                second.IsSuccess.Should().BeTrue();
                second.Value.Should().BeNull();

                var txtLog = GetPrivateField<TextBox>(form, "txtLogAG");
                int ocurrencias = txtLog.Text.Split(new[] { "[DIM ERROR]" }, StringSplitOptions.None).Length - 1;
                ocurrencias.Should().Be(1);
            }
        }

        private static void SetActiveSubunidad(string value)
        {
            var prop = typeof(SyncContext).GetProperty(nameof(SyncContext.ActiveSubunidad), BindingFlags.Public | BindingFlags.Static);
            prop.Should().NotBeNull();
            var setter = prop.GetSetMethod(nonPublic: true);
            setter.Should().NotBeNull();
            setter.Invoke(null, new object[] { value });
        }

        private static T GetPrivateField<T>(object target, string fieldName)
        {
            var field = target.GetType().GetField(fieldName, BindingFlags.Instance | BindingFlags.NonPublic);
            field.Should().NotBeNull($"el campo privado '{fieldName}' debe existir");
            return (T)field.GetValue(target);
        }

        private static void SetPrivateField(object target, string fieldName, object value)
        {
            var field = target.GetType().GetField(fieldName, BindingFlags.Instance | BindingFlags.NonPublic);
            field.Should().NotBeNull($"el campo privado '{fieldName}' debe existir");
            field.SetValue(target, value);
        }

        private static void InvokePrivateMethod(object target, string methodName, object[] args)
        {
            var method = target.GetType().GetMethod(methodName, BindingFlags.Instance | BindingFlags.NonPublic);
            method.Should().NotBeNull($"el método privado '{methodName}' debe existir");
            method.Invoke(target, args);
        }

        private static T InvokePrivateMethod<T>(object target, string methodName, object[] args)
        {
            var method = target.GetType().GetMethod(methodName, BindingFlags.Instance | BindingFlags.NonPublic);
            method.Should().NotBeNull($"el método privado '{methodName}' debe existir");
            return (T)method.Invoke(target, args);
        }
    }
}
