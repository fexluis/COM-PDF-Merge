using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.UI.Forms;
using FluentAssertions;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ConversorPDF.Tests.Academic.UI.Forms
{
    [TestClass]
    public class FormVerVinculacionesSolapesTests
    {
        private static readonly DateTime FechaBase = new DateTime(2026, 12, 5);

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

        private static SQLiteConnection CreateInMemoryDb()
        {
            var conn = new SQLiteConnection("Data Source=:memory:;Version=3;New=True;");
            conn.Open();
            return conn;
        }

        private static SesionListItem CrearSesion(
            int idSesion,
            string docente,
            string asignatura,
            int idAsignatura,
            string horario,
            string modalidad = "Presencial",
            string semestre = "I-A",
            int idAula = 0,
            string programa = "ADM",
            int idPrograma = 1,
            int idSede = 1)
        {
            return new SesionListItem
            {
                IdSesion = idSesion,
                IdPeriodo = 1,
                IdSede = idSede,
                IdPrograma = idPrograma,
                Subunidad = "VALLE",
                SedeCiudad = "CALI",
                ProgramaAbreviatura = programa,
                ProgramaTipo = "PROFESIONAL",
                Semestre = semestre,
                IdAsignatura = idAsignatura,
                AsignaturaNombre = asignatura,
                DocenteNombre = docente,
                DiaSemana = "SABADO",
                Horas = 4,
                FechaSesion = FechaBase,
                HorarioSesion = horario,
                Modalidad = modalidad,
                IdAula = idAula
            };
        }

        private static List<TreeNode> ObtenerNodosNivel3(TreeView tree)
        {
            return tree.Nodes.Cast<TreeNode>()
                .SelectMany(n1 => n1.Nodes.Cast<TreeNode>())
                .SelectMany(n2 => n2.Nodes.Cast<TreeNode>())
                .ToList();
        }

        private static List<TreeNode> ObtenerNodosNivel2(TreeView tree)
        {
            return tree.Nodes.Cast<TreeNode>()
                .SelectMany(n1 => n1.Nodes.Cast<TreeNode>())
                .ToList();
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSolapeExists_ShouldPaintThirdLevelRedAndTooltip()
        {
            // Arrange
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00"),
                    CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "10:00 A 14:00")
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().HaveCount(2);
                    nodosNivel2.Should().OnlyContain(n => n.ForeColor == Color.DarkRed && n.Text.Contains("⚠️ 1 solape"));

                    var nodosNivel3 = ObtenerNodosNivel3(form.TreeVinculaciones);
                    nodosNivel3.Should().HaveCount(2);

                    var nodoMat = nodosNivel3.Single(n => ((SesionListItem)n.Tag).IdSesion == 1);
                    nodoMat.ForeColor.Should().Be(Color.Firebrick);
                    nodoMat.BackColor.Should().Be(Color.FromArgb(255, 205, 210));
                    nodoMat.Text.Should().StartWith("⛔ ");
                    nodoMat.Text.Should().Contain("| ⛔ SOLAPE");
                    nodoMat.ToolTipText.Should().Contain("⛔ SOLAPE DE PROGRAMACIÓN");
                    nodoMat.ToolTipText.Should().Contain("Misma cohorte (semestre) — I-A | CALI | #1 | ADM");
                    nodoMat.ToolTipText.Should().Contain("Estadística I");
                    nodoMat.ToolTipText.Should().Contain("ANA GOMEZ");
                    nodoMat.ToolTipText.Should().Contain("10:00 A 14:00");
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenNoSolape_ShouldKeepDefaultColors()
        {
            // Arrange
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 10:00"),
                    CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "10:00 A 12:00")
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().OnlyContain(n => n.ForeColor == Color.DarkBlue && !n.Text.Contains("⚠️"));

                    var nodosNivel3 = ObtenerNodosNivel3(form.TreeVinculaciones);
                    nodosNivel3.Should().HaveCount(2);
                    nodosNivel3.Should().OnlyContain(n =>
                        n.ForeColor == SystemColors.ControlText
                        && n.BackColor == SystemColors.Window
                        && !n.Text.Contains("⛔")
                        && string.IsNullOrEmpty(n.ToolTipText));
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSessionIsPlataforma_ShouldRenderBlueAndNotRed()
        {
            // Arrange
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00", modalidad: "Plataforma", idAula: 12),
                    CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "08:00 A 12:00", modalidad: "Plataforma", idAula: 12)
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().OnlyContain(n => n.ForeColor == Color.DarkBlue && !n.Text.Contains("⚠️"));

                    var nodosNivel3 = ObtenerNodosNivel3(form.TreeVinculaciones);
                    nodosNivel3.Should().HaveCount(2);
                    nodosNivel3.Should().OnlyContain(n =>
                        n.ForeColor == Color.DarkBlue
                        && n.BackColor == Color.LightCyan
                        && n.Text.Contains("🌐 Plataforma")
                        && !n.Text.StartsWith("⛔")
                        && !n.Text.Contains("SOLAPE")
                        && string.IsNullOrEmpty(n.ToolTipText));
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenPlataformaOverlapsPresencial_ShouldNotAlertAnyNode()
        {
            // Arrange
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00", modalidad: "Plataforma", idAula: 12),
                    CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "08:00 A 12:00", modalidad: "Presencial", idAula: 12)
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().OnlyContain(n => n.ForeColor == Color.DarkBlue);

                    var nodosNivel3 = ObtenerNodosNivel3(form.TreeVinculaciones);
                    nodosNivel3.Should().NotContain(n => n.ForeColor == Color.Firebrick || n.ForeColor == Color.DarkRed);

                    var nodoPlataforma = nodosNivel3.Single(n => ((SesionListItem)n.Tag).IdSesion == 1);
                    nodoPlataforma.ForeColor.Should().Be(Color.DarkBlue);
                    nodoPlataforma.BackColor.Should().Be(Color.LightCyan);

                    var nodoPresencial = nodosNivel3.Single(n => ((SesionListItem)n.Tag).IdSesion == 2);
                    nodoPresencial.ForeColor.Should().Be(SystemColors.ControlText);
                    nodoPresencial.BackColor.Should().Be(SystemColors.Window);

                    form.ResumenTexto.Should().NotContain("⛔ Solapes");
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSolapeExists_ShouldReportSummaryInLblTotal()
        {
            // Arrange
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00"),
                    CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "09:00 A 11:00")
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    form.ResumenTexto.Should().Contain("⛔ Solapes: 2 sesiones");
                    form.ResumenTexto.Should().Contain("Vista: ASIGNATURAS");
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenTwoProgramsShareSubjectSemestreAndSede_ShouldCreateSeparateLevel2Nodes()
        {
            // Arrange (Fase 2687)
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 10:00", programa: "ADM", idPrograma: 1),
                    CrearSesion(2, "JUAN PEREZ", "Matemáticas I", 10, "10:00 A 12:00", programa: "ESP", idPrograma: 2)
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().HaveCount(2);
                    nodosNivel2.Should().Contain(n => n.Text.Contains("| ADM |") && ((SesionListItem)n.Tag).IdSesion == 1);
                    nodosNivel2.Should().Contain(n => n.Text.Contains("| ESP |") && ((SesionListItem)n.Tag).IdSesion == 2);
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSameIdProgramaAndIdSede_ShouldMergeLevel2AndDisambiguateSedeTooltip()
        {
            // Arrange (Fases 2691 y 2692)
            using (var conn = CreateInMemoryDb())
            {
                var items = new List<SesionListItem>
                {
                    CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00", programa: "ADM", idPrograma: 50, idSede: 17),
                    CrearSesion(2, "JUAN PEREZ", "Matemáticas I", 10, "14:00 A 16:00", programa: null, idPrograma: 50, idSede: 17),
                    CrearSesion(3, "ANA GOMEZ", "Estadística I", 20, "09:00 A 11:00", programa: "ADM", idPrograma: 50, idSede: 17)
                };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2Juan = form.TreeVinculaciones.Nodes.Cast<TreeNode>()
                        .Single(n => n.Text.Contains("JUAN PEREZ"))
                        .Nodes.Cast<TreeNode>()
                        .ToList();
                    nodosNivel2Juan.Should().HaveCount(1);
                    nodosNivel2Juan[0].Text.Should().Contain("| ADM |");

                    var nodoMat = ObtenerNodosNivel3(form.TreeVinculaciones).Single(n => ((SesionListItem)n.Tag).IdSesion == 1);
                    nodoMat.ToolTipText.Should().Contain("Misma cohorte (semestre) — I-A | CALI | #17 | ADM");
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSolapeExists_ShouldExpandOnlyAffectedBranchesAndOmitEmptyTooltipSegments()
        {
            // Arrange (Fases 2695 y 2696)
            using (var conn = CreateInMemoryDb())
            {
                var conSolapeA = CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 12:00", programa: null, idPrograma: 50, idSede: 30);
                conSolapeA.SedeCiudad = "";
                var conSolapeB = CrearSesion(2, "ANA GOMEZ", "Estadística I", 20, "09:00 A 11:00", programa: null, idPrograma: 50, idSede: 30);
                conSolapeB.SedeCiudad = "";
                var sinSolape = CrearSesion(3, "LUIS RUIZ", "Derecho I", 30, "14:00 A 16:00", programa: "ADM", idPrograma: 50, idSede: 30);

                var items = new List<SesionListItem> { conSolapeA, conSolapeB, sinSolape };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert (Fase 2696: ramas con solape expandidas; ramas limpias colapsadas)
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Single(n => ((SesionListItem)n.Tag).IdSesion == 1).IsExpanded.Should().BeTrue();
                    nodosNivel2.Single(n => ((SesionListItem)n.Tag).IdSesion == 2).IsExpanded.Should().BeTrue();
                    nodosNivel2.Single(n => ((SesionListItem)n.Tag).IdSesion == 3).IsExpanded.Should().BeFalse();

                    // Assert (Fase 2695: sin separadores colgantes cuando sede y programa textual están vacíos)
                    var nodoMat = ObtenerNodosNivel3(form.TreeVinculaciones).Single(n => ((SesionListItem)n.Tag).IdSesion == 1);
                    nodoMat.ToolTipText.Should().Contain("Misma cohorte (semestre) — I-A | #30");
                    nodoMat.ToolTipText.Should().NotContain("| |");
                    nodoMat.ToolTipText.Should().NotContain("(#30)");
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenSameIdSedeAndCodMateriaWithDifferentText_ShouldMergeIntoSingleLevel2Node()
        {
            // Arrange (Fase 2702)
            using (var conn = CreateInMemoryDb())
            {
                var s1 = CrearSesion(1, "JUAN PEREZ", "Cálculo I", 0, "08:00 A 10:00", idPrograma: 50, idSede: 17);
                s1.SedeCiudad = "CALI";
                s1.AsignaturaCodMateria = "MAT-101";

                var s2 = CrearSesion(2, "JUAN PEREZ", "CALCULO 1", 0, "10:00 A 12:00", idPrograma: 50, idSede: 17);
                s2.SedeCiudad = "Cali";
                s2.AsignaturaCodMateria = "mat-101";

                var items = new List<SesionListItem> { s1, s2 };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().HaveCount(1);
                    nodosNivel2[0].Nodes.Count.Should().Be(2);
                }
            }
        }

        [STATestMethod]
        public void ConstruirArbolPorAsignaturas_WhenEmptySedeCiudadWithIdSedeAndLowercaseSemestre_ShouldShowSedeIdAndMerge()
        {
            // Arrange (Fases 2704 y 2705)
            using (var conn = CreateInMemoryDb())
            {
                var s1 = CrearSesion(1, "JUAN PEREZ", "Matemáticas I", 10, "08:00 A 10:00", semestre: " i-a ", idPrograma: 50, idSede: 30);
                s1.SedeCiudad = "";
                var s2 = CrearSesion(2, "JUAN PEREZ", "Matemáticas I", 10, "10:00 A 12:00", semestre: "I-A", idPrograma: 50, idSede: 30);
                s2.SedeCiudad = "   ";

                var items = new List<SesionListItem> { s1, s2 };

                using (var form = new FormVerVinculaciones(items, conn, null, AgModoDatos.Determinista))
                {
                    // Act
                    form.ConstruirArbolPorAsignaturas();

                    // Assert
                    var nodosNivel2 = ObtenerNodosNivel2(form.TreeVinculaciones);
                    nodosNivel2.Should().HaveCount(1);
                    nodosNivel2[0].Text.Should().Contain("| SEDE #30 |");
                    nodosNivel2[0].Text.Should().NotContain("SIN SEDE");
                }
            }
        }
    }
}
