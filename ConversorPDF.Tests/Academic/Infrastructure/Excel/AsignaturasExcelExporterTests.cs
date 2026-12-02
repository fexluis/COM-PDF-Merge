using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Application.Services;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Infrastructure.Excel;
using ConversorPDF.XLL.Academic.UI.Enums;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.Excel
{
    public class AsignaturasExcelExporterTests
    {
        [Theory]
        [InlineData("Presencial", false, 12)]
        [InlineData("Plataforma", true, 0)]
        [InlineData("Virtual", true, 0)]
        [InlineData(null, false, 12)]
        public void ClasificarSesiones_WhenModalidadFija_ShouldUseTheAcademicModality(
            string modalidad, bool viatica, int presencialesEsperadas)
        {
            var sesiones = Enumerable.Range(1, 12)
                .Select(id => new SesionListItem
                {
                    IdSesion = id,
                    Modalidad = modalidad,
                    Viatica = viatica
                })
                .ToArray();

            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(
                sesiones, Array.Empty<(DateTime, DateTime)>());

            Assert.Equal(presencialesEsperadas, presenciales.Count);
            Assert.Equal(12 - presencialesEsperadas, sesiones.Count(s => !presenciales.Contains(s)));
        }

        [Fact]
        public void ClasificarSesiones_WhenMixta_ShouldIncludeCalendarBoundaries()
        {
            var inicio = new DateTime(2027, 2, 5);
            var fin = inicio.AddDays(3);
            var sesiones = Enumerable.Range(-4, 12)
                .Select(dia => new SesionListItem
                {
                    Modalidad = "Semipresencial",
                    FechaSesion = inicio.AddDays(dia).AddHours(18),
                    Viatica = dia < 0 || dia > 3
                })
                .ToArray();
            var rangos = new[] { (inicio, fin), (inicio.AddDays(1), fin) };

            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(sesiones, rangos);

            Assert.Equal(sesiones.Skip(4).Take(4), sesiones.Where(presenciales.Contains));
            Assert.Equal(8, sesiones.Count(s => !presenciales.Contains(s)));
        }

        [Theory]
        [InlineData("Mixta", false, true, "calendario presencial está vacío")]
        [InlineData("Mixta", true, false, "carece de fecha")]
        [InlineData("Otro", false, true, "sin reconocer")]
        public void ClasificarSesiones_WhenDataIsIncomplete_ShouldReportTheCause(
            string modalidad, bool hayCalendario, bool hayFecha, string mensaje)
        {
            var fecha = new DateTime(2027, 2, 5);
            var rangos = hayCalendario
                ? new[] { (fecha, fecha) }
                : Array.Empty<(DateTime, DateTime)>();
            var sesiones = new[]
            {
                new SesionListItem
                {
                    IdSesion = 1,
                    Modalidad = modalidad,
                    FechaSesion = hayFecha ? fecha : (DateTime?)null
                }
            };

            var error = Assert.Throws<InvalidOperationException>(
                () => AsignaturasExcelExporter.ClasificarSesionesPresenciales(sesiones, rangos));

            Assert.Contains(mensaje, error.Message);
        }

        [Fact]
        public void AgruparAsignaturas_WhenGroupsShareOtherFields_ShouldKeepTheirSessionsAndTripsSeparate()
        {
            var fecha = new DateTime(2027, 2, 5);
            var sesionA = CrearSesion("A", 1, fecha, viatica: true);
            var sesionB = CrearSesion("B", 2, fecha.AddDays(7), viatica: true);
            var sesionBAdicional = CrearSesion(" 2 ", 2, fecha.AddDays(8), viatica: false);
            var sesiones = new[] { sesionB, sesionA, sesionBAdicional };
            var bloques = ViaticoBloque.AgruparConsecutivos(sesiones.Where(s => s.Viatica)
                .OrderBy(s => s.FechaSesion).ToList());

            var asignaturas = AsignaturasExcelExporter.AgruparAsignaturas(sesiones);
            var filas = AsignaturaViaticoAllocator.Distribuir(asignaturas, bloques);

            Assert.Collection(filas,
                fila =>
                {
                    Assert.Same(sesionA, Assert.Single(fila.Asignatura));
                    Assert.Same(sesionA, Assert.Single(Assert.Single(fila.Bloques).Sesiones));
                    Assert.Equal(1, AsignaturasExcelExporter.ObtenerValorGrupoCelda(fila.Asignatura[0].Grupo));
                },
                fila =>
                {
                    Assert.Equal(new[] { sesionB, sesionBAdicional }, fila.Asignatura);
                    Assert.Same(sesionB, Assert.Single(Assert.Single(fila.Bloques).Sesiones));
                    Assert.Equal(2, AsignaturasExcelExporter.ObtenerValorGrupoCelda(fila.Asignatura[0].Grupo));
                });
        }

        [Theory]
        [InlineData("Presencial", false, 12, 12, 0)]
        [InlineData("Plataforma", true, 12, 0, 12)]
        [InlineData("Virtual", true, 12, 0, 12)]
        public void CalcularTutorias_WhenModalidadFijaCon12Sesiones_ShouldReturnExpectedMNO(
            string modalidad, bool viatica, int expectedTotal, int expectedPresenciales, int expectedVirtuales)
        {
            // Arrange
            var sesiones = Enumerable.Range(1, 12)
                .Select(id => new SesionListItem
                {
                    IdSesion = id,
                    Modalidad = modalidad,
                    Viatica = viatica
                })
                .ToArray();
            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(
                sesiones, Array.Empty<(DateTime, DateTime)>());

            // Act
            var actual = AsignaturasExcelExporter.CalcularTutorias(sesiones, presenciales);

            // Assert
            Assert.Equal((expectedTotal, expectedPresenciales, expectedVirtuales), actual);
        }

        [Fact]
        public void CalcularTutorias_WhenMixtaCon4DentroY8Fuera_ShouldReturn12_4_8()
        {
            // Arrange
            var inicio = new DateTime(2027, 2, 5);
            var fin = inicio.AddDays(3);
            var sesiones = Enumerable.Range(-4, 12)
                .Select(dia => new SesionListItem
                {
                    IdSesion = dia + 5,
                    Modalidad = "Mixta",
                    FechaSesion = inicio.AddDays(dia).AddHours(18),
                    Viatica = dia < 0 || dia > 3
                })
                .ToArray();
            var rangos = new[] { (inicio, fin) };
            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(sesiones, rangos);

            // Act
            var actual = AsignaturasExcelExporter.CalcularTutorias(sesiones, presenciales);

            // Assert
            Assert.Equal((12, 4, 8), actual);
        }

        [Theory]
        [InlineData("A", 1)]
        [InlineData("b", 2)]
        [InlineData(" 2 ", 2)]
        [InlineData("Ninguno", 0)]
        [InlineData("", 0)]
        [InlineData("   ", 0)]
        [InlineData(null, 0)]
        public void ObtenerValorGrupoCelda_WhenEnumOrBlank_ShouldReturnIntValue(string grupo, int expected)
        {
            // Act
            var actual = AsignaturasExcelExporter.ObtenerValorGrupoCelda(grupo);

            // Assert
            Assert.Equal(expected, actual);
        }

        [Theory]
        [InlineData(" g1 ", "G1")]
        [InlineData("10", "10")]
        [InlineData("E", "E")]
        public void ObtenerValorGrupoCelda_WhenOutsideEnum_ShouldPreserveNormalizedGroupText(string grupo, string expected)
        {
            // Act
            var actual = AsignaturasExcelExporter.ObtenerValorGrupoCelda(grupo);

            // Assert
            Assert.Equal(expected, actual);
        }

        [Fact]
        public void Distribuir_WhenMoreThan8Blocks_ShouldCreateSinglePrimaryRowAndContinuationRow()
        {
            // Arrange
            var inicio = new DateTime(2027, 2, 1);
            var sesiones = Enumerable.Range(0, 10)
                .Select(i => CrearSesion("A", 1, inicio.AddDays(i * 7), viatica: true))
                .ToArray();
            var asignaturas = AsignaturasExcelExporter.AgruparAsignaturas(sesiones);
            var bloques = ViaticoBloque.AgruparConsecutivos(sesiones.ToList());

            // Act
            var filas = AsignaturaViaticoAllocator.Distribuir(asignaturas, bloques);

            // Assert
            Assert.Collection(filas,
                principal =>
                {
                    Assert.False(principal.EsContinuacion);
                    Assert.Equal(8, principal.Bloques.Count);
                    Assert.Equal(10, principal.Asignatura.Count);
                },
                continuacion =>
                {
                    Assert.True(continuacion.EsContinuacion);
                    Assert.Equal(2, continuacion.Bloques.Count);
                    Assert.Equal(10, continuacion.Asignatura.Count);
                });
        }

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("0")]
        [InlineData("Ninguno")]
        public void GrupoSinAsignar_WhenVariantIsEmptyOrZero_ShouldShareSingleCanonicalRepresentation(string grupo)
        {
            // Act & Assert
            Assert.Equal("Ninguno", AsignaturasExcelExporter.NormalizarGrupo(grupo));
            Assert.Equal(0, AsignaturasExcelExporter.ObtenerValorGrupoCelda(grupo));
        }

        [Fact]
        public void AgruparAsignaturas_WhenEmptyAndZeroGroups_ShouldMergeIntoSingleBucket()
        {
            // Arrange
            var fecha = new DateTime(2027, 2, 5);
            var sesionVacia = CrearSesion("", 1, fecha, viatica: false);
            var sesionCero = CrearSesion("0", 1, fecha.AddDays(1), viatica: false);
            var sesionNinguno = CrearSesion("Ninguno", 1, fecha.AddDays(2), viatica: false);

            // Act
            var asignaturas = AsignaturasExcelExporter.AgruparAsignaturas(
                new[] { sesionVacia, sesionCero, sesionNinguno });

            // Assert
            var bucket = Assert.Single(asignaturas);
            Assert.Equal(3, bucket.Count);
            Assert.Equal(0, AsignaturasExcelExporter.ObtenerValorGrupoCelda(bucket[0].Grupo));
        }

        [Fact]
        public void EscribirMetricas_WhenContinuacion_ShouldNotWriteHoursOrTutorias()
        {
            // Arrange
            var sesiones = CrearSesionesModalidad("Presencial", 12, horas: 4);
            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(
                sesiones, Array.Empty<(DateTime, DateTime)>());
            var escritas = new List<ExcelColumnas>();

            // Act
            AsignaturasExcelExporter.EscribirMetricas(
                (col, _) => escritas.Add(col),
                sesiones,
                presenciales,
                esFilaDuplicada: true);

            // Assert
            Assert.Empty(escritas);
        }

        [Fact]
        public void EscribirMetricas_WhenPrincipal_ShouldWriteHoursAndMNO_12_12_0()
        {
            // Arrange
            var sesiones = CrearSesionesModalidad("Presencial", 12, horas: 4);
            var presenciales = AsignaturasExcelExporter.ClasificarSesionesPresenciales(
                sesiones, Array.Empty<(DateTime, DateTime)>());
            var celdas = new Dictionary<ExcelColumnas, object>();

            // Act
            AsignaturasExcelExporter.EscribirMetricas(
                (col, val) => celdas[col] = val,
                sesiones,
                presenciales,
                esFilaDuplicada: false);

            // Assert
            Assert.Equal(4, celdas.Count);
            Assert.Equal(48.0, celdas[ExcelColumnas.HorasAsignadasDocente1]);
            Assert.Equal(12, celdas[ExcelColumnas.NumTutorias]);
            Assert.Equal(12, celdas[ExcelColumnas.NumTutoriasPresenciales]);
            Assert.Equal(0, celdas[ExcelColumnas.NumTutoriasVirtuales]);
        }

        [Fact]
        public void AgruparAsignaturas_WhenHomonymousSubjectsInDifferentPrograms_ShouldKeepBucketsSeparate()
        {
            // Arrange
            var fecha = new DateTime(2027, 2, 5);
            var sesionProg1 = CrearSesion("A", 1, fecha, viatica: false, idPrograma: 10, codMateria: "MAT-101");
            var sesionProg2 = CrearSesion("A", 2, fecha.AddDays(1), viatica: false, idPrograma: 20, codMateria: "MAT-201");

            // Act
            var asignaturas = AsignaturasExcelExporter.AgruparAsignaturas(new[] { sesionProg2, sesionProg1 });

            // Assert
            Assert.Collection(asignaturas,
                grupo1 => Assert.Same(sesionProg1, Assert.Single(grupo1)),
                grupo2 => Assert.Same(sesionProg2, Assert.Single(grupo2)));
        }

        private static SesionListItem[] CrearSesionesModalidad(string modalidad, int cantidad, double horas)
        {
            return Enumerable.Range(1, cantidad)
                .Select(id => new SesionListItem
                {
                    IdSesion = id,
                    Modalidad = modalidad,
                    Horas = horas
                })
                .ToArray();
        }

        private static SesionListItem CrearSesion(
            string grupo,
            int vinculacion,
            DateTime fecha,
            bool viatica,
            int idPrograma = 1,
            string codMateria = "COD-001")
        {
            return new SesionListItem
            {
                Grupo = grupo,
                IdVinculacion = vinculacion,
                IdPrograma = idPrograma,
                AsignaturaCodMateria = codMateria,
                FechaSesion = fecha,
                Viatica = viatica,
                SedeCiudad = "CALI",
                AsignaturaNombre = "Fundamentos del Estado y el poder",
                Semestre = "I",
                VinculacionFechaInicio = "2027-02-01",
                VinculacionFechaFin = "2027-06-01"
            };
        }
    }
}
