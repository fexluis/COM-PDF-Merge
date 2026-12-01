using System;
using System.Collections.Generic;
using ConversorPDF.XLL.Academic.Application.Services;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Application.Services
{
    public class SesionSolapeAnalyzerTests
    {
        private static readonly DateTime FechaBase = new DateTime(2026, 12, 5);

        private static SesionListItem CrearSesion(
            int idSesion,
            string asignatura = "Matemáticas I",
            int idAsignatura = 0,
            string codMateria = null,
            string horario = "08:00 A 12:00",
            DateTime? fecha = null,
            string semestre = "I-A",
            string sede = "CALI",
            int idSede = 1,
            string programa = "ADM",
            int idPrograma = 1,
            string subunidad = "VALLE",
            int idPeriodo = 1,
            int idAula = 0,
            long idCorrida = 0,
            string modalidad = "Presencial",
            string docente = "DOCENTE A")
        {
            return new SesionListItem
            {
                IdSesion = idSesion,
                IdPeriodo = idPeriodo,
                IdSede = idSede,
                IdPrograma = idPrograma,
                Subunidad = subunidad,
                SedeCiudad = sede,
                ProgramaAbreviatura = programa,
                Semestre = semestre,
                IdAsignatura = idAsignatura,
                AsignaturaCodMateria = codMateria,
                AsignaturaNombre = asignatura,
                DocenteNombre = docente,
                FechaSesion = fecha ?? FechaBase,
                HorarioSesion = horario,
                IdAula = idAula,
                IdCorrida = idCorrida,
                Modalidad = modalidad
            };
        }

        [Fact]
        public void Analizar_WhenTwoDifferentSubjectsSameCohortOverlap_ShouldFlagBothWithMismaCohorte()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, horario: "08:00 A 12:00", docente: "JUAN PEREZ");
            var s2 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, horario: "10:00 A 14:00", docente: "ANA GOMEZ");
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Should().BeEquivalentTo(new SolapeSesionInfo
            {
                IdSesionContraparte = 2,
                Tipo = TipoSolapeSesion.MismaCohorte,
                Fecha = FechaBase,
                HorarioContraparte = "10:00 A 14:00",
                AsignaturaContraparte = "Estadística I",
                SemestreContraparte = "I-A",
                SedeContraparte = "CALI",
                IdSedeContraparte = 1,
                ProgramaContraparte = "ADM",
                DocenteContraparte = "ANA GOMEZ",
                SalonContraparte = string.Empty
            });

            actual[2].Should().HaveCount(1);
            actual[2][0].IdSesionContraparte.Should().Be(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
        }

        [Fact]
        public void Analizar_WhenSameCohortSameSubjectOverlap_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, horario: "08:00 A 12:00");
            var s2 = CrearSesion(2, asignatura: "Matemáticas I", idAsignatura: 10, horario: "09:00 A 11:00");
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenSameCohortDifferentDay_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", fecha: FechaBase);
            var s2 = CrearSesion(2, asignatura: "Estadística I", fecha: FechaBase.AddDays(1));
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenIntervalsOnlyTouchAtBoundary_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", horario: "08:00 A 10:00");
            var s2 = CrearSesion(2, asignatura: "Estadística I", horario: "10:00 A 12:00");
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenSameAulaDifferentCohortOverlap_ShouldFlagBothWithMismoSalon()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", semestre: "I-A", idAula: 12, horario: "08:00 A 12:00");
            var s2 = CrearSesion(2, asignatura: "Contabilidad II", semestre: "II-B", idAula: 12, horario: "10:00 A 12:00");
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismoSalon);
            actual[1][0].SalonContraparte.Should().Be("AULA:12");

            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismoSalon);
            actual[2][0].IdSesionContraparte.Should().Be(1);
        }

        [Fact]
        public void Analizar_WhenBothSessionsArePlataformaOverlapping_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", modalidad: "Plataforma", idAula: 12);
            var s2 = CrearSesion(2, asignatura: "Estadística I", modalidad: "Plataforma", idAula: 12);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenPlataformaOverlapsPresencialSameCohort_ShouldNotFlag()
        {
            // Arrange
            var sPlataforma = CrearSesion(1, asignatura: "Matemáticas I", modalidad: "Plataforma", idAula: 12);
            var sPresencial = CrearSesion(2, asignatura: "Estadística I", modalidad: "Presencial", idAula: 12);
            var sesiones = new List<SesionListItem> { sPlataforma, sPresencial };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenLegacyVirtualOverlapsPresencial_ShouldNotFlag()
        {
            // Arrange
            var sVirtual = CrearSesion(1, asignatura: "Matemáticas I", modalidad: "Virtual");
            var sEnLinea = CrearSesion(2, asignatura: "Derecho I", modalidad: "En línea");
            var sElearning = CrearSesion(3, asignatura: "Economía I", modalidad: "E-learning");
            var sPresencial = CrearSesion(4, asignatura: "Estadística I", modalidad: "Presencial");
            var sesiones = new List<SesionListItem> { sVirtual, sEnLinea, sElearning, sPresencial };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            actual[3].Should().BeEmpty();
            actual[4].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenMixtaOverlapsPresencialSameCohort_ShouldFlag()
        {
            // Arrange
            var sMixta = CrearSesion(1, asignatura: "Matemáticas I", modalidad: "Mixta");
            var sPresencial = CrearSesion(2, asignatura: "Estadística I", modalidad: "Presencial");
            var sesiones = new List<SesionListItem> { sMixta, sPresencial };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
        }

        [Fact]
        public void Analizar_WhenModalidadIsNullOrUnknown_ShouldTreatAsPresencialAndFlag()
        {
            // Arrange
            var sNull = CrearSesion(1, asignatura: "Matemáticas I", modalidad: null);
            var sDesconocida = CrearSesion(2, asignatura: "Estadística I", modalidad: "Personalizada");
            var sesiones = new List<SesionListItem> { sNull, sDesconocida };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
        }

        [Fact]
        public void Analizar_WhenDifferentCorrida_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idCorrida: 100, idAula: 12);
            var s2 = CrearSesion(2, asignatura: "Estadística I", idCorrida: 101, idAula: 12);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenHorarioUnparseable_ShouldNotFlag()
        {
            // Arrange
            var sIlegible = CrearSesion(1, asignatura: "Matemáticas I", horario: "SIN HORARIO");
            var sSinFecha = CrearSesion(2, asignatura: "Derecho I", horario: "08:00 A 12:00");
            sSinFecha.FechaSesion = null;
            var sValida = CrearSesion(3, asignatura: "Estadística I", horario: "08:00 A 12:00");
            var sesiones = new List<SesionListItem> { sIlegible, sSinFecha, sValida };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[3].Should().BeEmpty();
            sinHorarioLegible.Should().Be(1);
            sinFecha.Should().Be(1);
            sinCohorte.Should().Be(0);
        }

        [Fact]
        public void Analizar_WhenSameDateDifferentCohortAndAula_ShouldNotFlag()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", semestre: "I-A", idAula: 10);
            var s2 = CrearSesion(2, asignatura: "Estadística I", semestre: "II-A", idAula: 20);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenBothCohortAndAulaMatch_ShouldFlagOnceWithAmbos()
        {
            // Arrange
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", semestre: "I-A", idAula: 12);
            var s2 = CrearSesion(2, asignatura: "Estadística I", semestre: "I-A", idAula: 12);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.Ambos);
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.Ambos);
        }

        [Fact]
        public void Analizar_WhenPlataformaSessionExists_ShouldStillReturnKeyWithEmptyList()
        {
            // Arrange
            var sPlataforma = CrearSesion(99, asignatura: "Ética Pública", modalidad: "Plataforma", horario: "HORARIO_NO_APLICABLE");
            var sesiones = new List<SesionListItem> { sPlataforma };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual.Should().ContainKey(99);
            actual[99].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(0);
        }

        [Fact]
        public void Analizar_WhenSameCohortSameSubjectSameAulaOverlap_ShouldFlagMismoSalon()
        {
            // Arrange (Fase 2670)
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, horario: "08:00 A 12:00", idAula: 12);
            var s2 = CrearSesion(2, asignatura: "Matemáticas I", idAsignatura: 10, horario: "09:00 A 11:00", idAula: 12);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismoSalon);
            actual[1][0].SalonContraparte.Should().Be("AULA:12");
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismoSalon);
        }

        [Fact]
        public void Analizar_WhenSessionsHaveIdSesionZero_ShouldNotCollapseOrFlag()
        {
            // Arrange (Fase 2672)
            var s1 = CrearSesion(0, asignatura: "Matemáticas I", idAsignatura: 10, horario: "08:00 A 12:00", idAula: 12);
            var s2 = CrearSesion(0, asignatura: "Estadística I", idAsignatura: 20, horario: "08:00 A 12:00", idAula: 12);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual.Should().NotContainKey(0);
            actual.Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenDifferentIdProgramaSameAbbreviation_ShouldNotFlagMismaCohorte()
        {
            // Arrange (Fase 2674)
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, programa: "ADM", idPrograma: 101);
            var s2 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, programa: "ADM", idPrograma: 202);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenSemestreOrSedeIsEmpty_ShouldNotFlagMismaCohorte()
        {
            // Arrange (Fases 2678, 2683 y 2698)
            var sinSemestreA = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, semestre: "");
            var sinSemestreB = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, semestre: "   ");
            var sinSedeA = CrearSesion(3, asignatura: "Derecho I", idAsignatura: 30, sede: "", idSede: 0);
            var sinSedeB = CrearSesion(4, asignatura: "Economía I", idAsignatura: 40, sede: null, idSede: 0);
            var sesiones = new List<SesionListItem> { sinSemestreA, sinSemestreB, sinSedeA, sinSedeB };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            actual[3].Should().BeEmpty();
            actual[4].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(4);
        }

        [Fact]
        public void Analizar_WhenDifferentIdSedeSameSedeCiudad_ShouldNotFlagMismaCohorte()
        {
            // Arrange (Fase 2682)
            var sede10 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, sede: "CALI", idSede: 10);
            var sede20 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, sede: "CALI", idSede: 20);
            var mismoIdSinTextoA = CrearSesion(3, asignatura: "Derecho I", idAsignatura: 30, sede: "", idSede: 30);
            var mismoIdSinTextoB = CrearSesion(4, asignatura: "Economía I", idAsignatura: 40, sede: null, idSede: 30);
            var sesiones = new List<SesionListItem> { sede10, sede20, mismoIdSinTextoA, mismoIdSinTextoB };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            actual[3].Should().HaveCount(1);
            actual[3][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[4].Should().HaveCount(1);
            actual[4][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
        }

        [Fact]
        public void Analizar_WhenProgramaIsEmptyAndIdProgramaZero_ShouldNotFlagMismaCohorteAndCountSinCohorte()
        {
            // Arrange (Fase 2690)
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, programa: "", idPrograma: 0);
            var s2 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, programa: "   ", idPrograma: 0);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(2);
        }

        [Fact]
        public void Analizar_WhenIdProgramaMixedZeroAndNonZero_ShouldNotFlagAndCountSinCohorte()
        {
            // Arrange (Fase 2694)
            var conId = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, programa: "ADM", idPrograma: 50);
            var sinId = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, programa: "ADM", idPrograma: 0);
            var sesiones = new List<SesionListItem> { conId, sinId };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(1);
        }

        [Fact]
        public void Analizar_WhenIdSedeMixedZeroAndNonZero_ShouldNotFlagAndCountSinCohorte()
        {
            // Arrange (Fase 2698)
            var conSede = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, sede: "CALI", idSede: 17);
            var sinSede = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, sede: "CALI", idSede: 0);
            var sesiones = new List<SesionListItem> { conSede, sinSede };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(1);
        }

        [Fact]
        public void Analizar_WhenAsignaturaCodMateriaDiffersOrMatches_ShouldUseCodeOverName()
        {
            // Arrange (Fase 2699)
            // Mismo nombre con códigos distintos => asignaturas distintas => alerta MismaCohorte
            var homonimaA = CrearSesion(1, asignatura: "Seminario I", idAsignatura: 0, codMateria: "COD-01", semestre: "I-A");
            var homonimaB = CrearSesion(2, asignatura: "Seminario I", idAsignatura: 0, codMateria: "COD-02", semestre: "I-A");
            // Nombres distintos con mismo código => misma asignatura => sin alerta
            var varianteA = CrearSesion(3, asignatura: "Cálculo I", idAsignatura: 0, codMateria: "MAT-101", semestre: "II-A");
            var varianteB = CrearSesion(4, asignatura: "CALCULO 1", idAsignatura: 0, codMateria: "MAT-101", semestre: "II-A");
            var sesiones = new List<SesionListItem> { homonimaA, homonimaB, varianteA, varianteB };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[3].Should().BeEmpty();
            actual[4].Should().BeEmpty();
        }

        [Fact]
        public void Analizar_WhenIdPeriodoIsZero_ShouldNotFlagMismaCohorteAndCountSinCohorte()
        {
            // Arrange (Fase 2701)
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, idPeriodo: 0);
            var s2 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, idPeriodo: 0);
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones, out int sinHorarioLegible, out int sinFecha, out int sinCohorte);

            // Assert
            actual[1].Should().BeEmpty();
            actual[2].Should().BeEmpty();
            sinHorarioLegible.Should().Be(0);
            sinFecha.Should().Be(0);
            sinCohorte.Should().Be(2);
        }

        [Fact]
        public void Analizar_WhenSemestreHasSpacesAndLowercase_ShouldNormalizeCanonicallyAndFlagMismaCohorte()
        {
            // Arrange (Fase 2704)
            var s1 = CrearSesion(1, asignatura: "Matemáticas I", idAsignatura: 10, semestre: " i-a ", sede: " cali ");
            var s2 = CrearSesion(2, asignatura: "Estadística I", idAsignatura: 20, semestre: "I-A", sede: "CALI");
            var sesiones = new List<SesionListItem> { s1, s2 };

            // Act
            var actual = SesionSolapeAnalyzer.Analizar(sesiones);

            // Assert
            SesionSolapeAnalyzer.NormalizarClave(" cali ").Should().Be("CALI");
            SesionSolapeAnalyzer.NormalizarClave(" i-a ").Should().Be("I-A");
            actual[1].Should().HaveCount(1);
            actual[1][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
            actual[2].Should().HaveCount(1);
            actual[2][0].Tipo.Should().Be(TipoSolapeSesion.MismaCohorte);
        }
    }
}
