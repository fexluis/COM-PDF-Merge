using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Application.Services.Genetica
{
    public class AgFabricaIndividuosTests
    {
        private readonly AgFabricaIndividuos _sut = new AgFabricaIndividuos(new Random(42));

        [Fact]
        public void CrearAleatorio_WhenContextHasSubjects_ShouldGenerateOneGenPerSubject()
        {
            // Arrange
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Subunidad = "FACULTAD_ING";
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Algoritmos", Horas = 48, HorasSemanales = 4 });
            contexto.Asignaturas.Add(new Asignatura { Id = 2, Nombre = "Bases de Datos", Horas = 64, HorasSemanales = 4 });

            contexto.Aulas.Add(new AgAula { Id = 10, Estado = AgEstadoAula.Disponible, DiasVentana = "MAR-VIE" });
            var bloque = new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 };
            contexto.Bloques.Add(bloque);
            contexto.Bloques.Add(new AgBloqueHorario { Id = 6, DiaSemanaNumero = 3, DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 7, DiaSemanaNumero = 4, DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 8, DiaSemanaNumero = 5, DuracionHoras = 4, Activo = 1 });

            contexto.Docentes.Add(new Tercero { Id = 100, Nombre = "Docente Turing", Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().HaveCount(4); // v4 carriles disjuntos: 2 ranuras/carril x 2 asignaturas = 4 genes
            individuo.Genes.Select(g => g.IdAsignatura).Distinct().Should().Contain(new[] { 1, 2 });
            individuo.Genes[0].IdAsignatura.Should().Be(1);
            individuo.Genes[0].IdBloqueHorario.Should().Be(5);
            individuo.Genes[0].DiaSemana.Should().Be(2);
            individuo.Genes[0].HorasSemanales.Should().Be(4);
        }

        [Fact]
        public void CrearAleatorio_WhenIdAulaCorridaIsSet_ShouldAssignSpecificAulaToAllGenes()
        {
            // Arrange
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdAulaCorrida = 99;
            contexto.Subunidad = "FACULTAD_ING";
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Algoritmos", Horas = 48, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 10, Estado = AgEstadoAula.Disponible });
            contexto.Aulas.Add(new AgAula { Id = 99, Estado = AgEstadoAula.Disponible });
            var bloque = new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 };
            contexto.Bloques.Add(bloque);
            contexto.Docentes.Add(new Tercero { Id = 100, Nombre = "Docente Turing", Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().HaveCount(2);
            individuo.Genes.Should().OnlyContain(g => g.IdAula == 99);
        }

        [Fact]
        public void CrearAleatorio_WhenPatronMultiDia_ShouldPreserveInvarianteI1SumaHorasGen()
        {
            // Arrange (Fase 416 / Fase 422 / Fase 2638: Validar Σ HorasGen == TotalHorasAsignatura sobre plan válido no cuarentenado)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Subunidad = "FACULTAD_ING";
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-2", new DateTime(2026, 8, 11), new DateTime(2026, 10, 14), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Redes", Horas = 64, IntHoraria = 64 });
            contexto.Aulas.Add(new AgAula { Id = 5, Estado = AgEstadoAula.Disponible, DiasVentana = "2,3", Jornada = "NOCHE", HorasDia = 4 });

            // 2 bloques horarios: Martes y Miércoles
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, Franja = "NOCHE", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 3, Franja = "NOCHE", DuracionHoras = 4, Activo = 1 });

            contexto.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 5,
                IdAsignatura = 10,
                HorasObjetivo = 64,
                DiasPatron = "2,3"
            });
            contexto.ConstruirIndices();

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().NotBeEmpty();
            double sumaHorasGen = 0;
            foreach (var g in individuo.Genes)
            {
                if (g.IdAsignatura == 10)
                {
                    sumaHorasGen += g.HorasGen;
                }
            }
            sumaHorasGen.Should().Be(64.0);
        }

        [Fact]
        public void CrearAleatorio_WhenSinPoolDocente_ShouldAssignIdTerceroVacante()
        {
            // Arrange (Fase 462 / Fase 470)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdTerceroVacante = 192;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;
            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Algoritmos", Horas = 48, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 10, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().NotBeEmpty();
            individuo.Genes.Should().OnlyContain(g => g.EsVacante == 1 && g.IdTercero == 192);
        }

        [Fact]
        public void CrearAleatorio_WhenAulaGrupoIsNull_ShouldDeriveGrupoFromAulaRef()
        {
            // Arrange (Fase 475)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;
            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Algoritmos", Horas = 48, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 10, Grupo = null, AulaRef = "3|1|1|I|A|PRESENCIAL", Estado = AgEstadoAula.Disponible });
            contexto.Aulas.Add(new AgAula { Id = 20, Grupo = null, AulaRef = "3|1|1|I|B|PRESENCIAL", Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            var grupos = individuo.Genes.Select(g => g.Grupo).Distinct().ToList();
            grupos.Should().Contain("A");
            grupos.Should().Contain("B");
        }

        [Fact]
        public void CrearAleatorio_WhenMultiSemestre_ShouldAssignSubjectsMatchingAulaSemester()
        {
            // Arrange (Fase 478)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Cálculo I", Semestre = "I", Horas = 48, HorasSemanales = 4 });
            contexto.Asignaturas.Add(new Asignatura { Id = 2, Nombre = "Cálculo II", Semestre = "II", Horas = 48, HorasSemanales = 4 });

            contexto.Aulas.Add(new AgAula { Id = 10, Semestre = "I", Grupo = "A", AulaRef = "3|1|1|I|A|PRESENCIAL", Estado = AgEstadoAula.Disponible });
            contexto.Aulas.Add(new AgAula { Id = 20, Semestre = "II", Grupo = "A", AulaRef = "3|1|1|II|A|VIRTUAL", Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            var genesAula10 = individuo.Genes.Where(g => g.IdAula == 10).ToList();
            genesAula10.Should().NotBeEmpty();
            genesAula10.Should().OnlyContain(g => g.IdAsignatura == 1);

            var genesAula20 = individuo.Genes.Where(g => g.IdAula == 20).ToList();
            genesAula20.Should().NotBeEmpty();
            genesAula20.Should().OnlyContain(g => g.IdAsignatura == 2);
        }

        [Fact]
        public void CrearAleatorio_WhenSemestreDoesNotMatch_ShouldTrackDescartadasSemestreWithTraza()
        {
            // Arrange (Fase 481)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 1, Nombre = "Cálculo I", Semestre = "I", Horas = 48, HorasSemanales = 4 });
            contexto.Asignaturas.Add(new Asignatura { Id = 2, Nombre = "Cálculo II", Semestre = "II", Horas = 48, HorasSemanales = 4 });

            contexto.Aulas.Add(new AgAula { Id = 10, Semestre = "I", Grupo = "A", AulaRef = "3|1|1|I|A|PRESENCIAL", Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });

            var logLineas = new List<string>();
            var traza = new AgDiagnosticoTraza("Test", s => logLineas.Add(s)) { Habilitado = true };

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0, traza);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().OnlyContain(g => g.IdAsignatura == 1);
            logLineas.Should().Contain(l => l.Contains("AsignaturasDescartadasPorSemestre: 1"));
        }

        [Fact]
        public void CrearAleatorio_WhenMultiPrograma_ShouldNotAssignSubjectsFromOtherPrograms()
        {
            // Arrange (Fase 664: Aislamiento estricto de asignaturas por programa)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            // Programa 1 (APT-53): CATASTRO en Semestre VII
            contexto.Asignaturas.Add(new Asignatura { Id = 37, Nombre = "CATASTRO", IdPrograma = 1, Semestre = "VII", Horas = 48, HorasSemanales = 4 });
            // Programa 2 (APT-52): FINANZAS PUBLICAS en Semestre VII
            contexto.Asignaturas.Add(new Asignatura { Id = 140, Nombre = "FINANZAS PUBLICAS", IdPrograma = 2, Semestre = "VII", Horas = 48, HorasSemanales = 4 });

            // Aula para Programa 1
            contexto.Aulas.Add(new AgAula { Id = 11, IdPrograma = 1, Semestre = "VII", Grupo = "B", AulaRef = "3|1|1|VII|B|PRESENCIAL", Estado = AgEstadoAula.Disponible });
            // Aula para Programa 2
            contexto.Aulas.Add(new AgAula { Id = 12, IdPrograma = 2, Semestre = "VII", Grupo = "A", AulaRef = "3|1|2|VII|A|PRESENCIAL", Estado = AgEstadoAula.Disponible });

            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            var genesAulaProg1 = individuo.Genes.Where(g => g.IdAula == 11).ToList();
            genesAulaProg1.Should().NotBeEmpty();
            genesAulaProg1.Should().OnlyContain(g => g.IdAsignatura == 37 && g.IdPrograma == 1);

            var genesAulaProg2 = individuo.Genes.Where(g => g.IdAula == 12).ToList();
            genesAulaProg2.Should().NotBeEmpty();
            genesAulaProg2.Should().OnlyContain(g => g.IdAsignatura == 140 && g.IdPrograma == 2);
        }

        [Fact]
        public void CrearAleatorio_PregradoSinBloque4h_GenSinBloqueYVacante()
        {
            // Arrange (Fase 1071): En pregrado sin bloque de 4h para el día requerido, no se debe asignar
            // un bloque arbitrario ni de 8h; el gen debe quedar en cuarentena con IdBloqueHorario = 0 y EsVacante = 1.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "DERECHO", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "LUN-JUE", HorasDia = 4, Estado = AgEstadoAula.Disponible });

            // Único bloque existente en el contexto es de 8h (p.ej. de posgrado)
            contexto.Bloques.Add(new AgBloqueHorario { Id = 99, DiaSemanaNumero = 1, DuracionHoras = 8.0, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().NotBeEmpty();
            var gen = individuo.Genes.First();
            gen.IdBloqueHorario.Should().Be(0);
            gen.EsVacante.Should().Be(1);
            gen.Estado.Should().Be(AgEstadoGen.Incompleto);
            gen.HorasSemanales.Should().Be(4.0);
            gen.MotivoVacante.Should().Be(AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo());
        }

        [Fact]
        public void CrearAleatorio_PregradoSinBloque4hDiaUnico_GenSinBloqueYVacante()
        {
            // Arrange (Fase 1083 / Fase 1096): En rama de día único (diasK.Count == 1), sin bloque de 4h, el gen debe quedar
            // en cuarentena con IdBloqueHorario = 0, EsVacante = 1 y MotivoVacante = SIN_BLOQUE_NIVEL.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "DERECHO", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "LUN-JUE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.AulaAsignaturasPorId[10] = new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "1" }; // Día único: Lunes

            // Único bloque existente en el contexto es de 8h
            contexto.Bloques.Add(new AgBloqueHorario { Id = 99, DiaSemanaNumero = 1, DuracionHoras = 8.0, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            individuo.Should().NotBeNull();
            individuo.Genes.Should().NotBeEmpty();
            var gen = individuo.Genes.First();
            gen.IdBloqueHorario.Should().Be(0);
            gen.EsVacante.Should().Be(1);
            gen.Estado.Should().Be(AgEstadoGen.Incompleto);
            gen.HorasSemanales.Should().Be(4.0);
            gen.MotivoVacante.Should().Be(AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo());
        }

        [Fact]
        public void Fabrica_DosIndividuosMismoContexto_CalculaPlanUnaVez()
        {
            // Arrange (Fase 1090 & Fase 1101): Memoización verificada mediante contador de construcciones
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 101, Nombre = "ASIG 1", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "MAR-VIE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, DuracionHoras = 4.0, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 3, DuracionHoras = 4.0, Activo = 1 });

            var planner = new AgPlanificadorOleadas();
            var sut = new AgFabricaIndividuos(null, null, planner);

            // Act
            sut.CrearAleatorio(contexto, 1, 0);
            sut.CrearAleatorio(contexto, 1, 1);

            // Assert: se calculó exactamente 1 vez el plan de oleadas
            planner.Construcciones.Should().Be(1);
        }

        [Fact]
        public void Fabrica_SinBloqueNivel_UsaSinBloqueNivel()
        {
            // Arrange (Fase 1096): Sin bloque de 4h para pregrado -> motivo SIN_BLOQUE_NIVEL
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "DERECHO", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "LUN-JUE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            // Sin bloques de 4h
            contexto.Bloques.Add(new AgBloqueHorario { Id = 99, DiaSemanaNumero = 1, DuracionHoras = 8.0, Activo = 1 });

            // Act
            var individuo = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var gen = individuo.Genes.First();
            gen.MotivoVacante.Should().Be(AgMotivoVacante.SIN_BLOQUE_NIVEL.Codigo());
        }

        [Fact]
        public void Fabrica_AulaSinVentana_GenSinBloqueYEstadoIncompleto()
        {
            // Arrange (Fase 1099): Aula sin DiasVentana -> cuarentena efectiva (IdBloqueHorario=0, Incompleto, SIN_PLAN_OLEADA)
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "ASIG 1", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, DuracionHoras = 4.0, Activo = 1 });

            // Act
            var ind = _sut.CrearAleatorio(contexto, 1, 0);

            // Assert: gen no tiene bloque asignado, patrón vacío, estado incompleto y motivo SIN_PLAN_OLEADA
            ind.Genes.Should().NotBeEmpty();
            var g = ind.Genes.First();
            g.IdBloqueHorario.Should().Be(0);
            g.DiasPatron.Should().BeEmpty();
            g.Estado.Should().Be(AgEstadoGen.Incompleto);
            g.MotivoVacante.Should().Be(AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
        }

        [Fact]
        public void Fabrica_NuevaCorrida_MismoAula_RecalculaPlan()
        {
            // Arrange (Fase 1102): Dos corridas distintas con la misma aula deben recalcular el plan al cambiar IdCorrida
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 101, Nombre = "ASIG 1", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "MAR-VIE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, DuracionHoras = 4.0, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 3, DuracionHoras = 4.0, Activo = 1 });

            var planner = new AgPlanificadorOleadas();
            var sut = new AgFabricaIndividuos(null, null, planner);

            // Act
            sut.CrearAleatorio(contexto, 1, 0); // Corrida 1
            sut.CrearAleatorio(contexto, 2, 0); // Corrida 2 (invalida caché y recalcula)

            // Assert: se calculó 2 veces
            planner.Construcciones.Should().Be(2);
        }

        [Fact]
        public void Fabrica_PregradoConBloques4hY8h_SoloAsignaBloquesDe4h()
        {
            // Arrange (Fase 1114.d): Entorno de PREGRADO con bloques de 4h y 8h activos.
            // La fábrica debe asignar exclusivamente bloques de 4h (nunca de 8h).
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 101, Nombre = "ASIG 1", IdPrograma = 1, Semestre = "I", Horas = 32, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "MAR-VIE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 10, DiaSemanaNumero = 2, DuracionHoras = 4.0, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 20, DiaSemanaNumero = 3, DuracionHoras = 4.0, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 80, DiaSemanaNumero = 2, DuracionHoras = 8.0, Activo = 1 });

            var sut = new AgFabricaIndividuos();

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: los genes asignados deben tener exclusivamente bloques de 4h
            ind.Genes.Should().NotBeEmpty();
            ind.Genes.Where(g => g.IdBloqueHorario > 0).Should().OnlyContain(g => g.IdBloqueHorario != 80);
            ind.Genes.Where(g => g.IdBloqueHorario > 0).Should().OnlyContain(g => g.HorasSemanales == 4.0);
        }

        [Fact]
        public void Fabrica_Sabado4h_AsignaFranjasMananaYTardeDistintas()
        {
            // Arrange (Fase 1292.a / Fase 1299): Aula 4h con ventana JUE-SAB donde sábado tiene 2 ranuras (MANANA y TARDE) en carril 1
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 101, Nombre = "ASIG JUE-VIE", IdPrograma = 1, Semestre = "I", Horas = 48, HorasSemanales = 4 });
            // Fase 1299: segunda asignatura para alcanzar el carril 1 ([6:MANANA, 6:TARDE])
            contexto.Asignaturas.Add(new Asignatura { Id = 102, Nombre = "ASIG SAB", IdPrograma = 1, Semestre = "I", Horas = 48, HorasSemanales = 4 });
            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "JUE-SAB", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 4, DuracionHoras = 4.0, HoraInicio = "18:00", HoraFin = "22:00", Franja = "NOCHE", Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 5, DuracionHoras = 4.0, HoraInicio = "18:00", HoraFin = "22:00", Franja = "NOCHE", Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 3, DiaSemanaNumero = 6, DuracionHoras = 4.0, HoraInicio = "08:00", HoraFin = "12:00", Franja = "MANANA", Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 4, DiaSemanaNumero = 6, DuracionHoras = 4.0, HoraInicio = "13:00", HoraFin = "17:00", Franja = "TARDE", Activo = 1 });

            var sut = new AgFabricaIndividuos();

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: los genes del sábado deben materializarse con franjas distintas (MANANA y TARDE)
            var grupoSab = ind.Genes.Where(g => g.DiaSemana == 6).GroupBy(g => g.IdAsignatura).ToList();
            grupoSab.Should().ContainSingle();
            grupoSab[0].Should().HaveCount(2);
            var franjasSab = grupoSab[0]
                .Select(g => contexto.Bloques.First(b => b.Id == g.IdBloqueHorario).Franja)
                .ToList();
            franjasSab.Should().BeEquivalentTo(new[] { "MANANA", "TARDE" });
        }

        [Fact]
        public void Fabrica_Sabado8h_Posgrado_ConservaFranjaUnica()
        {
            // Arrange (Fase 1292.b): Posgrado 8h en sábado debe conservar franja única MANANA (08:00-17:00)
            var contexto = new AgContexto();
            contexto.IdPrograma = 2;
            contexto.Programas.Add(new Programa { Id = 2, Modalidad = "POSGRADO ESPECIALIZACION" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 1), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Asignaturas.Add(new Asignatura { Id = 201, Nombre = "ASIG POS", IdPrograma = 2, Semestre = "I", Horas = 32, HorasSemanales = 8 });
            contexto.Aulas.Add(new AgAula { Id = 2, IdPrograma = 2, Semestre = "I", Grupo = "A", DiasVentana = "VIE-SAB", HorasDia = 8, Estado = AgEstadoAula.Disponible });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, DuracionHoras = 8.0, HoraInicio = "08:00", HoraFin = "17:00", Franja = "MANANA", Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 6, DiaSemanaNumero = 6, DuracionHoras = 8.0, HoraInicio = "08:00", HoraFin = "17:00", Franja = "MANANA", Activo = 1 });

            var sut = new AgFabricaIndividuos();

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genesSabado = ind.Genes.Where(g => g.DiaSemana == 6).ToList();
            genesSabado.Should().NotBeEmpty();
            genesSabado.Should().OnlyContain(g => g.IdBloqueHorario == 6);
        }

        [Fact]
        public void Fabrica_WhenHabilitacionEnCatalogoSinPoolEfectivo_ShouldClassifyNoCumpleRequisitos()
        {
            // Arrange (Fase 2053): Docente registrado en pool para la asignatura pero no habilitado para el programa/semestre
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            var asig = new Asignatura { Id = 37, Nombre = "Economía", IdPrograma = 1, Semestre = "I" };

            contexto.PoolPorAsignatura[37] = new List<TerceroAsignatura>
            {
                new TerceroAsignatura { Id = 1, IdTercero = 10, IdAsignatura = 37, IdPrograma = 2, Semestre = "V", Activo = 1 }
            };
            contexto.RegistrarDocenteHabilitado(10, 2, 37, "V");

            // Act
            var motivo = AgFabricaIndividuos.ClasificarMotivo(contexto, asig);

            // Assert
            motivo.Should().Be(AgMotivoVacante.NO_CUMPLE_REQUISITOS);
        }

        [Fact]
        public void Fabrica_WhenPoolSoloCentinelaActivo_ShouldClassifySinCandidatos()
        {
            // Arrange (Fase 2057 / Regresión F1996): El único registro en pool es el centinela vacante activo
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdTerceroVacante = 9999;
            var asig = new Asignatura { Id = 38, Nombre = "Finanzas", IdPrograma = 1, Semestre = "I" };

            contexto.PoolPorAsignatura[38] = new List<TerceroAsignatura>
            {
                new TerceroAsignatura { Id = 1, IdTercero = 9999, IdAsignatura = 38, IdPrograma = 1, Semestre = "I", Activo = 1 }
            };

            // Act
            var motivo = AgFabricaIndividuos.ClasificarMotivo(contexto, asig);

            // Assert: No hay candidatos reales en el catálogo -> SIN_CANDIDATOS, no NO_CUMPLE_REQUISITOS
            motivo.Should().Be(AgMotivoVacante.SIN_CANDIDATOS);
        }

        [Fact]
        public void Fabrica_WhenPoolConFilasInactivasReales_ShouldClassifyNoCumpleRequisitos()
        {
            // Arrange (Fase 2057): Hay docentes reales en catálogo pero todos están inactivos
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdTerceroVacante = 9999;
            var asig = new Asignatura { Id = 39, Nombre = "Estadística", IdPrograma = 1, Semestre = "I" };

            contexto.PoolPorAsignatura[39] = new List<TerceroAsignatura>
            {
                new TerceroAsignatura { Id = 1, IdTercero = 50, IdAsignatura = 39, IdPrograma = 1, Semestre = "I", Activo = 0 }
            };

            // Act
            var motivo = AgFabricaIndividuos.ClasificarMotivo(contexto, asig);

            // Assert: Hay docentes en el pool pero no cumplen requisitos de activación -> NO_CUMPLE_REQUISITOS
            motivo.Should().Be(AgMotivoVacante.NO_CUMPLE_REQUISITOS);
        }

        [Fact]
        public void Fabrica_WhenAsignaturaMultiSemestre_ShouldClassifyConSemestreDeAula()
        {
            // Arrange (Fase 2058): Asignatura declarada como "MultiSemestre", pero aula específica para semestre "II"
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            var asig = new Asignatura { Id = 40, Nombre = "Proyecto", IdPrograma = 1, Semestre = "MultiSemestre" };

            // Docente habilitado solo para semestre "II"
            contexto.PoolPorAsignatura[40] = new List<TerceroAsignatura>
            {
                new TerceroAsignatura { Id = 1, IdTercero = 77, IdAsignatura = 40, IdPrograma = 1, Semestre = "II", Activo = 1 }
            };
            contexto.RegistrarDocenteHabilitado(77, 1, 40, "II");

            // Act: Clasificar con semestre de aula "II" -> SIN_DISPONIBILIDAD (porque sí está habilitado para "II")
            var motivoAula = AgFabricaIndividuos.ClasificarMotivo(contexto, asig, "II", 1);
            // Act: Clasificar con semestre "III" -> NO_CUMPLE_REQUISITOS
            var motivoOtro = AgFabricaIndividuos.ClasificarMotivo(contexto, asig, "III", 1);

            // Assert
            motivoAula.Should().Be(AgMotivoVacante.SIN_DISPONIBILIDAD);
            motivoOtro.Should().Be(AgMotivoVacante.NO_CUMPLE_REQUISITOS);
        }

        [Fact]
        public void Fabrica_WhenPatronNoConstruible_ShouldUseMotivoNoDocente()
        {
            // Arrange (Fase 2062): Ventana insuficiente para construir el patrón
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            // Ventana de 1 solo día
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 2, 2), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, DiasVentana = "LUN", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Física", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 1, DuracionHoras = 4, Activo = 1 });

            var sut = new AgFabricaIndividuos();

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: Cuando el patrón no es construible, el gen debe tener motivo no docente (SIN_PLAN_OLEADA), no SIN_DISPONIBILIDAD
            var genesVacantes = ind.Genes.Where(g => g.EsVacante == 1).ToList();
            genesVacantes.Should().NotBeEmpty();
            genesVacantes.Should().OnlyContain(g => g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
        }

        [Fact]
        public void Fabrica_PatronAutomatico_NoBloqueaResiembra()
        {
            // Arrange (Fase 2253 / Fase 2255): Patrón AUTOMATICO no se considera declarado, permitiendo resiembra automática
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "MAR-VIE", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Física", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 1, DiaSemanaNumero = 2, DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 2, DiaSemanaNumero = 3, DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 3, DiaSemanaNumero = 4, DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 4, DiaSemanaNumero = 5, DuracionHoras = 4, Activo = 1 });

            contexto.AulaAsignaturaPorAulaAsig[(1, 10)] = new AgAulaAsignatura
            {
                IdAula = 1,
                IdAsignatura = 10,
                DiasPatron = "2,3",
                OrigenPatron = "AUTOMATICO",
                HorasObjetivo = 64
            };

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: Genera genes válidos sin quedar bloqueado
            ind.Should().NotBeNull();
            ind.Genes.Should().NotBeEmpty();
        }

        [Fact]
        public void CrearAleatorio_VentanaCincoDias_CarrilDos_NuncaProducePatronSingletonCinco()
        {
            // Fase 2403: En 5 días ("1,2,3,4,5"), la tercera asignatura (carril 2) nunca debe tener DiasPatron == "5"
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "1,2,3,4,5", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Asignaturas.Add(new Asignatura { Id = 20, Nombre = "Asig 2", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Asignaturas.Add(new Asignatura { Id = 30, Nombre = "Asig 3", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, DuracionHoras = 4, Activo = 1 });
            }

            var sut = new AgFabricaIndividuos(new Random(42));
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            ind.Should().NotBeNull();
            ind.Genes.Where(g => g.IdAsignatura == 30).All(g => g.DiasPatron != "5").Should().BeTrue();
            ind.Genes.Select(g => g.DiasPatron).Distinct().Should().NotContain("5");
            ind.Genes.Where(g => g.IdAsignatura == 30)
                .Select(g => g.DiaSemana).Distinct().Count()
                .Should().BeGreaterOrEqualTo(2);
        }

        [Fact]
        public void Fabrica_AutomaticaSinAa_NoUsaRanuraSingleton()
        {
            // Fase 2416 / Fase 2419: contexto sin AulasAsignaturas genera asignaturas con al menos 2 días distintos
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "1,2,3,4,5", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Asignaturas.Add(new Asignatura { Id = 20, Nombre = "Asig 2", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            contexto.Asignaturas.Add(new Asignatura { Id = 30, Nombre = "Asig 3", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, DuracionHoras = 4, Activo = 1 });
            }

            var sut = new AgFabricaIndividuos(new Random(42));
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            ind.Should().NotBeNull();
            ind.Genes.Select(g => g.IdAsignatura).Distinct().Should().HaveCount(3);
            ind.Genes.GroupBy(g => g.IdAsignatura)
                .All(grp => grp.Select(g => g.DiaSemana).Distinct().Count() >= 2)
                .Should().BeTrue();
            ind.Genes.Select(g => g.DiasPatron).Distinct().Should().NotContain("5");
            ind.Genes.Should().HaveCount(7);
        }

        [Theory]
        [InlineData("2", "2,3")]
        [InlineData("3", "2,3")]
        [InlineData("4", "1,4,5")]
        public void Fabrica_PatronUnDiaNoResidualSinOrigen_UsaDosTresDias(string patron, string esperado)
        {
            // Fase 2418: patrones {2}, {3}, {4} sin origen declarado adoptan banda sin singleton de 2 o 3 días
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "1,2,3,4,5", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, DuracionHoras = 4, Activo = 1 });
            }
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 1,
                IdAsignatura = 10,
                DiasPatron = patron,
                OrigenPatron = ""
            });

            var sut = new AgFabricaIndividuos(new Random(42));
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            ind.Should().NotBeNull();
            var gen = ind.Genes.FirstOrDefault(g => g.IdAsignatura == 10);
            gen.Should().NotBeNull();
            gen.DiasPatron.Should().Be(esperado);
            ind.Genes.Where(g => g.IdAsignatura == 10)
                .Select(g => g.DiaSemana).Distinct().Count()
                .Should().BeGreaterOrEqualTo(2);
        }

        [Theory]
        [InlineData("1,2,5")]
        [InlineData("1,4,5")]
        public void DiasKDe_PatronResidualTresDias_SeConserva(string patron)
        {
            // Fase 2417 / Fase 2418: patrones residuales de 3 días en ventana 1..5 se conservan íntegros
            AgPlanificadorPatronSemanal.DiasKDe(patron, "1,2,3,4,5", aula: null)
                .Should().Equal(patron.Split(',').Select(int.Parse));
        }

        [Theory]
        [InlineData("5", "LUN-JUE", "1,2,5")]
        [InlineData("1", "MAR-VIE", "1,4,5")]
        public void Fabrica_PatronUnDia_UsaBandaSinSingleton(string patron, string origen, string esperado)
        {
            // Fase 2413: {1} y {5} explícitos con origen respetan su banda canónica sin singleton
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "1,2,3,4,5", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 64, HorasSemanales = 4, IdPrograma = 1 });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, DuracionHoras = 4, Activo = 1 });
            }
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 1,
                IdAsignatura = 10,
                DiasPatron = patron,
                OrigenPatron = origen
            });

            var sut = new AgFabricaIndividuos(new Random(42));
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            ind.Should().NotBeNull();
            var gen = ind.Genes.FirstOrDefault(g => g.IdAsignatura == 10);
            gen.Should().NotBeNull();
            gen.DiasPatron.Should().Be(esperado);
        }

        [Fact]
        public void Fabrica_PlanOleadaConUnDia_ExpandeDiasKyRanurasPatronATresDias()
        {
            // Fase 2440: Si el plan de oleadas vino con 1 día en ventana de 5 días, se expande a 3 días y ranurasPatron se sincroniza
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2026-1", new DateTime(2026, 2, 2), new DateTime(2026, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula { Id = 1, DiasVentana = "1,2,3,4,5", HorasDia = 4, Estado = AgEstadoAula.Disponible };
            contexto.Aulas.Add(aula);
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 32, HorasSemanales = 4, IdPrograma = 1 });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, DuracionHoras = 4, Activo = 1 });
            }
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 1,
                IdAsignatura = 10,
                DiasPatron = "5",
                OrigenPatron = "LUN-JUE"
            });

            var sut = new AgFabricaIndividuos(new Random(42));
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            ind.Should().NotBeNull();
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().NotBeEmpty();
            genes.All(g => g.DiasPatron == "1,2,5").Should().BeTrue();
            genes.Select(g => g.DiaSemana).Distinct().Should().BeSubsetOf(new[] { 1, 2, 5 });
        }

        [Fact]
        public void CrearAleatorio_WhenDosAsignaturasUnDiaEnJueSabConLegado_ShouldNormalizarPrePlanYNoSolaparFechas()
        {
            // Arrange (Fase 2615 / Fase 2616 / Fase 2620):
            // Ventana 4,5,6 (JUE-SAB) con dos asignaturas (32 y 33) con patrón de 1 día ("4" y "5", incluyendo LEGADO).
            // La normalización debe ejecutarse antes de AgPlanificadorOleadas.Construir y conservar planOleada.Sesiones
            // para secuenciarlas en oleadas no solapadas sin choques de fecha (cero R2/R3/R4).
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdSede = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            var aula = new AgAula
            {
                Id = 10,
                IdSede = 1,
                IdPrograma = 1,
                Semestre = "I",
                Grupo = "A",
                DiasVentana = "4,5,6",
                Jornada = "NOCHE",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            };
            contexto.Aulas.Add(aula);

            contexto.Asignaturas.Add(new Asignatura { Id = 32, Nombre = "Asig 32", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 33, Nombre = "Asig 33", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });

            contexto.Bloques.Add(new AgBloqueHorario { Id = 4, DiaSemanaNumero = 4, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 6, DiaSemanaNumero = 6, Franja = "MANANA", HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4, Activo = 1 });

            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 10, IdAsignatura = 32, DiasPatron = "4", OrigenPatron = "LEGADO", OrdenCurricular = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 10, IdAsignatura = 33, DiasPatron = "5", OrigenPatron = "MANUAL", OrdenCurricular = 2 });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            ind.Should().NotBeNull();
            var genes32 = ind.Genes.Where(g => g.IdAsignatura == 32).ToList();
            var genes33 = ind.Genes.Where(g => g.IdAsignatura == 33).ToList();
            genes32.Should().NotBeEmpty();
            genes33.Should().NotBeEmpty();
            genes32.All(g => g.FechasGen.Count > 0 && g.HorasGen > 0).Should().BeTrue();
            genes33.All(g => g.FechasGen.Count > 0 && g.HorasGen > 0).Should().BeTrue();

            var fechasBloques32 = new HashSet<(DateTime Fecha, int Bloque)>(
                genes32.SelectMany(g => g.FechasGen.Select(f => (f.Date, g.IdBloqueHorario))));
            var fechasBloques33 = new HashSet<(DateTime Fecha, int Bloque)>(
                genes33.SelectMany(g => g.FechasGen.Select(f => (f.Date, g.IdBloqueHorario))));

            fechasBloques32.Intersect(fechasBloques33).Should().BeEmpty(
                "la normalización pre-plan y preservación de sesiones fechadas debe secuenciar 32 y 33 sin solape real");
        }

        [Fact]
        public void CrearAleatorio_WhenAsignaturas32EnDia4Y33EnDia6EnJueSab_ShouldNormalizarPrePlanYNoSolaparFechas()
        {
            // Arrange (Fase 2624 #1): 32="4" y 33="6" en JUE-SAB (4,5,6) -> pre-plan normaliza a "4,5" y "5,6" sin solape real
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdSede = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula
            {
                Id = 10,
                IdSede = 1,
                IdPrograma = 1,
                Semestre = "I",
                Grupo = "A",
                DiasVentana = "4,5,6",
                Jornada = "NOCHE",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });

            contexto.Asignaturas.Add(new Asignatura { Id = 32, Nombre = "Asig 32", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 33, Nombre = "Asig 33", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });

            contexto.Bloques.Add(new AgBloqueHorario { Id = 4, DiaSemanaNumero = 4, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 6, DiaSemanaNumero = 6, Franja = "MANANA", HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4, Activo = 1 });

            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 10, IdAsignatura = 32, DiasPatron = "4", OrigenPatron = "MANUAL", OrdenCurricular = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 10, IdAsignatura = 33, DiasPatron = "6", OrigenPatron = "MANUAL", OrdenCurricular = 2 });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes32 = ind.Genes.Where(g => g.IdAsignatura == 32).ToList();
            var genes33 = ind.Genes.Where(g => g.IdAsignatura == 33).ToList();
            genes32.Should().NotBeEmpty();
            genes33.Should().NotBeEmpty();
            genes32.All(g => g.FechasGen.Count > 0 && g.HorasGen > 0).Should().BeTrue();
            genes33.All(g => g.FechasGen.Count > 0 && g.HorasGen > 0).Should().BeTrue();

            var ocup32 = new HashSet<(DateTime Fecha, int Bloque)>(
                genes32.SelectMany(g => g.FechasGen.Select(f => (f.Date, g.IdBloqueHorario))));
            var ocup33 = new HashSet<(DateTime Fecha, int Bloque)>(
                genes33.SelectMany(g => g.FechasGen.Select(f => (f.Date, g.IdBloqueHorario))));

            ocup32.Intersect(ocup33).Should().BeEmpty();
        }

        [Fact]
        public void CrearAleatorio_WhenPlanTieneTresRanurasYSoloDosConSesiones_ShouldNoCrearGenFantasmaConCeroFechas()
        {
            // Arrange (Fase 2622 / Fase 2624 #2): banda {1,2,5} tiene 3 ranuras, pero 8h = 2 sesiones -> solo 2 ranuras reciben sesiones.
            // La fábrica debe filtrar RanurasPatron por sesiones reales y no emitir ningún gen fantasma con FechasGen=0 / HorasGen=0.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Corta", Horas = 8, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            }
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "5", OrigenPatron = "LUN-JUE" });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().HaveCount(2);
            genes.Should().OnlyContain(g => g.FechasGen != null && g.FechasGen.Count > 0 && g.HorasGen > 0);
            genes.Sum(g => g.HorasGen).Should().Be(8.0);
        }

        [Fact]
        public void CrearAleatorio_WhenPlanFechadoEsSingletonUnDiaUnaRanura_ShouldCuarentenarConSinPlanOleada()
        {
            // Arrange (Fase 2623 / Fase 2624 #3): ventana de 1 solo día ("5") produce plan fechado singleton [5] con 1 ranura.
            // No debe aceptarse silenciosamente ni expandirse tardíamente; debe quedar en cuarentena SIN_PLAN_OLEADA.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Singleton", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "5", OrigenPatron = "MANUAL" });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().NotBeEmpty();
            genes.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.EsVacante == 1
                && g.Estado == AgEstadoGen.Incompleto
                && g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
        }

        [Fact]
        public void CrearAleatorio_WhenPlanTieneDosDiasPeroUnaSolaRanuraFechada_ShouldCuarentenarSinPlanOleada()
        {
            // Arrange (Fase 2626 / Fase 2630 #1): patrón de 2 días ("4,5") pero 4h = 1 sola sesión -> solo 1 ranura fechada.
            // La invariante doble exige >=2 días Y >=2 ranuras fechadas (salvo sábado 6M+6T) -> cuarentena SIN_PLAN_OLEADA.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 10, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "4,5,6", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 32, Nombre = "Asig Una Sesion", Horas = 4, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 4, DiaSemanaNumero = 4, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 6, DiaSemanaNumero = 6, Franja = "MANANA", HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4, Activo = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 10, IdAsignatura = 32, DiasPatron = "4,5", OrigenPatron = "MANUAL" });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes = ind.Genes.Where(g => g.IdAsignatura == 32).ToList();
            genes.Should().NotBeEmpty();
            genes.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.EsVacante == 1
                && g.Estado == AgEstadoGen.Incompleto
                && g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
        }

        [Fact]
        public void CrearAleatorio_WhenFallbackConAgendaLlena_ShouldNoEmitirGenFantasmaConCeroFechas()
        {
            // Arrange (Fase 2627 / Fase 2630 #2): ventana de 1 semana (5 días) sin AulaAsignaturas (aa == null -> ruta fallback en carril de 3 ranuras).
            // Al saturarse agendaOcupacionAula en días 1 y 2, la tercera asignatura no debe emitir genes fantasma con FechasGen=0 / HorasGen=0.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 7), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig 1", Horas = 8, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 20, Nombre = "Asig 2", Horas = 8, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 30, Nombre = "Asig 3", Horas = 4, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            }
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: ningún gen válido puede tener FechasGen vacío ni HorasGen <= 0 y nunca debe inflarse HorasGen
            var genesValidos = ind.Genes.Where(g => g.Estado == AgEstadoGen.Valido).ToList();
            genesValidos.Should().NotBeEmpty();
            genesValidos.Should().OnlyContain(g => g.FechasGen != null && g.FechasGen.Count > 0 && g.HorasGen > 0);
            ind.Genes.Should().OnlyContain(g => Math.Abs(g.HorasGen - g.FechasGen.Count * 4.0) < 0.001,
                "omitir un gen fantasma en fallback no debe inflar HorasGen de otros genes (Fase 2633)");

            var pares = genesValidos.SelectMany(g => g.FechasGen.Select(f => (f.Date, g.IdBloqueHorario))).ToList();
            pares.Should().OnlyHaveUniqueItems();
        }

        [Fact]
        public void CumpleDiasMinimosReales_WhenDosRanurasMismoDiaCuatro_ShouldRechazarYCuandoSabado6M6T_ShouldAceptar()
        {
            // Arrange (Fase 2632 / Fase 2635 #1): dos ranuras el mismo día 4 (4-MANANA y 4-TARDE) NO cumplen 2 días reales;
            // sábado doble franja (6-MANANA y 6-TARDE) sí constituye la única excepción permitida.
            var dosRanurasDia4 = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0)
            };
            var sabadoDobleFranja = new List<AgRanura>
            {
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0)
            };

            // Act & Assert
            AgFabricaIndividuos.CumpleDiasMinimosReales(dosRanurasDia4).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(sabadoDobleFranja).Should().BeTrue();
        }

        [Fact]
        public void CrearAleatorio_WhenPlanSinSesionesFechadasYVentanaUnDia_ShouldCuarentenarSinPlanOleada()
        {
            // Arrange (Fase 2632 / Fase 2635 #2): aula con ventana de 1 solo día ("5") y demanda que excede la ventana
            // (sin sesiones fechadas -> ruta fallback) debe quedar en cuarentena SIN_PLAN_OLEADA y no emitir gen válido de 1 día.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 7), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Fallback Un Dia", Horas = 32, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().NotBeEmpty();
            genes.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.EsVacante == 1
                && g.Estado == AgEstadoGen.Incompleto
                && g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
        }

        [Fact]
        public void OcupaEnAgenda_WhenManana0812YContinua1014_ShouldBloquearPorIntervaloYPermitirTarde1317()
        {
            // Arrange (Fase 2634 / Fase 2635 #4): agenda con MANANA 08:00-12:00 el 2027-02-11
            var fecha = new DateTime(2027, 2, 11);
            var agenda = new HashSet<(DateTime Fecha, TimeSpan Inicio, TimeSpan Fin, string Franja)>
            {
                (fecha, TimeSpan.FromHours(8), TimeSpan.FromHours(12), "MANANA")
            };
            var bloqueContinua = new AgBloqueHorario { Id = 2, DiaSemanaNumero = 4, Franja = "CONTINUA", HoraInicio = "10:00", HoraFin = "14:00", DuracionHoras = 4, Activo = 1 };
            var bloqueTarde = new AgBloqueHorario { Id = 3, DiaSemanaNumero = 4, Franja = "TARDE", HoraInicio = "13:00", HoraFin = "17:00", DuracionHoras = 4, Activo = 1 };

            // Act & Assert
            AgFabricaIndividuos.OcupaEnAgenda(agenda, fecha, bloqueContinua, "CONTINUA").Should().BeTrue();
            AgFabricaIndividuos.OcupaEnAgenda(agenda, fecha, bloqueTarde, "TARDE").Should().BeFalse();
        }

        [Fact]
        public void CumpleDiasMinimosReales_WhenDiasKUnDiaConRanurasIncoherentes_ShouldRechazarYCuandoSabado6M6TCoherente_ShouldAceptar()
        {
            // Arrange (Fase 2637 / Fase 2640 #1): diasK="5" con ranuras en día 4 o en días 4,5 es incoherente -> false;
            // diasK="6" con 6-MANANA y 6-TARDE es coherente -> true.
            var ranurasDia4Doble = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0)
            };
            var ranurasDias45 = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var ranurasSabado6M6T = new List<AgRanura>
            {
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0)
            };

            // Act & Assert
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 5 }, ranurasDia4Doble).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 5 }, ranurasDias45).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 6 }, ranurasSabado6M6T).Should().BeTrue();
        }

        [Fact]
        public void CrearAleatorio_WhenPlanSingletonUnaSesionYTotal16h_ShouldNoInflarHorasGenA16()
        {
            // Arrange (Fase 2638 / Fase 2640 #2): ventana de 1 semana con aula de 1 solo día ("5") y totalHoras=16.
            // El gen queda cuarentenado con 1 sesión real (4h); el ajuste I1 NO debe inflar HorasGen a 16h.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 7), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Singleton 16h", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "5", OrigenPatron = "MANUAL" });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: cuarentena SIN_PLAN_OLEADA limpia FechasGen/HorasGen a 0 (nunca inflado a 16h) conservando TotalHorasAsignatura (Fase 2638 / Fase 2649)
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().ContainSingle();
            genes[0].Estado.Should().Be(AgEstadoGen.Incompleto);
            genes[0].MotivoVacante.Should().Be(AgMotivoVacante.SIN_PLAN_OLEADA.Codigo());
            genes[0].FechasGen.Should().BeEmpty();
            genes[0].HorasGen.Should().Be(0.0);
            genes[0].TotalHorasAsignatura.Should().Be(16.0);
        }

        [Fact]
        public void CumpleDiasMinimosReales_WhenDosRanurasIdenticasSabadoManana_ShouldRechazarYConMananaYTarde_ShouldAceptar()
        {
            // Arrange (Fase 2639 / Fase 2640 #3 y #4): dos entradas idénticas 6-MANANA NO cumplen 6M+6T;
            // 6-MANANA + 6-TARDE con Horas > 0 sí cumplen.
            var sabadoDuplicado = new List<AgRanura>
            {
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0)
            };
            var sabadoValido = new List<AgRanura>
            {
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0)
            };

            // Act & Assert
            AgFabricaIndividuos.CumpleDiasMinimosReales(sabadoDuplicado).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(sabadoValido).Should().BeTrue();
        }

        [Fact]
        public void CumpleDiasMinimosReales_WhenIgualdadExactaDeConjuntosYDominioVentana_ShouldValidarTodosLosCasos()
        {
            // Arrange (Fases 2642, 2643, 2644, 2645 #1-#5): igualdad exacta diasK == diasRanuras, ISO [1..7] y ventana del aula
            var ranuras6M6T = new List<AgRanura>
            {
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0)
            };
            var ranuras45 = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var ranuras46 = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0)
            };
            var ventanaJueSab = new List<int> { 4, 5, 6 };
            var ventanaLunMie = new List<int> { 1, 2, 3 };

            // Act & Assert
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 6, 7 }, ranuras6M6T).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 6 }, ranuras6M6T, ventanaJueSab).Should().BeTrue();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 4, 9 }, ranuras45, ventanaJueSab).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 4, 5 }, ranuras45, ventanaJueSab).Should().BeTrue();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 4, 5 }, ranuras46, ventanaJueSab).Should().BeFalse();
            AgFabricaIndividuos.CumpleDiasMinimosReales(new List<int> { 4, 5 }, ranuras45, ventanaLunMie).Should().BeFalse();
        }

        [Fact]
        public void OcupaEnAgenda_WhenMismaEtiquetaMananaConIntervalosDisjuntos_ShouldNoBloquear()
        {
            // Arrange (Fase 2648 / Fase 2650 #4): ocupado MANANA 08:00-12:00; consulta MANANA 13:00-17:00 -> disjunto (false)
            var fecha = new DateTime(2027, 2, 11);
            var agenda = new HashSet<(DateTime Fecha, TimeSpan Inicio, TimeSpan Fin, string Franja)>
            {
                (fecha, TimeSpan.FromHours(8), TimeSpan.FromHours(12), "MANANA")
            };
            var bloqueMananaTardio = new AgBloqueHorario { Id = 2, DiaSemanaNumero = 4, Franja = "MANANA", HoraInicio = "13:00", HoraFin = "17:00", DuracionHoras = 4, Activo = 1 };

            // Act & Assert
            AgFabricaIndividuos.OcupaEnAgenda(agenda, fecha, bloqueMananaTardio, "MANANA").Should().BeFalse();
        }

        [Fact]
        public void CrearAleatorio_WhenFallbackConPatronFueraDeVentana_ShouldCuarentenarConFechasVaciasYHorasCero()
        {
            // Arrange (Fase 2647 / Fase 2649 / Fase 2650 #3 y #5):
            // 1) CumpleDiasMinimosReales rechaza explícitamente un patrón con día fuera de ventana ("4,6" en ventana "4,5").
            // 2) En ruta fallback con ventana insuficiente de 1 día ("5"), la validación conjunta cuarentena limpiando FechasGen y HorasGen.
            var ranurasFuera = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(6, AgFranjaJornada.NOCHE, 4.0)
            };
            AgFabricaIndividuos.CumpleDiasMinimosReales(new[] { 4, 6 }, ranurasFuera, new[] { 4, 5 }).Should().BeFalse();

            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 6, 30), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Ventana Insuficiente", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Bloques.Add(new AgBloqueHorario { Id = 5, DiaSemanaNumero = 5, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, DiasPatron = "5", OrigenPatron = "MANUAL" });
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().NotBeEmpty();
            genes.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.EsVacante == 1
                && g.Estado == AgEstadoGen.Incompleto
                && g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo()
                && g.FechasGen.Count == 0
                && g.HorasGen == 0.0
                && g.TotalHorasAsignatura == 16.0);
        }

        [Fact]
        public void CrearAleatorio_WhenFallbackConSesionConservadaEnMismaAula_ShouldNoAsignarFechaOcupada()
        {
            // Arrange (Fase 2653 / Fase 2655 #2): aula de 5 días sin AulaAsignaturas (ruta fallback al reemplazar banda de 3 ranuras)
            // con 24h (6 sesiones >= 2 semanas) y sesión conservada el lunes 2027-02-01 18:00-22:00 -> el fallback debe omitir 2027-02-01
            // y asignar fechas válidas posteriores (ej. lunes 2027-02-08).
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdSede = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 28), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdSede = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Fallback", Horas = 24, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            }

            var fechaConservada = new DateTime(2027, 2, 1); // Lunes
            var clave = new AgClaveRelacionCobertura(1, "SUB1", 1, 1, 1, 1, 99, "I", "A", "PRESENCIAL");
            contexto.SesionesConservadas = new List<AgSesionCobertura>
            {
                new AgSesionCobertura(clave, "CONSERVADA", 1, 100, fechaConservada, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0)
            };
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: ningún gen válido de la asignatura 10 puede tomar el lunes 2027-02-01 ocupado por la sesión conservada
            var genesValidos = ind.Genes.Where(g => g.IdAsignatura == 10 && g.Estado == AgEstadoGen.Valido).ToList();
            genesValidos.Should().NotBeEmpty();
            genesValidos.SelectMany(g => g.FechasGen).Should().NotContain(fechaConservada);
        }

        [Fact]
        public void CrearAleatorio_WhenFallbackOmiteGenParcialPorAgendaSaturada_ShouldLimpiarFechasYHorasDeTodosLosGenesDeLaAsignatura()
        {
            // Arrange (Fase 2649 / Fase 2655 #4): ventana de 1 semana (2027-02-01..2027-02-07) con lunes ocupado por sesión conservada
            // y martes libre. En ruta fallback (aa == null, 5 días), lunes queda sin fechas (huboGenOmitido=true) y martes sí tendría 1 fecha;
            // la cuarentena por huboGenOmitido debe limpiar FechasGen=[] y HorasGen=0 en TODOS los genes emitidos de la asignatura.
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdSede = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 7), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdSede = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Parcial Omitida", Horas = 12, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            for (int d = 1; d <= 5; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            }

            var fechaLunes = new DateTime(2027, 2, 1);
            var clave = new AgClaveRelacionCobertura(1, "SUB1", 1, 1, 1, 1, 99, "I", "A", "PRESENCIAL");
            contexto.SesionesConservadas = new List<AgSesionCobertura>
            {
                new AgSesionCobertura(clave, "CONSERVADA", 1, 100, fechaLunes, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0)
            };
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: todos los genes emitidos para la asignatura 10 están cuarentenados con FechasGen vacío y HorasGen == 0
            var genes = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genes.Should().NotBeEmpty();
            genes.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.Estado == AgEstadoGen.Incompleto
                && g.MotivoVacante == AgMotivoVacante.SIN_PLAN_OLEADA.Codigo()
                && g.FechasGen.Count == 0
                && g.HorasGen == 0.0);
        }

        [Fact]
        public void CrearAleatorio_WhenHuboGenOmitidoCuarentenaGenes_ShouldLiberarSusFechasParaAsignaturaPosterior()
        {
            // Arrange (Fase 2657 / Fase 2659 #1): ventana de 2 semanas (2027-02-01..2027-02-14) en DiasVentana="1,2,3,4,5,6,7" (56h).
            // Demanda total = 8 + 20 + 20 = 48h <= 56h (planRes exitoso con Asig 5 en Planes y Asig 10/20 en Infactibles -> fallback).
            // - Sesiones conservadas ocupan ambos lunes (02-01 y 02-08).
            // - Asig 10 (20h, patrón 1,2, fallback) falla el lunes por conservadas (huboGenOmitido=true), cuarentena sus genes
            //   parciales de los martes (02-02 y 02-09) y reconstruye agendaOcupacionAula liberando ambos martes.
            // - Asig 20 (20h, patrón 2,3, fallback posterior) debe poder tomar los martes liberados (02-02, 02-09) y miércoles (02-03, 02-10).
            var contexto = new AgContexto();
            contexto.IdPrograma = 1;
            contexto.IdSede = 1;
            contexto.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
            contexto.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 14), AgOrigenVentana.Presencial).Value;

            contexto.Aulas.Add(new AgAula { Id = 1, IdSede = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5,6,7", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
            contexto.Asignaturas.Add(new Asignatura { Id = 5, Nombre = "Asig Planificada Valida", Horas = 8, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Cuarentenada", Horas = 20, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.Asignaturas.Add(new Asignatura { Id = 20, Nombre = "Asig Posterior", Horas = 20, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 5, OrdenCurricular = 0, DiasPatron = "5,6", OrigenPatron = "MANUAL" });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, OrdenCurricular = 1, DiasPatron = "1,2", OrigenPatron = "MANUAL" });
            contexto.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 20, OrdenCurricular = 2, DiasPatron = "2,3", OrigenPatron = "MANUAL" });
            for (int d = 1; d <= 7; d++)
            {
                contexto.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
            }

            var fechaLunes1 = new DateTime(2027, 2, 1);
            var fechaLunes2 = new DateTime(2027, 2, 8);
            var fechaMartes1 = new DateTime(2027, 2, 2);
            var fechaMiercoles1 = new DateTime(2027, 2, 3);
            var clave = new AgClaveRelacionCobertura(1, "SUB1", 1, 1, 1, 1, 99, "I", "A", "PRESENCIAL");
            contexto.SesionesConservadas = new List<AgSesionCobertura>
            {
                new AgSesionCobertura(clave, "CONSERVADA", 1, 100, fechaLunes1, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0),
                new AgSesionCobertura(clave, "CONSERVADA", 2, 100, fechaLunes2, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0)
            };
            contexto.ConstruirIndices();

            var sut = new AgFabricaIndividuos(new Random(42));

            // Act
            var ind = sut.CrearAleatorio(contexto, 1, 0);

            // Assert: Asig 10 cuarentenada sin fechas; Asig 20 ocupa martes 2027-02-02 (liberado) y miércoles 2027-02-03
            var genesAsig10 = ind.Genes.Where(g => g.IdAsignatura == 10).ToList();
            genesAsig10.Should().NotBeEmpty();
            genesAsig10.Should().OnlyContain(g =>
                g.IdBloqueHorario == 0
                && g.Estado == AgEstadoGen.Incompleto
                && g.FechasGen.Count == 0
                && g.HorasGen == 0.0);

            var genesAsig20 = ind.Genes.Where(g => g.IdAsignatura == 20 && g.Estado == AgEstadoGen.Valido).ToList();
            genesAsig20.Should().HaveCount(2);
            genesAsig20.SelectMany(g => g.FechasGen).Should().Contain(fechaMartes1);
            genesAsig20.SelectMany(g => g.FechasGen).Should().Contain(fechaMiercoles1);
        }

        [Fact]
        public void CrearAleatorio_WhenHuboGenOmitidoReconstruyeAgenda_ShouldConservarGenesValidosPreviosYSesionesConservadas()
        {
            // Arrange (Fase 2657 / Fase 2659 #2): ventana de 2 semanas (2027-02-01..2027-02-14) en DiasVentana="1,2,3,4,5,6,7" (56h).
            // Escenario A (preservación de genes válidos previos): Asig 5 (16h, 3,4) ocupa ambos mié/jue; Asig 10 (20h, 1,2) dispara
            // reconstrucción por lunes conservados; Asig 20 (20h, 3,4) no debe invadir las fechas de Asig 5 (demanda 16+20+20=56h <= 56h).
            // Escenario B (preservación de conservadas): tras reconstruir por Asig 10 (20h, 1,2), Asig 30 (20h, 1,2) sigue bloqueada en lunes.
            var fechaLunes1 = new DateTime(2027, 2, 1);
            var fechaLunes2 = new DateTime(2027, 2, 8);
            var fechaMiercoles1 = new DateTime(2027, 2, 3);
            var fechaJueves1 = new DateTime(2027, 2, 4);
            var clave = new AgClaveRelacionCobertura(1, "SUB1", 1, 1, 1, 1, 99, "I", "A", "PRESENCIAL");

            AgContexto CrearContextoBaseReconstruccion()
            {
                var ctx = new AgContexto();
                ctx.IdPrograma = 1;
                ctx.IdSede = 1;
                ctx.Programas.Add(new Programa { Id = 1, Modalidad = "PREGRADO PRESENCIAL" });
                ctx.Ventana = VentanaSemestre.Crear(1, "2027-1", new DateTime(2027, 2, 1), new DateTime(2027, 2, 14), AgOrigenVentana.Presencial).Value;
                ctx.Aulas.Add(new AgAula { Id = 1, IdSede = 1, IdPrograma = 1, Semestre = "I", Grupo = "A", DiasVentana = "1,2,3,4,5,6,7", Jornada = "NOCHE", HorasDia = 4, Estado = AgEstadoAula.Disponible });
                for (int d = 1; d <= 7; d++)
                {
                    ctx.Bloques.Add(new AgBloqueHorario { Id = d, DiaSemanaNumero = d, Franja = "NOCHE", HoraInicio = "18:00", HoraFin = "22:00", DuracionHoras = 4, Activo = 1 });
                }
                ctx.SesionesConservadas = new List<AgSesionCobertura>
                {
                    new AgSesionCobertura(clave, "CONSERVADA", 1, 100, fechaLunes1, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0),
                    new AgSesionCobertura(clave, "CONSERVADA", 2, 100, fechaLunes2, TimeSpan.FromHours(18), TimeSpan.FromHours(22), 4.0)
                };
                return ctx;
            }

            // Escenario A: preservar genes válidos previos (Asig 5 16h en mié/jue -> Asig 20 12h con 4,5 queda bloqueada en ambos jueves)
            var ctxPrevios = CrearContextoBaseReconstruccion();
            ctxPrevios.Asignaturas.Add(new Asignatura { Id = 5, Nombre = "Asig Previa Valida", Horas = 16, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxPrevios.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Disparadora", Horas = 20, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxPrevios.Asignaturas.Add(new Asignatura { Id = 20, Nombre = "Asig Choque Previa", Horas = 12, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxPrevios.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 5, OrdenCurricular = 0, DiasPatron = "3,4", OrigenPatron = "MANUAL" });
            ctxPrevios.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, OrdenCurricular = 1, DiasPatron = "1,2", OrigenPatron = "MANUAL" });
            ctxPrevios.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 20, OrdenCurricular = 2, DiasPatron = "4,5", OrigenPatron = "MANUAL" });
            ctxPrevios.ConstruirIndices();

            // Escenario B: preservar sesiones conservadas (lunes 02-01 y 02-08)
            var ctxConservadas = CrearContextoBaseReconstruccion();
            ctxConservadas.Asignaturas.Add(new Asignatura { Id = 5, Nombre = "Asig Planificada Base", Horas = 8, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxConservadas.Asignaturas.Add(new Asignatura { Id = 10, Nombre = "Asig Disparadora", Horas = 20, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxConservadas.Asignaturas.Add(new Asignatura { Id = 30, Nombre = "Asig Choque Conservada", Horas = 20, HorasSemanales = 4, IdPrograma = 1, Semestre = "I" });
            ctxConservadas.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 5, OrdenCurricular = 0, DiasPatron = "5,6", OrigenPatron = "MANUAL" });
            ctxConservadas.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 10, OrdenCurricular = 1, DiasPatron = "1,2", OrigenPatron = "MANUAL" });
            ctxConservadas.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 1, IdAsignatura = 30, OrdenCurricular = 2, DiasPatron = "1,2", OrigenPatron = "MANUAL" });
            ctxConservadas.ConstruirIndices();

            // Act
            var indPrevios = new AgFabricaIndividuos(new Random(42)).CrearAleatorio(ctxPrevios, 1, 0);
            var indConservadas = new AgFabricaIndividuos(new Random(42)).CrearAleatorio(ctxConservadas, 1, 0);

            // Assert A: Asig 5 conserva sus fechas válidas; Asig 20 no invade mié/jue ocupados por Asig 5
            var genesAsig5 = indPrevios.Genes.Where(g => g.IdAsignatura == 5 && g.Estado == AgEstadoGen.Valido).ToList();
            genesAsig5.Should().HaveCount(2);
            genesAsig5.SelectMany(g => g.FechasGen).Should().Contain(fechaMiercoles1);
            genesAsig5.SelectMany(g => g.FechasGen).Should().Contain(fechaJueves1);
            indPrevios.Genes.Where(g => g.IdAsignatura == 20 && g.Estado == AgEstadoGen.Valido).Should().BeEmpty();

            // Assert B: tras reconstrucción por Asig 10, Asig 30 sigue bloqueada por los lunes conservados
            indConservadas.Genes.Where(g => g.IdAsignatura == 30 && g.Estado == AgEstadoGen.Valido).Should().BeEmpty();
            indConservadas.Genes.Where(g => g.IdAsignatura == 30).SelectMany(g => g.FechasGen).Should().NotContain(fechaLunes1);
            indConservadas.Genes.Where(g => g.IdAsignatura == 30).SelectMany(g => g.FechasGen).Should().NotContain(fechaLunes2);
        }
    }
}
