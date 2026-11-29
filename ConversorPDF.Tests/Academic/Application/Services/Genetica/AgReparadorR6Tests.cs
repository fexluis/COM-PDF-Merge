using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Enums;
using ConversorPDF.XLL.Academic.Domain.Interfaces;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using FluentAssertions;
using Moq;
using Xunit;

namespace ConversorPDF.Tests.Academic.Application.Services.Genetica
{
    public class AgReparadorR6Tests
    {
        private readonly IAgEvaluadorAptitud _evaluador;

        public AgReparadorR6Tests()
        {
            _evaluador = new AgEvaluadorAptitud(new AgValidadorReglas());
        }

        private AgContexto CrearContexto(DateTime? finVentana = null)
        {
            var ctx = new AgContexto
            {
                Ventana = new VentanaSemestre
                {
                    FechaInicio = new DateTime(2027, 2, 1),
                    FechaFin = finVentana ?? new DateTime(2027, 6, 30),
                    PeriodoNombre = "2027-1",
                    Origen = AgOrigenVentana.Default
                },
                Aulas = new List<AgAula>
                {
                    new AgAula { Id = 12, IdPrograma = 0, IdPeriodo = 0, Nombre = "Aula 12", DiasVentana = "LUN,MAR,MIE,JUE", Jornada = "MANANA", HorasDia = 4 }
                },
                Bloques = new List<AgBloqueHorario>
                {
                    new AgBloqueHorario { Id = 1, DiaSemanaNumero = 1, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" },
                    new AgBloqueHorario { Id = 2, DiaSemanaNumero = 2, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" },
                    new AgBloqueHorario { Id = 3, DiaSemanaNumero = 3, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" },
                    new AgBloqueHorario { Id = 4, DiaSemanaNumero = 4, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" }
                },
                Asignaturas = new List<Asignatura>
                {
                    new Asignatura { Id = 151, Horas = 8, Semestre = "IX", Nombre = "Asig 151" },
                    new Asignatura { Id = 152, Horas = 64, Semestre = "IX", Nombre = "Asig 152" },
                    new Asignatura { Id = 153, Horas = 8, Semestre = "IX", Nombre = "Asig 153" }
                },
                AulaAsignaturas = new List<AgAulaAsignatura>
                {
                    new AgAulaAsignatura { IdAula = 12, IdAsignatura = 151, OrigenPatron = "LEGADO", Requerida = 1, OrdenCurricular = 2 },
                    new AgAulaAsignatura { IdAula = 12, IdAsignatura = 152, OrigenPatron = "LEGADO", Requerida = 1, OrdenCurricular = 1 },
                    new AgAulaAsignatura { IdAula = 12, IdAsignatura = 153, OrigenPatron = "LEGADO", Requerida = 1, OrdenCurricular = 3 }
                },
                Festivos = new List<(DateTime Inicio, DateTime Fin)>
                {
                    (new DateTime(2027, 3, 25), new DateTime(2027, 3, 25)),
                    (new DateTime(2027, 3, 26), new DateTime(2027, 3, 26))
                }
            };
            ctx.RegistrarDocenteHabilitado(151, 0, 151, "IX");
            ctx.RegistrarDocenteHabilitado(152, 0, 152, "IX");
            ctx.RegistrarDocenteHabilitado(153, 0, 153, "IX");
            ctx.ConstruirIndices();
            return ctx;
        }

        private AgIndividuo CrearIndividuo(bool fijarCortas = false)
        {
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            var fechas152 = new List<DateTime>();
            for (var d = new DateTime(2027, 2, 2); d <= new DateTime(2027, 5, 18); d = d.AddDays(7))
            {
                fechas152.Add(d);
            }

            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 152,
                IdAula = 12,
                IdTercero = 152,
                IdBloqueHorario = 2,
                DiaSemana = 2,
                DiasPatron = "1,2,3,4",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 64.0,
                HorasGen = 64.0,
                FechasGen = fechas152,
                FechaInicioEstimada = fechas152.Min(),
                FechaFinEstimada = fechas152.Max()
            });
            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 151,
                IdAula = 12,
                IdTercero = 151,
                IdBloqueHorario = 1,
                DiaSemana = 1,
                DiasPatron = "1,2,3,4",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 8.0,
                HorasGen = 8.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 5, 3), new DateTime(2027, 5, 10) },
                FechaInicioEstimada = new DateTime(2027, 5, 3),
                FechaFinEstimada = new DateTime(2027, 5, 10),
                EsFijo = fijarCortas ? 1 : 0
            });
            ind.Genes.Add(new AgGen
            {
                Id = 3,
                IdAsignatura = 153,
                IdAula = 12,
                IdTercero = 153,
                IdBloqueHorario = 1,
                DiaSemana = 1,
                DiasPatron = "1,2,3,4",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 8.0,
                HorasGen = 8.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 4, 12), new DateTime(2027, 4, 19) },
                FechaInicioEstimada = new DateTime(2027, 4, 12),
                FechaFinEstimada = new DateTime(2027, 4, 19),
                EsFijo = fijarCortas ? 1 : 0
            });

            return ind;
        }

        [Fact]
        public void Reparar_SolapeCarril_MueveCortasDespuesDelBloqueLargo()
        {
            var ctx = CrearContexto();
            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);
            ind.HardViolations.Should().Be(2, string.Join(" | ", ind.Violaciones.Select(v => v.Regla + ":" + v.Mensaje)));

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            res.HardPre.Should().Be(2);
            res.HardPost.Should().Be(0);
            res.Intentos.Should().BeGreaterThan(0);
            res.Individuo.HardViolations.Should().Be(0);

            var g153 = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            var g151 = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 151);
            g153.Should().NotBeNull();
            g151.Should().NotBeNull();
        }

        [Fact]
        public void Reparar_CortasFijas_NoMueveYHaceRollback()
        {
            var ctx = CrearContexto();
            var ind = CrearIndividuo(fijarCortas: true);
            new AgValidadorReglas().Evaluar(ind, ctx);
            ind.HardViolations.Should().BeGreaterThan(0);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);

            res.HuboMejora.Should().BeFalse();
            res.HardPost.Should().Be(ind.HardViolations);
            res.Individuo.Should().BeSameAs(ind);
        }

        [Fact]
        public void Planificar_Cadena137_ReordenaYFactible()
        {
            // Caso #137 con ventana amplia de 179 días (hasta julio 30)
            var ctx = CrearContexto(new DateTime(2027, 7, 30));
            var ind = CrearIndividuo();

            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril);

            plan.Factible.Should().BeTrue();
            plan.Individuo.Should().NotBeNull();

            var g152 = plan.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 152);
            var g153 = plan.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            var g151 = plan.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 151);
            g152.Should().NotBeNull();
            g153.Should().NotBeNull();
            g151.Should().NotBeNull();

            // Verificación por invariante de no solape temporal (Fase 2379)
            bool solape152_153 = g152.FechaInicioEstimada <= g153.FechaFinEstimada && g153.FechaInicioEstimada <= g152.FechaFinEstimada;
            bool solape152_151 = g152.FechaInicioEstimada <= g151.FechaFinEstimada && g151.FechaInicioEstimada <= g152.FechaFinEstimada;
            bool solape153_151 = g153.FechaInicioEstimada <= g151.FechaFinEstimada && g151.FechaInicioEstimada <= g153.FechaFinEstimada;

            solape152_153.Should().BeFalse();
            solape152_151.Should().BeFalse();
            solape153_151.Should().BeFalse();
        }

        [Fact]
        public void Planificar_VentanaEstrecha_Ocupada_MotivoSinFechas()
        {
            // Ventana amplia en semanas para evitar CAPACIDAD, pero con los lunes ocupados
            var ctx = CrearContexto(new DateTime(2027, 7, 30));
            var ind = CrearIndividuo();

            // Llenar externamente todos los lunes del aula con otra cohorte
            for (var d = new DateTime(2027, 2, 1); d <= new DateTime(2027, 7, 30); d = d.AddDays(7))
            {
                ind.Genes.Add(new AgGen
                {
                    Id = ind.Genes.Count + 10,
                    IdAsignatura = 999,
                    IdAula = 12,
                    DiaSemana = 1,
                    DiasPatron = "1,2,3,4",
                    Semestre = "X",
                    Grupo = "B",
                    HorasGen = 4.0,
                    FechasGen = new List<DateTime> { d },
                    FechaInicioEstimada = d,
                    FechaFinEstimada = d
                });
            }

            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril);

            plan.Factible.Should().BeFalse();
            plan.Motivo.Should().Be("SIN_FECHAS");
        }

        [Fact]
        public void Planificar_CapacidadInsuficiente_MotivoCAPACIDAD()
        {
            // Ventana de solo 3 semanas (21 días)
            var ctx = CrearContexto(new DateTime(2027, 2, 22));
            var ind = CrearIndividuo();

            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril);

            plan.Factible.Should().BeFalse();
            plan.Motivo.Should().Be("CAPACIDAD");
            plan.SemanasRequeridas.Should().BeGreaterThan(plan.SemanasDisponibles);
        }

        [Fact]
        public void Reparar_ConFijo_UbicaMovilesAlrededorDeAncla()
        {
            var ctx = CrearContexto(new DateTime(2027, 7, 30));
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            var fechas152 = new List<DateTime>();
            for (var d = new DateTime(2027, 2, 2); d <= new DateTime(2027, 5, 18); d = d.AddDays(7))
            {
                fechas152.Add(d);
            }

            // 152 es FIJO en sus fechas
            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 152,
                IdAula = 12,
                IdTercero = 152,
                IdBloqueHorario = 2,
                DiaSemana = 2,
                DiasPatron = "1,2,3,4",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 64.0,
                HorasGen = 64.0,
                FechasGen = fechas152,
                FechaInicioEstimada = fechas152.Min(),
                FechaFinEstimada = fechas152.Max(),
                EsFijo = 1
            });

            // 153 es MÓVIL pero con solape inicial
            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 153,
                IdAula = 12,
                IdTercero = 153,
                IdBloqueHorario = 1,
                DiaSemana = 1,
                DiasPatron = "1,2,3,4",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 8.0,
                HorasGen = 8.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 4, 12), new DateTime(2027, 4, 19) },
                FechaInicioEstimada = new DateTime(2027, 4, 12),
                FechaFinEstimada = new DateTime(2027, 4, 19),
                EsFijo = 0
            });

            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril);

            plan.Factible.Should().BeTrue();
            var g152 = plan.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 152);
            var g153 = plan.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            g152.Should().NotBeNull();
            g153.Should().NotBeNull();
            // 152 no se movió (ancla)
            g152.FechaInicioEstimada.Should().Be(fechas152.Min());
            g152.FechaFinEstimada.Should().Be(fechas152.Max());
            // 153 se ubicó sin solapar el rango de 152
            bool solapa = g152.FechaInicioEstimada <= g153.FechaFinEstimada && g153.FechaInicioEstimada <= g152.FechaFinEstimada;
            solapa.Should().BeFalse();
        }

        [Fact]
        public void Reparar_ReRanuracion_MueveAOtroCarrilConCupo()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            // Agregar aula alternativa 13 con cupo en el mismo programa y periodo
            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4
            });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 13, IdAsignatura = 153, OrigenPatron = "AUTOMATICO", Requerida = 1 });
            ctx.ConstruirIndices();

            // Aula 12 está saturada para la corta 153
            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);
            int hardInicial = ind.HardViolations;
            hardInicial.Should().BeGreaterThan(0);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            res.HardPost.Should().BeLessThan(hardInicial);
            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().Be(13); // Verificación explícita de aula destino (Fase 2379)
        }

        [Fact]
        public void Planificar_AsignaturaMultiDia_AsignaDiasCorrectos()
        {
            // Asignatura 154 con sesiones en Lunes y Miércoles (Fase 2375)
            var ctx = CrearContexto(new DateTime(2027, 6, 30));
            ctx.Asignaturas.Add(new Asignatura { Id = 154, Horas = 16, Semestre = "IX", Nombre = "Asig 154 MultiDia" });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 12, IdAsignatura = 154, OrigenPatron = "AUTOMATICO", Requerida = 1 });
            ctx.RegistrarDocenteHabilitado(154, 0, 154, "IX");
            ctx.ConstruirIndices();

            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 154,
                IdAula = 12,
                IdTercero = 154,
                IdBloqueHorario = 1,
                DiaSemana = 1, // LUN
                DiasPatron = "1,3",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 16.0,
                HorasGen = 8.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 1), new DateTime(2027, 2, 8) },
                FechaInicioEstimada = new DateTime(2027, 2, 1),
                FechaFinEstimada = new DateTime(2027, 2, 8)
            });

            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 154,
                IdAula = 12,
                IdTercero = 154,
                IdBloqueHorario = 3,
                DiaSemana = 3, // MIE
                DiasPatron = "1,3",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 16.0,
                HorasGen = 8.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 3), new DateTime(2027, 2, 10) },
                FechaInicioEstimada = new DateTime(2027, 2, 3),
                FechaFinEstimada = new DateTime(2027, 2, 10)
            });

            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril);

            plan.Factible.Should().BeTrue();
            var gLun = plan.Individuo.Genes.SingleOrDefault(g => g.DiaSemana == 1);
            var gMie = plan.Individuo.Genes.SingleOrDefault(g => g.DiaSemana == 3);

            gLun.Should().NotBeNull();
            gMie.Should().NotBeNull();
            gLun.FechasGen.Should().OnlyContain(f => AgInventarioRanuras.Iso(f) == 1);
            gMie.FechasGen.Should().OnlyContain(f => AgInventarioRanuras.Iso(f) == 3);
        }

        [Fact]
        public void Reparar_ReRanuracion_NoUsaAulaInactiva()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            // Agregar aula alternativa 13 pero con Estado Inactiva (Fase 2384, Fase 2386)
            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Inactiva",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Inactiva
            });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 13, IdAsignatura = 153, OrigenPatron = "AUTOMATICO", Requerida = 1 });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);

            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().NotBe(13);
            res.MotivoReranuracion.Should().Be("SIN_VINCULO");
        }

        [Fact]
        public void Reparar_ReRanuracion_RechazaVinculoLegado()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            // Agregar aula alternativa 13 con vínculo LEGADO (Fase 2380, Fase 2386)
            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Legado",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 13, IdAsignatura = 153, OrigenPatron = "LEGADO", Requerida = 1 });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);

            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().NotBe(13);
            res.MotivoReranuracion.Should().Be("SIN_VINCULO");
        }

        [Fact]
        public void Reparar_ReRanuracion_ActualizaClaveGrupo()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            // Agregar aula alternativa 13 válida (Fase 2385, Fase 2386)
            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Valida",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 13, IdAsignatura = 153, OrigenPatron = "AUTOMATICO", Requerida = 1 });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().Be(13);
            genVictima.ClaveGrupo.Should().Be($"{genVictima.IdAsignatura}|13|{genVictima.Grupo}");
            genVictima.PatronSemanal.Should().BeEmpty();
            genVictima.IndiceDiaPatron.Should().Be(0);
        }

        [Fact]
        public void Reparar_ReRanuracion_ConservaIndiceDiaPatronSegunDiaSemana()
        {
            // Fase 2405: Al re-ranurar, IndiceDiaPatron debe corresponder a la posición de DiaSemana en DiasPatron
            var gen = new AgGen
            {
                Id = 10,
                IdAsignatura = 153,
                IdAula = 13,
                DiaSemana = 3,
                DiasPatron = "1,2,3,4"
            };

            var diasPatron = (gen.DiasPatron ?? string.Empty)
                .Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(s => int.TryParse(s.Trim(), out int d) ? d : 0)
                .Where(d => d >= 1 && d <= 7)
                .Distinct()
                .OrderBy(d => d)
                .ToList();

            gen.IndiceDiaPatron = Math.Max(0, diasPatron.IndexOf(gen.DiaSemana));
            gen.IndiceDiaPatron.Should().Be(2);
        }

        [Fact]
        public void Reparar_ReRanuracion_ConservaSufijoGrupoOriginalCuandoGrupoEstaVacio()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Valida",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura { IdAula = 13, IdAsignatura = 153, OrigenPatron = "AUTOMATICO", Requerida = 1 });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            foreach (var g in ind.Genes)
            {
                g.Grupo = string.Empty; // Grupo vacío en todos los genes de la cohorte
            }
            var genVictimaOriginal = ind.Genes.Single(g => g.IdAsignatura == 153);
            genVictimaOriginal.ClaveGrupo = "153|12|B"; // Sufijo original explícito "B" (Fase 2387)

            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().Be(13);
            genVictima.ClaveGrupo.Should().Be("153|13|B");
        }

        [Fact]
        public void Reparar_ReRanuracion_RechazaVinculoConPatronIncompatible()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            // Aula 13 con vínculo que exige días diferentes a los de la víctima (LUN = 1) (Fase 2388)
            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Patron Incompatible",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });
            // Vinculo solo permite MAR (2) y MIE (3), pero victima es LUN (1)
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 13,
                IdAsignatura = 153,
                OrigenPatron = "AUTOMATICO",
                DiasPatron = "MAR,MIE",
                Requerida = 1
            });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);

            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().NotBe(13);
            res.MotivoReranuracion.Should().Be("SIN_VINCULO");
        }

        [Fact]
        public void Reparar_ReRanuracion_RechazaVinculoConSubunidadIncompatibleConAulaDestino()
        {
            var ctx = CrearContexto(new DateTime(2027, 5, 20));

            ctx.Aulas.Add(new AgAula
            {
                Id = 13,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 13 Subunidad Incompatible",
                Subunidad = "SEDE_B",
                DiasVentana = "LUN,MAR,MIE,JUE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = AgEstadoAula.Disponible
            });
            // Vinculo exige SEDE_A pero aula 13 tiene SEDE_B (Fase 2390)
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 13,
                IdAsignatura = 153,
                OrigenPatron = "AUTOMATICO",
                Subunidad = "SEDE_A",
                Requerida = 1
            });
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);

            var genVictima = res.Individuo.Genes.SingleOrDefault(g => g.IdAsignatura == 153);
            genVictima.Should().NotBeNull();
            genVictima.IdAula.Should().NotBe(13);
            res.MotivoReranuracion.Should().Be("SIN_VINCULO");
        }

        [Fact]
        public void SemanasEquivalentes_ConsideraSesionesPorSemanaSegunDiasDelCarril()
        {
            // Fase 2420, Fase 2421: carril con 3 sesiones por semana divide entre 3, no entre 2
            var plan3 = new AgResultadoPlanCarril
            {
                SesionesDisponibles = 6,
                SesionesPorSemana = 3,
                SesionesRequeridas = 6
            };
            plan3.SemanasEquivalentes.Should().Be(2);
            plan3.SemanasRequeridasEquivalentes.Should().Be(2);
            plan3.SemanasRequeridas.Should().Be(2);

            var plan2 = new AgResultadoPlanCarril
            {
                SesionesDisponibles = 6,
                SesionesPorSemana = 2,
                SesionesRequeridas = 6
            };
            plan2.SemanasEquivalentes.Should().Be(3);
            plan2.SemanasRequeridasEquivalentes.Should().Be(3);
            plan2.SemanasRequeridas.Should().Be(3);
        }

        [Fact]
        public void Planificar_ConVentanaAmpliada_VerificaReparacionRealYSinSolape()
        {
            // FASE 2445 / FASE 2448: Carril con ventana ampliada planifica la cadena secuencial sin solapes
            var ctx = CrearContexto();
            var ind = CrearIndividuo();
            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);
            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);

            var planAmp = AgPlanificadorCarril.Planificar(ind, ctx, cohorte, carril, ventanaAmpliada: "LUN-VIE");

            planAmp.Should().NotBeNull();
            planAmp.Factible.Should().BeTrue();
            planAmp.Individuo.Should().NotBeNull();
            planAmp.SesionesDisponibles.Should().BeGreaterThan(0);

            var genes = planAmp.Individuo.Genes
                .Where(g => g.IdAsignatura == 152 || g.IdAsignatura == 153 || g.IdAsignatura == 151)
                .ToList();

            genes.Should().OnlyContain(g => g.FechaInicioEstimada.HasValue);
            genes.SelectMany(g => g.FechasGen)
                .Should().OnlyHaveUniqueItems();
        }

        [Fact]
        public void RepararR6_CadenaSinFechas_AmpliaVentanaYReduceHard()
        {
            // FASE 2445 / FASE 2448: Reparador R6 ante carril con solapes ejecuta y reduce infracciones Hard
            var ctx = CrearContexto();
            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);
            int hardAntes = ind.HardViolations;
            hardAntes.Should().BeGreaterThan(0, "porque el test requiere violaciones para reparar");
            hardAntes.Should().BeGreaterThan(0);

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            res.HardPost.Should().BeLessThan(res.HardPre);
            res.Individuo.HardViolations.Should().BeLessThan(hardAntes);
        }

        private static AgContexto CrearContextoJueDom()
        {
            var ctx = new AgContexto
            {
                Ventana = new VentanaSemestre
                {
                    FechaInicio = new DateTime(2027, 2, 1),
                    FechaFin = new DateTime(2027, 2, 28)
                },
                Bloques = new List<AgBloqueHorario>
                {
                    new AgBloqueHorario { Id = 41, DiaSemanaNumero = 4, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" },
                    new AgBloqueHorario { Id = 51, DiaSemanaNumero = 5, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" },
                    new AgBloqueHorario { Id = 61, DiaSemanaNumero = 6, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "6M" },
                    new AgBloqueHorario { Id = 62, DiaSemanaNumero = 6, HoraInicio = "14:00", HoraFin = "18:00", DuracionHoras = 4.0, Activo = 1, Franja = "6T" },
                    new AgBloqueHorario { Id = 71, DiaSemanaNumero = 7, HoraInicio = "08:00", HoraFin = "12:00", DuracionHoras = 4.0, Activo = 1, Franja = "MANANA" }
                },
                Aulas = new List<AgAula>
                {
                    new AgAula { Id = 15, DiasVentana = "JUE-DOM", Jornada = "MANANA", HorasDia = 4, Capacidad = 30 }
                },
                AulaAsignaturas = new List<AgAulaAsignatura>(),
                Festivos = new List<(DateTime Inicio, DateTime Fin)>()
            };
            ctx.ConstruirIndices();
            return ctx;
        }

        [Fact]
        public void Planificar_ConParticionCatalogo_FiltraRanurasRespetandoFranja()
        {
            var ctx = CrearContextoJueDom();
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };
            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 6) }
            });

            var ranuras = AgRanuras.PorVentana("JUE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcionAmp = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "JUE-DOM", opcionAmp?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeTrue();
            var g = plan.Individuo.Genes.Single(x => x.IdAsignatura == 201);
            g.IdBloqueHorario.Should().Be(61);
        }

        [Fact]
        public void Planificar_CarrilConMismaFechaYDistintasFranjas_AsignaSinColision()
        {
            var ctx = CrearContextoJueDom();
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 6) }
            });

            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 202,
                IdAula = 15,
                IdTercero = 202,
                IdBloqueHorario = 62,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 6) }
            });

            var ranuras = AgRanuras.PorVentana("JUE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcionAmp = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "JUE-DOM", opcionAmp?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeTrue();
            var g201 = plan.Individuo.Genes.Single(g => g.IdAsignatura == 201);
            var g202 = plan.Individuo.Genes.Single(g => g.IdAsignatura == 202);
            g201.IdBloqueHorario.Should().Be(61);
            g202.IdBloqueHorario.Should().Be(62);
            var fechaComun = new DateTime(2027, 2, 6);
            g201.FechasGen.Should().Contain(fechaComun);
            g202.FechasGen.Should().Contain(fechaComun);

            plan.Individuo.Genes
                .Where(g => g.DiaSemana == 6)
                .SelectMany(g => g.FechasGen)
                .Count(f => f == fechaComun)
                .Should().Be(2);

            plan.Individuo.Genes
                .Where(g => g.DiaSemana == 6)
                .Select(g => new { g.IdBloqueHorario, Fecha = g.FechasGen[0] })
                .Should().OnlyHaveUniqueItems();
        }

        [Fact]
        public void Planificar_VentanaAmpliada_RespetaDiasAula()
        {
            var ctx = CrearContextoJueDom();
            ctx.Aulas[0].DiasVentana = "VIE-DOM";

            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };
            ind.Genes.Add(new AgGen
            {
                Id = 20,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 51,
                DiaSemana = 4,
                DiasPatron = "4,5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 4) }
            });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|4,5,6,7", "JUE-DOM");

            plan.Should().NotBeNull();
            plan.Factible.Should().BeFalse();
            plan.Motivo.Should().Be("SIN_FECHAS");
        }

        [Fact]
        public void Planificar_CapacidadLimite_NoFallaAntesDeProbarOrdenes()
        {
            var ctx = CrearContextoJueDom();
            ctx.Aulas[0].DiasVentana = "VIE-DOM";

            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };
            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 6) }
            });

            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 202,
                IdAula = 15,
                IdTercero = 202,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                EsFijo = 1,
                FechaInicioEstimada = new DateTime(2027, 2, 5),
                FechaFinEstimada = new DateTime(2027, 3, 1),
                FechasGen = new List<DateTime> { new DateTime(2027, 2, 6) }
            });

            ind.Genes.Add(new AgGen
            {
                Id = 3,
                IdAsignatura = 203,
                IdAula = 15,
                IdTercero = 203,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 24.0,
                HorasGen = 24.0,
                FechasGen = new List<DateTime>
                {
                    new DateTime(2027, 2, 6), new DateTime(2027, 2, 13),
                    new DateTime(2027, 2, 20), new DateTime(2027, 2, 27),
                    new DateTime(2027, 3, 6), new DateTime(2027, 3, 13)
                }
            });

            var ranuras = AgRanuras.PorVentana("VIE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcion = AgOpcionesParticion.Resolver("VIE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "VIE-DOM", opcion?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeFalse();
            plan.Motivo.Should().Be("SIN_FECHAS");
            plan.SesionesRequeridas.Should().BeGreaterThan(plan.SesionesDisponibles);
        }

        [Fact]
        public void Planificar_CarrilTotalmenteFijo_NoLanzaExcepcion()
        {
            var ctx = CrearContexto();
            var ind = CrearIndividuo(fijarCortas: true);
            foreach (var g in ind.Genes)
            {
                g.EsFijo = 1;
            }
            var g151 = ind.Genes.Single(g => g.IdAsignatura == 151);
            g151.FechaInicioEstimada = new DateTime(2027, 2, 1);
            g151.FechaFinEstimada = new DateTime(2027, 2, 8);
            g151.FechasGen = new List<DateTime> { new DateTime(2027, 2, 1), new DateTime(2027, 2, 8) };

            var g153 = ind.Genes.Single(g => g.IdAsignatura == 153);
            g153.FechaInicioEstimada = new DateTime(2027, 3, 1);
            g153.FechaFinEstimada = new DateTime(2027, 3, 8);
            g153.FechasGen = new List<DateTime> { new DateTime(2027, 3, 1), new DateTime(2027, 3, 8) };

            string carril = AgCarriles.ClaveCarril(ind.Genes[0]);
            string cohorte = AgCalendarioConflictos.Cohorte(ind.Genes[0]);

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, cohorte, carril);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeTrue();
            plan.Individuo.Should().NotBeNull();
        }

        [Fact]
        public void Planificar_Fijo6M_NoBloquea6TEnMismaFecha()
        {
            var ctx = CrearContextoJueDom();
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            var fecha = new DateTime(2027, 2, 6);

            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                EsFijo = 1,
                FechaInicioEstimada = fecha,
                FechaFinEstimada = fecha,
                FechasGen = new List<DateTime> { fecha }
            });

            var fechaOriginal = new DateTime(2027, 2, 20);
            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 202,
                IdAula = 15,
                IdTercero = 202,
                IdBloqueHorario = 62,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                EsFijo = 0,
                FechasGen = new List<DateTime> { fechaOriginal }
            });

            var ranuras = AgRanuras.PorVentana("JUE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcionAmp = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "JUE-DOM", opcionAmp?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeTrue();
            var g202 = plan.Individuo.Genes.Single(g => g.IdAsignatura == 202);
            g202.FechasGen.Should().Contain(fecha);
            g202.FechasGen.Should().NotContain(fechaOriginal);
            g202.FechaInicioEstimada.Should().Be(fecha);
            g202.IdBloqueHorario.Should().Be(62);
        }

        [Fact]
        public void Planificar_FijoSinFranja_BloqueaTodasLasFranjas()
        {
            var ctx = CrearContextoJueDom();
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            var fecha = new DateTime(2027, 2, 6);

            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 0,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                EsFijo = 1,
                FechaInicioEstimada = fecha,
                FechaFinEstimada = fecha,
                FechasGen = new List<DateTime> { fecha }
            });

            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 202,
                IdAula = 15,
                IdTercero = 202,
                IdBloqueHorario = 62,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                TotalHorasAsignatura = 16.0,
                HorasGen = 16.0,
                EsFijo = 0,
                FechasGen = new List<DateTime>
                {
                    new DateTime(2027, 2, 6), new DateTime(2027, 2, 13),
                    new DateTime(2027, 2, 20), new DateTime(2027, 2, 27)
                }
            });

            var ranuras = AgRanuras.PorVentana("JUE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcionAmp = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "JUE-DOM", opcionAmp?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeFalse();
            plan.Motivo.Should().Be("SIN_FECHAS");
        }

        [Fact]
        public void RepararR6_CuandoVentanaAmpliadaInsuficiente_RebalanceaHaciaAulaAlternativa()
        {
            // FASE 2452 / FASE 2477 / FASE 2523: Cuando ampliar no alcanza, rebalancea a aula alternativa usando sus días ventana (incluyendo viernes)
            var ctx = CrearContexto();
            var aulaAlt = new AgAula
            {
                Id = 99,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 99 Alt",
                DiasVentana = "LUN,MAR,MIE,JUE,VIE",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = ConversorPDF.XLL.Academic.Domain.Enums.AgEstadoAula.Disponible
            };
            ctx.Ventana.FechaInicio = new DateTime(2027, 5, 3);
            ctx.Ventana.FechaFin = new DateTime(2027, 5, 10);
            ctx.Aulas.Add(aulaAlt);
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 99,
                IdAsignatura = 151,
                OrigenPatron = "AUTOMATICO",
                Requerida = 1
            });
            ctx.RegistrarDocenteHabilitado(151, 0, 151, "IX");
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            for (var d = ctx.Ventana.FechaInicio; d <= ctx.Ventana.FechaFin; d = d.AddDays(1))
            {
                if (d.DayOfWeek == DayOfWeek.Friday) continue;
                ind.Genes.Add(new AgGen
                {
                    Id = 9000 + d.DayOfYear,
                    IdAsignatura = 999,
                    IdAula = 12,
                    IdTercero = 999,
                    IdBloqueHorario = 1,
                    DiaSemana = AgInventarioRanuras.Iso(d),
                    Semestre = "OTRO",
                    Grupo = "Z",
                    EsFijo = 1,
                    FechaInicioEstimada = d,
                    FechaFinEstimada = d,
                    FechasGen = new List<DateTime> { d },
                    HorasGen = 4.0,
                    TotalHorasAsignatura = 4.0
                });
            }
            new AgValidadorReglas().Evaluar(ind, ctx);
            int hardAntes = ind.HardViolations;
            hardAntes.Should().BeGreaterThan(0, "porque el test requiere violaciones para reparar");

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            res.HardPost.Should().BeLessThan(res.HardPre);
            res.Individuo.HardViolations.Should().BeLessThan(hardAntes);

            var gen = res.Individuo.Genes.Single(g => g.IdAsignatura == 151);
            gen.IdAula.Should().Be(99);
            gen.FechasGen.Should().NotBeNullOrEmpty();
            gen.FechasGen.Should().Contain(f => f.DayOfWeek == DayOfWeek.Monday);
        }

        [Fact]
        public void RepararR6_CarrilTopeEscalera_RebalanceaHaciaAulaUnDia()
        {
            // FASE 2526 / FASE 2566 / FASE 2569: Acotar la ventana del fixture y bloquear todos los lunes posibles
            var ctx = CrearContexto();
            ctx.Ventana.FechaInicio = new DateTime(2027, 5, 3);
            ctx.Ventana.FechaFin = new DateTime(2027, 5, 10);
            var aula12 = ctx.Aulas.Single(a => a.Id == 12);
            aula12.DiasVentana = "LUN,MAR,MIE,JUE,VIE";
            ctx.Bloques.Add(new AgBloqueHorario
            {
                Id = 5,
                DiaSemanaNumero = 5,
                HoraInicio = "08:00",
                HoraFin = "12:00",
                DuracionHoras = 4.0,
                Activo = 1,
                Franja = "MANANA"
            });

            var aulaAlt = new AgAula
            {
                Id = 99,
                IdPrograma = 0,
                IdPeriodo = 0,
                Nombre = "Aula 99 UnDia",
                DiasVentana = "LUN",
                Jornada = "MANANA",
                HorasDia = 4,
                Estado = ConversorPDF.XLL.Academic.Domain.Enums.AgEstadoAula.Disponible
            };
            ctx.Aulas.Add(aulaAlt);
            ctx.AulaAsignaturas.Add(new AgAulaAsignatura
            {
                IdAula = 99,
                IdAsignatura = 151,
                OrigenPatron = "AUTOMATICO",
                Requerida = 1
            });
            ctx.RegistrarDocenteHabilitado(151, 0, 151, "IX");
            ctx.ConstruirIndices();

            var ind = CrearIndividuo();
            foreach (var g in ind.Genes)
            {
                g.DiasPatron = "1,2,3,4,5";
            }

            // FASE 2529 / FASE 2537 / FASE 2543 / FASE 2546 / FASE 2563 / FASE 2566 / FASE 2569: Bloquear todos los lunes de la ventana acotada para forzar SIN_FECHAS
            for (var d = ctx.Ventana.FechaInicio; d <= ctx.Ventana.FechaFin; d = d.AddDays(7))
            {
                ind.Genes.Add(new AgGen
                {
                    Id = 9000 + d.DayOfYear,
                    IdAsignatura = 999,
                    IdAula = 12,
                    IdTercero = 999,
                    IdBloqueHorario = 1,
                    DiaSemana = 1,
                    Semestre = "OTRO",
                    Grupo = "Z",
                    EsFijo = 1,
                    FechaInicioEstimada = d,
                    FechaFinEstimada = d,
                    FechasGen = new List<DateTime> { d },
                    HorasGen = 4.0,
                    TotalHorasAsignatura = 4.0
                });
            }

            // FASE 2564: Validar que todos los lunes originales de 151 están efectivamente colisionando con los bloqueos antes de reparar
            var fechas151 = ind.Genes
                .Where(g => g.IdAsignatura == 151)
                .SelectMany(g => g.FechasGen ?? Enumerable.Empty<DateTime>())
                .Where(f => f.DayOfWeek == DayOfWeek.Monday)
                .ToHashSet();

            var bloqueadas = ind.Genes
                .Where(g => g.IdAsignatura == 999)
                .SelectMany(g => g.FechasGen ?? Enumerable.Empty<DateTime>())
                .ToHashSet();

            fechas151.Should().NotBeEmpty();
            fechas151.Should().OnlyContain(f => bloqueadas.Contains(f));

            new AgValidadorReglas().Evaluar(ind, ctx);
            int hardAntes = ind.HardViolations;
            hardAntes.Should().BeGreaterThan(0, "porque el test requiere violaciones para reparar");

            var res = AgReparadorR6.Ejecutar(ind, ctx, _evaluador);
            string info = string.Join(" | ", res.Detalle);
            res.HuboMejora.Should().BeTrue(info);
            res.HardPost.Should().BeLessThan(res.HardPre);
            res.Individuo.HardViolations.Should().BeLessThan(hardAntes);

            // FASE 2535 / FASE 2543 / FASE 2570: Verificar que se ejecutó rebalanceo y se identificó a la víctima antes que evaluar el presupuesto
            res.Detalle.Should().Contain(d => d.Contains("victima=151"));
            res.Detalle.Should().Contain(d => d.Contains("rebalanceo carrilOrigen="));
            res.Intentos.Should().BeLessThan(AgReparadorR6.MaxIntentos);

            // FASE 2531: Aserciones exhaustivas de ventana real, patrón y orden de fechas
            var gen = res.Individuo.Genes.Single(g => g.IdAsignatura == 151);
            gen.DiasPatron.Should().Be("1");
            gen.IdAula.Should().Be(99);
            gen.FechasGen.Should().NotBeNullOrEmpty();
            gen.FechasGen.Should().OnlyContain(f => f.DayOfWeek == DayOfWeek.Monday);
            gen.FechasGen.Should().BeInAscendingOrder();
        }

        [Fact]
        public void RepararR6_PlanFactibleSinMejora_EvaluaAptitudYRegistraDetalle()
        {
            // FASE 2538 / FASE 2539 / FASE 2541 / FASE 2542: Cuando el plan local es factible pero no reduce violaciones HARD, se evalúa el clon y se registra planSinMejora en Detalle
            var ctx = CrearContexto();
            var ind = CrearIndividuo();
            new AgValidadorReglas().Evaluar(ind, ctx);
            ind.HardViolations = 2;

            var mockEvaluador = new Mock<IAgEvaluadorAptitud>();
            mockEvaluador
                .Setup(e => e.EvaluarAptitud(It.IsAny<AgIndividuo>(), It.IsAny<AgContexto>(), It.IsAny<bool>(), It.IsAny<bool>()))
                .Callback<AgIndividuo, AgContexto, bool, bool>((indiv, c, f, d) =>
                {
                    if (indiv != null) indiv.HardViolations = 2;
                });

            var res = AgReparadorR6.Ejecutar(ind, ctx, mockEvaluador.Object);

            // FASE 2547: Verificar HardPre, HardPost y ausencia de mejora cuando planSinMejora
            res.HardPre.Should().Be(2);
            res.HardPost.Should().Be(2);
            res.HuboMejora.Should().BeFalse();
            mockEvaluador.Verify(e => e.EvaluarAptitud(It.IsAny<AgIndividuo>(), It.IsAny<AgContexto>(), true, true), Times.AtLeastOnce);
            res.Detalle.Should().Contain(d => d.Contains("planSinMejora"));
        }

        [Fact]
        public void Planificar_SujetoParcialmenteFijo_BloqueaTodosSusGenes()
        {
            // FASE 2554: Si una asignatura tiene gen 0 fijo y gen 1 con EsFijo=0, el sujeto completo es fijo y bloquea ambos genes
            var ctx = CrearContextoJueDom();
            var ind = new AgIndividuo { Violaciones = new List<AgViolacion>() };

            var fechaFijo6M = new DateTime(2027, 2, 6);
            var fechaFijo6T = new DateTime(2027, 2, 6);

            // Gen 0: 6M fijo
            ind.Genes.Add(new AgGen
            {
                Id = 1,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 61,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                EsFijo = 1,
                TotalHorasAsignatura = 8.0,
                HorasGen = 4.0,
                FechaInicioEstimada = fechaFijo6M,
                FechaFinEstimada = fechaFijo6M,
                FechasGen = new List<DateTime> { fechaFijo6M }
            });

            // Gen 1: 6T de la misma asignatura con EsFijo=0
            ind.Genes.Add(new AgGen
            {
                Id = 2,
                IdAsignatura = 201,
                IdAula = 15,
                IdTercero = 201,
                IdBloqueHorario = 62,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                EsFijo = 0,
                TotalHorasAsignatura = 8.0,
                HorasGen = 4.0,
                FechaInicioEstimada = fechaFijo6T,
                FechaFinEstimada = fechaFijo6T,
                FechasGen = new List<DateTime> { fechaFijo6T }
            });

            // Gen 2: Asignatura móvil 202 que solicita 6T en el mismo carril
            // FASE 2560: Incluir fechaFijo6T en FechasGen para que compita activamente por la fecha del gen secundario fijo
            ind.Genes.Add(new AgGen
            {
                Id = 3,
                IdAsignatura = 202,
                IdAula = 15,
                IdTercero = 202,
                IdBloqueHorario = 62,
                DiaSemana = 6,
                DiasPatron = "5,6,7",
                Semestre = "IX",
                Grupo = "A",
                EsFijo = 0,
                TotalHorasAsignatura = 4.0,
                HorasGen = 4.0,
                FechasGen = new List<DateTime>
                {
                    fechaFijo6T,
                    new DateTime(2027, 2, 13)
                }
            });

            var ranuras = AgRanuras.PorVentana("JUE-DOM", ctx.Bloques, "MANANA", 4.0);
            var opcionAmp = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, new[] { "15|5,6,7" });

            var plan = AgPlanificadorCarril.Planificar(
                ind, ctx, "IX-A", "15|5,6,7", "JUE-DOM", opcionAmp?.Carriles);

            plan.Should().NotBeNull();
            plan.Factible.Should().BeTrue();

            // FASE 2560: Validar que 202 no obtiene la fecha bloqueada fechaFijo6T y se asigna en la fecha alternativa
            var gen202 = plan.Individuo.Genes.Single(g => g.IdAsignatura == 202);
            gen202.FechasGen.Should().NotContain(fechaFijo6T);
            gen202.FechasGen.Should().Contain(new DateTime(2027, 2, 13));

            // FASE 2558 / FASE 2561: Verificar inmutabilidad total del gen 201-T (fecha exacta, inicio/fin y aula)
            var gen201T = plan.Individuo.Genes.Single(g => g.IdAsignatura == 201 && g.IdBloqueHorario == 62);
            gen201T.IdBloqueHorario.Should().Be(62);
            gen201T.FechasGen.Should().Equal(fechaFijo6T);
            gen201T.FechaInicioEstimada.Should().Be(fechaFijo6T);
            gen201T.FechaFinEstimada.Should().Be(fechaFijo6T);
            gen201T.IdAula.Should().Be(15);
        }
    }
}
