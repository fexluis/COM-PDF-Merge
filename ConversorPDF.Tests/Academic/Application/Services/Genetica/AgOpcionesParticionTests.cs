using System;
using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Application.Services.Genetica;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Application.Services.Genetica
{
    public class AgOpcionesParticionTests
    {
        [Fact]
        public void MarVie_Cabe_NoEscala_YParticionOrigen()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "2,3", "4,5" };

            var opcion = AgOpcionesParticion.Resolver("MAR-VIE", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.Accion.Should().Be("quedarse");
            opcion.CarrilesTexto.Should().Be("2,3|4,5");
            opcion.Carriles.Should().HaveCount(2);
            opcion.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 2, 3 });
            opcion.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 4, 5 });
        }

        [Fact]
        public void MarVie_Cabe_ParticionEs_2_3_y_4_5()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "2,3", "4,5" };

            var opcion = AgOpcionesParticion.Resolver("MAR-VIE", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.CarrilesTexto.Should().Be("2,3|4,5");
            opcion.Carriles[0].Select(r => r.Dia).Should().Equal(2, 3);
            opcion.Carriles[1].Select(r => r.Dia).Should().Equal(4, 5);
        }

        [Fact]
        public void MarVie_NoCabe_Escala_LunVie_Con_2_3_y_1_4_5()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "2,3", "4,5" };

            var opcion = AgOpcionesParticion.Resolver("LUN-VIE", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.CarrilesTexto.Should().Be("2,3|1,4,5");
            opcion.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 2, 3 });
            opcion.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 1, 4, 5 });
        }

        [Fact]
        public void LunJue_NoCabe_Escala_LunVie_Con_1_2_5_y_3_4()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "1,2", "3,4" };

            var opcion = AgOpcionesParticion.Resolver("LUN-VIE", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.CarrilesTexto.Should().Be("1,2,5|3,4");
            opcion.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 1, 2, 5 });
            opcion.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 3, 4 });
        }

        [Fact]
        public void YaEnLunVie_MarVie_UsaOpcionUnica_SinEnumerar()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "2,3" };

            var opcion = AgOpcionesParticion.Resolver("LUN-VIE", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.Accion.Should().Be("quedarse");
            opcion.CarrilesTexto.Should().Be("2,3|1,4,5");
        }

        [Fact]
        public void SinPatrones_SinOpciones_ComportamientoActual()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };

            var opcion = AgOpcionesParticion.Resolver("MAR-VIE", ranuras, new List<string>());

            opcion.Should().BeNull();
        }

        [Fact]
        public void CuatroCincoSeisSiete_Usa_5_6M_y_4_6T_7()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(5, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(7, AgFranjaJornada.MANANA, 4.0)
            };
            var patrones = new List<string> { "5,6", "6,7" };

            var opcion = AgOpcionesParticion.Resolver("4,5,6,7", ranuras, patrones);

            opcion.Should().NotBeNull();
            opcion.CarrilesTexto.Should().Be("5,6M|4,6T,7");
            opcion.Carriles.Should().HaveCount(2);
            opcion.Carriles[0].Should().HaveCount(2);
            opcion.Carriles[1].Should().HaveCount(3);
        }

        [Fact]
        public void OchoHoras_SinFranjaTarde_NoProduceSemilla()
        {
            // Sábado 8h solo tiene ranura MANANA; el carril 5,6M|4,6T,7 exige 6T -> tokens no resolubles -> null
            var ranuras8h = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.MANANA, 8.0),
                new AgRanura(5, AgFranjaJornada.MANANA, 8.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 8.0),
                new AgRanura(7, AgFranjaJornada.MANANA, 8.0)
            };
            var patrones = new List<string> { "5,6", "6,7" };

            var opcion = AgOpcionesParticion.Resolver("4,5,6,7", ranuras8h, patrones);

            opcion.Should().BeNull();
        }

        [Fact]
        public void PatronTerciario_3_4_5_NoClasificaMarVie()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "3,4,5" };

            var origen = AgOpcionesParticion.DetectarOrigen(patrones);
            origen.Should().Be(AgOpcionesParticion.Origen.Ninguno);

            var opcion = AgOpcionesParticion.Resolver("MAR-VIE", ranuras, patrones);
            opcion.Should().BeNull();
        }

        [Fact]
        public void Mixto_1_2_y_2_3_NoAplicaCatalogo()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "1,2", "2,3" };

            var origen = AgOpcionesParticion.DetectarOrigen(patrones);
            origen.Should().Be(AgOpcionesParticion.Origen.Ninguno);

            var opcion = AgOpcionesParticion.Resolver("LUN-VIE", ranuras, patrones);
            opcion.Should().BeNull();
        }

        [Fact]
        public void CandidatasEvaluadas_NuncaSuperaDos()
        {
            AgOpcionesParticion.MaxOpcionesDecision.Should().Be(2);
        }

        [Fact]
        public void Resolver_Destino_MarcaAccionEscalar()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "2,3", "4,5" };

            var opcion = AgOpcionesParticion.Resolver("LUN-VIE", ranuras, patrones, "escalar");

            opcion.Should().NotBeNull();
            opcion.Accion.Should().Be("escalar");
            opcion.CarrilesTexto.Should().Be("2,3|1,4,5");
        }

        [Fact]
        public void Resolver_AccionInvalida_LanzaArgumentOutOfRangeException()
        {
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "1,2" };

            Action act = () => AgOpcionesParticion.Resolver("LUN-JUE", ranuras, patrones, "invalida");
            act.Should().Throw<ArgumentOutOfRangeException>();
        }

        [Fact]
        public void PatronesLegadoYAutomatico_DetectarOrigenUsaSoloEfectivos()
        {
            // FASE 2218 / FASE 2221: Convivencia de patrones LEGADO/MANUAL y AUTOMATICO filtra AUTOMATICO
            var ctx = new AgContexto
            {
                AulaAsignaturas = new List<AgAulaAsignatura>
                {
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 1, DiasPatron = "2,3", OrigenPatron = "MANUAL" },
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 2, DiasPatron = "4,5", OrigenPatron = "LEGADO" },
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 3, DiasPatron = "1,2", OrigenPatron = "AUTOMATICO" },
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 4, DiasPatron = "3,4", OrigenPatron = "AUTOMATICO" },
                    new AgAulaAsignatura { IdAula = 10, IdAsignatura = 5, DiasPatron = "5", OrigenPatron = "AUTOMATICO" }
                }
            };
            ctx.ConstruirIndices();

            var efectivos = AgEscaladorRanuraAula.PatronesEfectivos(ctx, 10);
            efectivos.Should().BeEquivalentTo(new[] { "2,3", "4,5" });

            var origen = AgOpcionesParticion.DetectarOrigen(efectivos);
            origen.Should().Be(AgOpcionesParticion.Origen.MarVie);
        }

        [Fact]
        public void ResolverFallbackSinSingleton_CincoDiasPatronesMixtos_DevuelveOpcionesSinSingleton()
        {
            // Fase 2391 / Fase 2396: Con patrones mixtos que dan Origen.Ninguno, el fallback genera 2 opciones sin singleton
            var ranuras = new List<AgRanura>
            {
                new AgRanura(1, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(2, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0)
            };
            var patronesMixtos = new List<string> { "2,3", "1,2", "5" };

            var opciones = AgOpcionesParticion.ResolverFallbackSinSingleton("1,2,3,4,5", ranuras, patronesMixtos);

            opciones.Should().NotBeNull();
            opciones.Should().HaveCount(2);
            opciones.Select(o => o.CarrilesTexto).Should().BeEquivalentTo(new[] { "2,3|1,4,5", "1,2,5|3,4" });
            opciones.All(o => o.Carriles.All(c => c.Select(r => r.Dia).Distinct().Count() >= 2)).Should().BeTrue();
        }

        [Fact]
        public void Resolver_CuatroCincoSeisSiete_JueDom_Produce5_6M_4_6T_7()
        {
            // Fase 2396: 4,5,6,7 con JueDom (6M y 6T)
            var ranuras = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(5, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(7, AgFranjaJornada.MANANA, 4.0)
            };
            var patrones = new List<string> { "5,6M", "4,6T,7" };

            var op = AgOpcionesParticion.Resolver("4,5,6,7", ranuras, patrones);

            op.Should().NotBeNull();
            op.CarrilesTexto.Should().Be("5,6M|4,6T,7");
        }

        [Fact]
        public void Resolver_TresCuatroCincoSeisSiete_MieDom_ProduceOpcionSinSingleton()
        {
            // Fase 2441 / Fase 2442: 3,4,5,6,7 con MIE-DOM (6M y 6T)
            var ranuras = new List<AgRanura>
            {
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(5, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(7, AgFranjaJornada.MANANA, 4.0)
            };
            var patrones = new List<string> { "5,6M", "3,4,7" };

            var op = AgOpcionesParticion.Resolver("3,4,5,6,7", ranuras, patrones);

            op.Should().NotBeNull();
            op.CarrilesTexto.Should().Be("5,6M|3,4,6T,7");
            op.Carriles.Should().HaveCount(2);
            op.Carriles.All(c => c.Count >= 2).Should().BeTrue();
            op.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 5, 6 });
            op.Carriles[0].Any(r => r.Dia == 6 && r.Franja == AgFranjaJornada.MANANA).Should().BeTrue();
            op.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 3, 4, 6, 7 });
            op.Carriles[1].Any(r => r.Dia == 6 && r.Franja == AgFranjaJornada.TARDE).Should().BeTrue();
        }

        [Fact]
        public void Resolver_TresCuatroCincoSeisSiete_MieDom_Sin6T_Produce5_6M_3_4_7()
        {
            // Fase 2442: 3,4,5,6,7 con MIE-DOM sin 6T resuelve 5,6M|3,4,7
            var ranuras = new List<AgRanura>
            {
                new AgRanura(3, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(4, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(5, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(7, AgFranjaJornada.MANANA, 4.0)
            };
            var patrones = new List<string> { "5,6M", "3,4,7" };

            var op = AgOpcionesParticion.Resolver("3,4,5,6,7", ranuras, patrones);

            op.Should().NotBeNull();
            op.CarrilesTexto.Should().Be("5,6M|3,4,7");
            op.Carriles.Should().HaveCount(2);
            op.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 5, 6 });
            op.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 3, 4, 7 });
        }

        [Fact]
        public void Resolver_JueDom_DesdeVieDom_ProduceParticionCatalogo5_6M_4_6T_7()
        {
            // FASE 2449: VIE-DOM escala deterministamente a JUE-DOM y resuelve 5,6M|4,6T,7
            AgEscaleraVentanas.Siguiente("VIE-DOM").Should().Be("JUE-DOM");

            var ranuras = new List<AgRanura>
            {
                new AgRanura(4, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(5, AgFranjaJornada.NOCHE, 4.0),
                new AgRanura(6, AgFranjaJornada.MANANA, 4.0),
                new AgRanura(6, AgFranjaJornada.TARDE, 4.0),
                new AgRanura(7, AgFranjaJornada.NOCHE, 4.0)
            };
            var patrones = new List<string> { "5,6,7", "VIE-DOM" };

            var op = AgOpcionesParticion.Resolver("JUE-DOM", ranuras, patrones);

            op.Should().NotBeNull();
            op.CarrilesTexto.Should().Be("5,6M|4,6T,7");
            op.Carriles.Should().HaveCount(2);
            op.Carriles[0].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 5, 6 });
            op.Carriles[0].Any(r => r.Dia == 6 && r.Franja == AgFranjaJornada.MANANA).Should().BeTrue();
            op.Carriles[1].Select(r => r.Dia).Should().BeEquivalentTo(new[] { 4, 6, 7 });
            op.Carriles[1].Any(r => r.Dia == 6 && r.Franja == AgFranjaJornada.TARDE).Should().BeTrue();
        }
    }
}
