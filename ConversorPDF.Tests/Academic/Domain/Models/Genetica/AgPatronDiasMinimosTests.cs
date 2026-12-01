using System.Collections.Generic;
using System.Linq;
using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Domain.Models.Genetica
{
    public class AgPatronDiasMinimosTests
    {
        [Fact]
        public void EsInsuficiente_WhenDiasNullOrLessThanTwo_ShouldReturnTrue()
        {
            // Assert (Fase 2577)
            AgPatronDiasMinimos.EsInsuficiente(null).Should().BeTrue();
            AgPatronDiasMinimos.EsInsuficiente(new List<int>()).Should().BeTrue();
            AgPatronDiasMinimos.EsInsuficiente(new List<int> { 5 }).Should().BeTrue();
            AgPatronDiasMinimos.EsInsuficiente(new List<int> { 5, 5 }).Should().BeTrue();
        }

        [Fact]
        public void EsInsuficiente_WhenTwoOrMoreDistinctDays_ShouldReturnFalse()
        {
            // Assert (Fase 2577)
            AgPatronDiasMinimos.EsInsuficiente(new List<int> { 5, 6 }).Should().BeFalse();
            AgPatronDiasMinimos.EsInsuficiente(new List<int> { 1, 2, 5 }).Should().BeFalse();
        }

        [Fact]
        public void Completar_WhenDiaViernesEnVieDom_ShouldCompletarConSabado()
        {
            // Arrange (Fase 2577: Caso 2)
            var ventana = new List<int> { 5, 6, 7 };

            // Act
            var res = AgPatronDiasMinimos.Completar(5, ventana);

            // Assert
            res.Should().Equal(5, 6);
        }

        [Fact]
        public void Completar_WhenDiaDomingoEnVieDom_ShouldCompletarConSabadoDeterminista()
        {
            // Arrange (Fase 2577: Caso 3)
            var ventana = new List<int> { 5, 6, 7 };

            // Act
            var res = AgPatronDiasMinimos.Completar(7, ventana);

            // Assert
            res.Should().Equal(6, 7);
        }

        [Fact]
        public void Completar_WhenDiaSabadoEnVieDom_ShouldDesempatarConViernes()
        {
            // Arrange (Fase 2577)
            var ventana = new List<int> { 5, 6, 7 };

            // Act
            var res = AgPatronDiasMinimos.Completar(6, ventana);

            // Assert: |5-6|=1 y |7-6|=1; desempata por menor día -> 5
            res.Should().Equal(5, 6);
        }

        [Fact]
        public void Completar_WhenDiaFueraDeVentana_ShouldRetornarDiasPertenecientesAVentana()
        {
            // Arrange (Fase 2581: Día 1 con ventana 5,6,7)
            var ventana = new List<int> { 5, 6, 7 };

            // Act
            var res = AgPatronDiasMinimos.Completar(1, ventana);

            // Assert
            res.Should().Equal(5, 6);
            res.All(d => ventana.Contains(d)).Should().BeTrue();
        }

        [Fact]
        public void Normalizar_WhenCorrida145Fixture25PatronesUnDia_ShouldReducirACeroInsuficientes()
        {
            // Arrange (Fase 2577: Caso 5 - Corrida 145: 13 viernes, 11 domingos, 1 sábado en VIE-DOM)
            var ventanaVieDom = new List<int> { 5, 6, 7 };
            var patronesEntrada = new List<IReadOnlyList<int>>();

            for (int i = 0; i < 13; i++) patronesEntrada.Add(new List<int> { 5 });
            for (int i = 0; i < 11; i++) patronesEntrada.Add(new List<int> { 7 });
            for (int i = 0; i < 1; i++) patronesEntrada.Add(new List<int> { 6 });

            patronesEntrada.Count.Should().Be(25);
            patronesEntrada.All(p => AgPatronDiasMinimos.EsInsuficiente(p)).Should().BeTrue();

            // Act
            var normalizados = patronesEntrada
                .Select(p => AgPatronDiasMinimos.Normalizar(p, ventanaVieDom, completar: true))
                .ToList();

            // Assert
            normalizados.Count.Should().Be(25);
            normalizados.Count(p => AgPatronDiasMinimos.EsInsuficiente(p)).Should().Be(0);
            normalizados.All(p => p.Count == 2).Should().BeTrue();
            normalizados.All(p => p.All(d => ventanaVieDom.Contains(d))).Should().BeTrue();
        }

        [Fact]
        public void Normalizar_WhenPatronTieneDiasFueraDeVentanaYUnoDentro_ShouldCompletarDentroDeVentana()
        {
            // Arrange (Fase 2586: Entrada [1, 6] en ventana [5, 6, 7])
            var ventana = new List<int> { 5, 6, 7 };
            var entrada = new List<int> { 1, 6 };

            // Act
            var res = AgPatronDiasMinimos.Normalizar(entrada, ventana, completar: true);

            // Assert: solo el 6 es efectivo, completa con 5 -> [5, 6]
            res.Should().Equal(5, 6);
            res.All(d => ventana.Contains(d)).Should().BeTrue();
        }

        [Fact]
        public void TryCompletar_WhenVentanaTieneMenosDeDosDias_ShouldReturnFalse()
        {
            // Arrange (Fase 2591: Ventana de 1 solo día)
            var ventana = new List<int> { 5 };

            // Act
            bool ok = AgPatronDiasMinimos.TryCompletar(5, ventana, out var completos);

            // Assert
            ok.Should().BeFalse();
            completos.Should().BeNull();
        }

        [Fact]
        public void Completar_WhenVentanaTieneMenosDeDosDias_ShouldRetornarDiaOriginalSinLanzarExcepcion()
        {
            // Arrange (Fase 2591 / Fase 2594: Ventana nula o < 2 días no lanza excepción)
            var ventana = new List<int> { 5 };

            // Act
            var res = AgPatronDiasMinimos.Completar(5, ventana);

            // Assert
            res.Should().Equal(5);
        }
    }
}
