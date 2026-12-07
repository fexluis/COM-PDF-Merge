using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class ResultadoSoportesTests
    {
        [Fact]
        public void HayIncidencias_WhenSoloErrorGlobal_ShouldBeTrue()
        {
            // Arrange
            var r = new ResultadoSoportes { MensajeCorrida = "INF: Excel no disponible" };

            // Assert
            r.FilasAfectadas.Should().Be(0);
            r.HayIncidencias.Should().BeTrue();
            r.Resumen().Should().Contain("Error: INF: Excel no disponible");
        }

        [Fact]
        public void HayIncidencias_WhenCorridaLimpia_ShouldBeFalse()
        {
            // Arrange
            var r = new ResultadoSoportes { Generados = 5 };

            // Assert
            r.HayIncidencias.Should().BeFalse();
            r.Resumen().Should().NotContain("Error:");
        }

        [Fact]
        public void FilasAfectadas_WhenSameRowRepeated_ShouldCountOnce()
        {
            // Arrange
            var r = new ResultadoSoportes();
            r.FilasConProblema.Add(412);
            r.FilasConProblema.Add(412);

            // Assert
            r.FilasAfectadas.Should().Be(1);
            r.ErroresFilas.Should().Be(1);
        }
    }
}
