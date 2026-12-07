using System;
using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class SoporteFilaTests
    {
        [Fact]
        public void PasaFiltros_WhenFilaFilter_ShouldAcceptOnlyMatchingRow()
        {
            // Arrange
            var f = new SoporteFila { Fila = 378, FechaInicial = new DateTime(2026, 3, 10) };

            // Assert
            f.PasaFiltros(new OpcionesSoportes { Fila = 378 }).Should().BeTrue();
            f.PasaFiltros(new OpcionesSoportes { Fila = 379 }).Should().BeFalse();
            f.EvaluarFiltro(new OpcionesSoportes { Fila = 379 }).Should().Be(MotivoDescarte.OtraFila);
        }

        [Fact]
        public void PasaFiltros_WhenDateOutOfRange_ShouldReturnFalse()
        {
            // Arrange
            var f = new SoporteFila { Fila = 3, FechaInicial = new DateTime(2026, 1, 5) };

            // Assert
            f.PasaFiltros(new OpcionesSoportes { FechaInicio = new DateTime(2026, 2, 1) }).Should().BeFalse();
            f.EvaluarFiltro(new OpcionesSoportes { FechaInicio = new DateTime(2026, 2, 1) }).Should().Be(MotivoDescarte.FueraDeRango);
        }

        [Fact]
        public void PasaFiltros_WhenCdpDiffers_ShouldReturnFalse()
        {
            // Arrange
            var f = new SoporteFila { Fila = 3, Cdp = "1234" };

            // Assert
            f.PasaFiltros(new OpcionesSoportes { Cdp = "5678" }).Should().BeFalse();
            f.EvaluarFiltro(new OpcionesSoportes { Cdp = "5678" }).Should().Be(MotivoDescarte.CdpDistinto);
            f.PasaFiltros(new OpcionesSoportes { Cdp = "1234" }).Should().BeTrue();
        }

        [Fact]
        public void EvaluarFiltro_WhenFechaInicialMissingAndDateFilter_ShouldReturnFechaInvalida()
        {
            var f = new SoporteFila { Fila = 3, FechaInicial = null };
            f.EvaluarFiltro(new OpcionesSoportes { FechaInicio = new DateTime(2026, 2, 1) })
                .Should().Be(MotivoDescarte.FechaInvalida);
        }

        [Fact]
        public void EvaluarFiltro_WhenFechaInicialAfterFechaFin_ShouldReturnFueraDeRango()
        {
            var f = new SoporteFila { Fila = 3, FechaInicial = new DateTime(2026, 4, 1) };
            f.EvaluarFiltro(new OpcionesSoportes { FechaFin = new DateTime(2026, 3, 31) })
                .Should().Be(MotivoDescarte.FueraDeRango);
        }

        [Fact]
        public void EvaluarFiltro_WithoutFilters_ShouldReturnNinguno()
        {
            new SoporteFila { Fila = 3 }.EvaluarFiltro(new OpcionesSoportes()).Should().Be(MotivoDescarte.Ninguno);
        }
    }
}
