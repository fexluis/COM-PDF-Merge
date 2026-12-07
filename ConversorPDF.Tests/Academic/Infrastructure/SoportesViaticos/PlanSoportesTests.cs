using System;
using System.Collections.Generic;
using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class PlanSoportesTests
    {
        private static SoporteFila FilaValida(int fila, string informe, string director)
        {
            return new SoporteFila
            {
                Fila = fila,
                Informe = informe,
                Solicitud = "100",
                Cedula = "123",
                Comisionado = "Juan",
                Rutas = "Cali",
                FechaInicial = DateTime.Today,
                FechaFinal = DateTime.Today,
                Objeto = "Reunion",
                Director = director
            };
        }

        [Fact]
        public void Construir_WhenFaltanDatos_ShouldDiscardAndCount()
        {
            // Arrange
            var filas = new List<SoporteFila>
            {
                new SoporteFila { Fila = 1, Informe = "SIN INFORME", Director = "Uldy Marina Cabas" },
                FilaValida(2, "SIN INFORME", "Mauricio Goldman Sandacz")
            };

            // Act
            PlanSoportesResultado plan = PlanSoportes.Construir(filas);

            // Assert
            plan.DescartadasPorDatos.Should().Be(1);
            plan.DescartadasPorPlantilla.Should().Be(0);
            plan.Descartadas.Should().ContainSingle(d => d.Value == MotivoPlan.DatosIncompletos);
            plan.Viables.Should().HaveCount(2);
        }

        [Fact]
        public void Construir_WhenDirectorUnknown_ShouldCountSinPlantilla()
        {
            // Arrange
            var filas = new List<SoporteFila>
            {
                FilaValida(10, "SIN INFORME", "Director Inexistente")
            };

            // Act
            PlanSoportesResultado plan = PlanSoportes.Construir(filas);

            // Assert
            plan.DescartadasPorDatos.Should().Be(0);
            plan.DescartadasPorPlantilla.Should().Be(1);
            plan.Descartadas.Should().ContainSingle(d => d.Value == MotivoPlan.SinPlantilla);
            plan.Viables.Should().BeEmpty();
        }

        [Fact]
        public void Construir_WhenFaltaCum_ShouldEmitOnlyCum()
        {
            // Arrange
            var filas = new List<SoporteFila>
            {
                FilaValida(5, "FALTA CUM", "Uldy Marina Cabas")
            };

            // Act
            PlanSoportesResultado plan = PlanSoportes.Construir(filas);

            // Assert
            plan.Viables.Should().ContainSingle();
            plan.Viables[0].Value.Should().Be(TipoSoporte.Cum);
        }

        [Fact]
        public void Construir_WhenPendientesNull_ShouldReturnEmptyPlan()
        {
            // Act
            PlanSoportesResultado plan = PlanSoportes.Construir(null);

            // Assert
            plan.Viables.Should().BeEmpty();
            plan.Descartadas.Should().BeEmpty();
        }

        [Fact]
        public void Construir_WhenFaltaInf_ShouldEmitOnlyInf()
        {
            // Act
            PlanSoportesResultado plan = PlanSoportes.Construir(
                new List<SoporteFila> { FilaValida(7, "FALTA INF", "Uldy Marina Cabas") });

            // Assert
            plan.Viables.Should().ContainSingle();
            plan.Viables[0].Value.Should().Be(TipoSoporte.Inf);
        }
    }
}
