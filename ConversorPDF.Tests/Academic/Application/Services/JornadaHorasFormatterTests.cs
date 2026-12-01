using System;
using System.Collections.Generic;
using ConversorPDF.XLL.Academic.Application.Services;
using ConversorPDF.XLL.Academic.Domain.Models;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Application.Services
{
    public class JornadaHorasFormatterTests
    {
        private static readonly DateTime Sabado = new DateTime(2026, 12, 5);
        private static readonly DateTime Viernes = new DateTime(2026, 12, 4);

        [Fact]
        public void ObtenerSufijo_WhenSabado08A12Formato24h_ShouldRetornarM()
        {
            // Arrange
            string horario = "08:00 A 12:00";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().Be("M");
        }

        [Fact]
        public void ObtenerSufijo_WhenSabado8AmA12MFormato12h_ShouldRetornarM()
        {
            // Arrange
            string horario = "8:00 AM A 12:00 M";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().Be("M");
        }

        [Fact]
        public void ObtenerSufijo_WhenSabado8AmA12MSinEspacio_ShouldRetornarM()
        {
            // Arrange (Fase 2714)
            string horario = "8:00AM A 12:00M";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().Be("M");
        }

        [Fact]
        public void ObtenerSufijo_WhenSabado13A17_ShouldRetornarT()
        {
            // Arrange
            string horario = "13:00 A 17:00";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().Be("T");
        }

        [Fact]
        public void ObtenerSufijo_WhenSabado08A17JornadaCompleta_ShouldRetornarNull()
        {
            // Arrange
            string horario = "08:00 A 17:00";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().BeNull();
        }

        [Fact]
        public void ObtenerSufijo_WhenSabado18A22Noche_ShouldRetornarNull()
        {
            // Arrange
            string horario = "18:00 A 22:00";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().BeNull();
        }

        [Fact]
        public void ObtenerSufijo_WhenViernes08A12_ShouldRetornarNull()
        {
            // Arrange
            string horario = "08:00 A 12:00";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Viernes, horario);

            // Assert
            actual.Should().BeNull();
        }

        [Fact]
        public void ObtenerSufijo_WhenSabadoHorarioNoInterpretable_ShouldRetornarNull()
        {
            // Arrange
            string horario = "SABADO|4";

            // Act
            string actual = JornadaHorasFormatter.ObtenerSufijo(Sabado, horario);

            // Assert
            actual.Should().BeNull();
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabado4hManana_ShouldRetornar4M()
        {
            // Arrange (Fases 2711 y 2715)
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 4.0, HorarioSesion = "08:00 A 12:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().Be("4M");
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabado4hTarde_ShouldRetornar4T()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 4.0, HorarioSesion = "13:00 A 17:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().Be("4T");
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabado8hJornadaCompleta_ShouldRetornarNumerico8()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 8.0, HorarioSesion = "08:00 A 17:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().BeOfType<double>().Which.Should().Be(8.0);
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabadoDosSesiones4My4T_ShouldRetornarNumerico8()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 4.0, HorarioSesion = "08:00 A 12:00" },
                new SesionListItem { FechaSesion = Sabado, Horas = 4.0, HorarioSesion = "13:00 A 17:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().BeOfType<double>().Which.Should().Be(8.0);
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabado4hHorarioNoInterpretable_ShouldRetornarNumerico4()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 4.0, HorarioSesion = "SABADO|4" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().BeOfType<double>().Which.Should().Be(4.0);
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenViernes4hManana_ShouldRetornarNumerico4()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Viernes, Horas = 4.0, HorarioSesion = "08:00 A 12:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Viernes, sesiones);

            // Assert
            actual.Should().BeOfType<double>().Which.Should().Be(4.0);
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabado2h08A10_ShouldRetornarNumerico2()
        {
            // Arrange
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 2.0, HorarioSesion = "08:00 A 10:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().BeOfType<double>().Which.Should().Be(2.0);
        }

        [Fact]
        public void ConstruirValorCeldaDia_WhenSabadoDosSesiones2hMismaFranjaManana_ShouldRetornar4M()
        {
            // Arrange (Fase 2715: caso límite dos sesiones de 2 h en franja canónica 08:00-12:00)
            var sesiones = new List<SesionListItem>
            {
                new SesionListItem { FechaSesion = Sabado, Horas = 2.0, HorarioSesion = "08:00-12:00" },
                new SesionListItem { FechaSesion = Sabado, Horas = 2.0, HorarioSesion = "08:00 A 12:00" }
            };

            // Act
            object actual = JornadaHorasFormatter.ConstruirValorCeldaDia(Sabado, sesiones);

            // Assert
            actual.Should().Be("4M");
        }
    }
}
