using System;
using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class SoporteTextoTests
    {
        [Fact]
        public void FechaLarga_WhenDayIs19_ShouldUsePluralDias()
        {
            // Arrange
            var fecha = new DateTime(2026, 3, 19);

            // Act
            string actual = SoporteTexto.FechaLarga(fecha);

            // Assert
            actual.Should().Be("diecinueve (19) días del mes de marzo del año 2026");
        }

        [Fact]
        public void FechaLarga_WhenDayIs1_ShouldUseSingularDia()
        {
            // Arrange
            var fecha = new DateTime(2026, 1, 1);

            // Act
            string actual = SoporteTexto.FechaLarga(fecha);

            // Assert
            actual.Should().Be("un (01) día del mes de enero del año 2026");
        }

        [Fact]
        public void ParrafoCum_WhenCargoTerceroIsEmpty_ShouldNotProduceDoubleComma()
        {
            // Arrange
            var fila = new SoporteFila
            {
                Solicitud = "1001",
                Cedula = "12345678",
                Comisionado = "Juan Pérez",
                Rutas = "Cali - Bogotá",
                FechaInicial = new DateTime(2026, 3, 10),
                FechaFinal = new DateTime(2026, 3, 12),
                CargoTercero = "",
                Objeto = "asistir a reunión."
            };

            // Act
            string actual = SoporteTexto.ParrafoCum(fila);

            // Assert
            actual.Should().NotContain(", ,");
            actual.Should().Contain("No. 12345678, cumplió");
            fila.FechaExpedicion.Should().Be(new DateTime(2026, 3, 16));
        }

        [Fact]
        public void NombrePdf_WhenHasInvalidCharsAndExceedsMaxLength_ShouldSanitizeAndTruncate()
        {
            // Arrange
            string nombreLargo = new string('A', 200);
            var fila = new SoporteFila
            {
                Solicitud = "2026/01",
                Cedula = "987654",
                Comisionado = "Ana\\/:*?\"<>|" + nombreLargo
            };

            // Act
            string actual = SoporteTexto.NombrePdf(fila, SoportesConstants.TIPO_CUM);

            // Assert
            actual.Should().EndWith(".pdf");
            actual.Length.Should().BeLessOrEqualTo(154);
            actual.Should().NotContainAny("\\", "/", ":", "*", "?", "\"", "<", ">", "|");
        }

        [Fact]
        public void NormalizarClave_WhenAccentedMixedCase_ShouldReturnUpperWithoutAccents()
        {
            // Act
            string actual = SoporteTexto.NormalizarClave("  Jacinto   Pineda   Jiménez  ");

            // Assert
            actual.Should().Be("JACINTO PINEDA JIMENEZ");
        }

        [Fact]
        public void Fecha_WhenDateTimeSerialOrIsoString_ShouldParseDate()
        {
            // Arrange
            var esperado = new DateTime(2026, 1, 9);

            // Assert
            SoporteTexto.Fecha(esperado).Should().Be(esperado);
            SoporteTexto.Fecha(46031d).Should().Be(esperado);
            SoporteTexto.Fecha("09/01/2026").Should().Be(esperado);
        }
    }
}
