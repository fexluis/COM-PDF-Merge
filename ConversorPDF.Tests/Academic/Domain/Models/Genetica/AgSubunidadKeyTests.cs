using ConversorPDF.XLL.Academic.Domain.Models.Genetica;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Domain.Models.Genetica
{
    public class AgSubunidadKeyTests
    {
        [Theory]
        [InlineData(null, "")]
        [InlineData("", "")]
        [InlineData("   ", "")]
        [InlineData("Valle", "VALLE")]
        [InlineData("VALLE", "VALLE")]
        [InlineData("  Boyacá  ", "BOYACA")]
        [InlineData("Nariño", "NARINO")]
        public void Normalizar_WhenInputProvided_ShouldReturnCanonicalKey(string input, string expected)
        {
            // Act
            string actual = AgSubunidadKey.NormalizarSubunidad(input);

            // Assert
            actual.Should().Be(expected);
        }
    }
}
