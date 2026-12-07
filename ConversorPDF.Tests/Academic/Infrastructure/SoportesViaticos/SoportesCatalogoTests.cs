using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class SoportesCatalogoTests
    {
        [Theory]
        [InlineData("Uldy Marina Cabas", "GF-FO-031V2-ULDY.doc", "ULDY")]
        [InlineData("Carmen Marlene Rojas", "GF-FO-031V2-CARMEN.doc", "CAPACITACION")]
        [InlineData("Jacinto Pineda Jiménez", "GF-FO-031V2-JACINTO.doc", "JACINTO")]
        [InlineData("Mauricio Goldman Sandacz", "GF-FO-031V2-MAURICIO.doc", "MAURICIO")]
        public void TryDirector_WhenKnownDirector_ShouldReturnDocAndHoja(string director, string expectedDoc, string expectedHoja)
        {
            // Act
            bool ok = SoportesCatalogo.TryDirector(director, out string doc, out string hoja);

            // Assert
            ok.Should().BeTrue();
            doc.Should().Be(expectedDoc);
            hoja.Should().Be(expectedHoja);
        }

        [Theory]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData(null)]
        [InlineData("Director Desconocido")]
        public void TryDirector_WhenEmptyOrUnknown_ShouldReturnFalse(string director)
        {
            // Act
            bool ok = SoportesCatalogo.TryDirector(director, out string doc, out string hoja);

            // Assert
            ok.Should().BeFalse();
            doc.Should().BeEmpty();
            hoja.Should().BeEmpty();
        }
    }
}
