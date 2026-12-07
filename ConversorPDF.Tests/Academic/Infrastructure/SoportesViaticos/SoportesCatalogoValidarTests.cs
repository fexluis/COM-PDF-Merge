using System;
using System.IO;
using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using FluentAssertions;
using Xunit;

namespace ConversorPDF.Tests.Academic.Infrastructure.SoportesViaticos
{
    public class SoportesCatalogoValidarTests
    {
        [Fact]
        public void ValidarRecursos_WhenMissingDir_ShouldRequireFourDistinctDocFiles()
        {
            // Act
            string detalle;
            bool ok = SoportesCatalogo.ValidarRecursos(@"C:\carpeta-inexistente", out detalle);

            // Assert
            ok.Should().BeFalse();
            detalle.Should().Contain("GF-FO-031V2-ULDY.doc")
                .And.Contain("GF-FO-031V2-CARMEN.doc")
                .And.Contain("GF-FO-031V2-JACINTO.doc")
                .And.Contain("GF-FO-031V2-MAURICIO.doc");
        }

        [Fact]
        public void ValidarRecursos_WhenAllTemplatesPresent_ShouldReturnTrue()
        {
            // Arrange
            string dir = Path.Combine(Path.GetTempPath(), "soportes_test_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                string[] archivos =
                {
                    "GF-FO-031V2-ULDY.doc",
                    "GF-FO-031V2-CARMEN.doc",
                    "GF-FO-031V2-JACINTO.doc",
                    "GF-FO-031V2-MAURICIO.doc",
                    "GF-FO-032V2.xlsx"
                };
                foreach (string n in archivos)
                {
                    File.WriteAllText(Path.Combine(dir, n), "x");
                }

                // Act
                string detalle;
                bool ok = SoportesCatalogo.ValidarRecursos(dir, out detalle);

                // Assert
                ok.Should().BeTrue();
                detalle.Should().BeEmpty();
            }
            finally
            {
                Directory.Delete(dir, true);
            }
        }
    }
}
