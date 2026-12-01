using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Forms;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.UI.Forms;
using ConversorPDF.XLL.Core.Helpers;
using FluentAssertions;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ConversorPDF.Tests.Academic.UI.Forms
{
    [TestClass]
    public class FormSesionesAcademicasTercerosTests
    {
        private sealed class STATestMethodAttribute : TestMethodAttribute
        {
            public override TestResult[] Execute(ITestMethod testMethod)
            {
                if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
                {
                    return base.Execute(testMethod);
                }

                TestResult[] results = null;
                var thread = new Thread(() =>
                {
                    results = base.Execute(testMethod);
                });
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                thread.Join();
                return results;
            }
        }

        private static ComboBox ObtenerComboTerceros(FormSesionesAcademicas form)
        {
            var field = typeof(FormSesionesAcademicas).GetField("cmbTerceros", BindingFlags.NonPublic | BindingFlags.Instance);
            field.Should().NotBeNull();
            return (ComboBox)field.GetValue(form);
        }

        private static List<(int Id, string DisplayName)> ExtraerItemsCombo(ComboBox combo)
        {
            var resultado = new List<(int Id, string DisplayName)>();
            foreach (var item in combo.Items)
            {
                var tipo = item.GetType();
                int id = (int)tipo.GetProperty("Id").GetValue(item);
                string display = (string)tipo.GetProperty("DisplayName").GetValue(item);
                resultado.Add((id, display));
            }
            return resultado;
        }

        [STATestMethod]
        public void PoblarComboTerceros_WhenVacanteNombreYCedula1111111111CumplenDepartamento_ShouldIncluirYPermitirSeleccionar()
        {
            // Arrange
            var terceros = new List<Tercero>
            {
                new Tercero { Id = 10, Nombre = "ANA PEREZ", Cedula = "987654321", Departamento = "VALLE", Residencia = "CALI" },
                new Tercero { Id = 192, Nombre = "VACANTE", Cedula = "1111111111", Departamento = "VALLE", Residencia = "CALI" },
                new Tercero { Id = 193, Nombre = "VACANTE", Cedula = "1111111111", Departamento = "BOLIVAR", Residencia = "CARTAGENA" },
                new Tercero { Id = 11, Nombre = "CARLOS RUIZ", Cedula = "555555555", Departamento = "BOLIVAR", Residencia = "CARTAGENA" }
            };

            using (var form = new FormSesionesAcademicas(() => null))
            {
                var _ = form.Handle;
                var cmbTerceros = ObtenerComboTerceros(form);

                // Act
                form.PoblarComboTerceros(terceros, "VALLE");
                cmbTerceros.SelectedValue = 192;

                // Assert
                var items = ExtraerItemsCombo(cmbTerceros);
                items.Select(x => x.Id).Should().Equal(10, 192);
                cmbTerceros.SelectedValue.Should().Be(192);
                cmbTerceros.Text.Should().Be("VACANTE (CALI)");
            }
        }

        [STATestMethod]
        public void PoblarComboTerceros_WhenTerceroTieneNombreVacanteOCedula1111111111PorSeparado_ShouldIncluirAmbosSiCumplenDepartamento()
        {
            // Arrange
            var terceros = new List<Tercero>
            {
                new Tercero { Id = 201, Nombre = "  vacante  ", Cedula = "2222222222", Departamento = " valle ", Residencia = "PALMIRA" },
                new Tercero { Id = 202, Nombre = "DOCENTE POR DEFINIR", Cedula = "1111111111", Departamento = "VALLE", Residencia = "TULUA" },
                new Tercero { Id = 203, Nombre = "VACANTE", Cedula = "1111111111", Departamento = "ANTIOQUIA", Residencia = "MEDELLIN" }
            };

            using (var form = new FormSesionesAcademicas(() => null))
            {
                var _ = form.Handle;
                var cmbTerceros = ObtenerComboTerceros(form);

                // Act
                form.PoblarComboTerceros(terceros, "VALLE");

                // Assert
                var items = ExtraerItemsCombo(cmbTerceros);
                items.Select(x => x.Id).Should().BeEquivalentTo(new[] { 201, 202 });

                cmbTerceros.SelectedValue = 201;
                cmbTerceros.SelectedValue.Should().Be(201);

                cmbTerceros.SelectedValue = 202;
                cmbTerceros.SelectedValue.Should().Be(202);
            }
        }

        [STATestMethod]
        public void PoblarComboTerceros_WhenVacanteNoCumpleFiltroDepartamento_ShouldExcluirloPorDepartamento()
        {
            // Arrange
            var terceros = new List<Tercero>
            {
                new Tercero { Id = 10, Nombre = "ANA PEREZ", Cedula = "987654321", Departamento = "VALLE", Residencia = "CALI" },
                new Tercero { Id = 192, Nombre = "VACANTE", Cedula = "1111111111", Departamento = "CAUCA", Residencia = "POPAYAN" }
            };

            using (var form = new FormSesionesAcademicas(() => null))
            {
                var _ = form.Handle;
                var cmbTerceros = ObtenerComboTerceros(form);

                // Act
                form.PoblarComboTerceros(terceros, "VALLE");

                // Assert
                var items = ExtraerItemsCombo(cmbTerceros);
                items.Select(x => x.Id).Should().Equal(10);
            }
        }

        [STATestMethod]
        public void PoblarComboTerceros_WhenSinFiltroDepartamento_ShouldIncluirVacanteYPermitirSeleccionar()
        {
            // Arrange
            var terceros = new List<Tercero>
            {
                new Tercero { Id = 10, Nombre = "ANA PEREZ", Cedula = "987654321", Departamento = "VALLE", Residencia = "CALI" },
                new Tercero { Id = 192, Nombre = "VACANTE", Cedula = "1111111111", Departamento = "", Residencia = "" }
            };

            using (var form = new FormSesionesAcademicas(() => null))
            {
                var _ = form.Handle;
                var cmbTerceros = ObtenerComboTerceros(form);

                // Act
                form.PoblarComboTerceros(terceros, null);
                cmbTerceros.SelectedValue = 192;

                // Assert
                var items = ExtraerItemsCombo(cmbTerceros);
                items.Select(x => x.Id).Should().Equal(10, 192);
                cmbTerceros.SelectedValue.Should().Be(192);
                cmbTerceros.Text.Should().Be("VACANTE");
            }
        }

        [STATestMethod]
        public void CatalogCacheService_EnsureLoaded_WhenDbContieneVacante_ShouldLlegarAComboSinExclusion()
        {
            // Arrange
            CatalogCacheService.Invalidate();
            try
            {
                using (var conn = new SQLiteConnection("Data Source=:memory:;Version=3;New=True;"))
                {
                    conn.Open();
                    using (var cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = @"
CREATE TABLE periodos (idperiodo INTEGER PRIMARY KEY, periodo TEXT, activo INTEGER);
CREATE TABLE sedes (id INTEGER PRIMARY KEY, ciudad TEXT, subsede TEXT, activo INTEGER);
CREATE TABLE programas (id INTEGER PRIMARY KEY, abreviatura TEXT);
CREATE TABLE terceros (
    id INTEGER PRIMARY KEY,
    departamento TEXT,
    nombre TEXT,
    cedula TEXT,
    residencia TEXT,
    activo INTEGER,
    entidad_bancaria TEXT,
    cuenta_bancaria TEXT,
    tipo_cuenta_bancaria TEXT,
    correo_personal TEXT,
    fecha_nacimiento TEXT
);
INSERT INTO terceros (id, departamento, nombre, cedula, residencia, activo)
VALUES
    (10, 'VALLE', 'ANA PEREZ', '987654321', 'CALI', 1),
    (192, 'VALLE', 'VACANTE', '1111111111', 'CALI', 1),
    (193, 'BOLIVAR', 'VACANTE', '1111111111', 'CARTAGENA', 1);";
                        cmd.ExecuteNonQuery();
                    }

                    // Act
                    CatalogCacheService.EnsureLoaded(conn);

                    using (var form = new FormSesionesAcademicas(() => null))
                    {
                        var _ = form.Handle;
                        var cmbTerceros = ObtenerComboTerceros(form);

                        form.PoblarComboTerceros(CatalogCacheService.Terceros, "VALLE");
                        cmbTerceros.SelectedValue = 192;

                        // Assert
                        CatalogCacheService.Terceros.Select(t => t.Id).Should().BeEquivalentTo(new[] { 10, 192, 193 });
                        ExtraerItemsCombo(cmbTerceros).Select(x => x.Id).Should().Equal(10, 192);
                        cmbTerceros.SelectedValue.Should().Be(192);
                    }
                }
            }
            finally
            {
                CatalogCacheService.Invalidate();
            }
        }

        [TestMethod]
        public void FormSesionesAcademicas_CodigoFuente_NoDebeExcluirVacanteNiCedula1111111111()
        {
            // Arrange
            var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            string formPath = null;
            while (dir != null)
            {
                string candidate = Path.Combine(dir.FullName, "ConversorPDF.XLL", "Academic", "UI", "Forms", "FormSesionesAcademicas.cs");
                if (File.Exists(candidate))
                {
                    formPath = candidate;
                    break;
                }
                dir = dir.Parent;
            }

            formPath.Should().NotBeNull("Debe encontrarse FormSesionesAcademicas.cs en el repositorio");

            // Act
            string source = File.ReadAllText(formPath);

            // Assert
            source.Should().NotContain("VACANTE");
            source.Should().NotContain("1111111111");
        }
    }
}

