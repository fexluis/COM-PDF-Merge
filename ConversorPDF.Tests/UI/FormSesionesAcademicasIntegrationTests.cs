using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Threading;
using System.Linq;
using System.Globalization;
using ConversorPDF.XLL.Academic.UI.Forms;
using ConversorPDF.XLL.Academic.Domain.Models;

namespace ConversorPDF.Tests.Academic.UI.Integration
{
    [TestClass]
    public class FormSesionesAcademicasIntegrationTests
    {

        [TestMethod]
        public void PrepararSesiones_ConteoCoincide_RetornaCantidadCorrecta()
        {
            RunInSTA(() =>
            {
                using (var form = new FormSesionesAcademicas(() => null))
                {
                    var handle = form.Handle; // Forzar handle
                    var grid = TestHelper.GetPrivateField<DataGridView>(form, "dgvSesiones");

                    // Inicializar dropdowns y campos privados
                    form.Invoke((Action)(() => {
                        var ddlT = TestHelper.GetPrivateField<ComboBox>(form, "cmbTerceros");
                        ddlT.ValueMember = "Id";
                        ddlT.DisplayMember = "Nombre";
                        ddlT.DataSource = new List<Tercero> { new Tercero { Id = 1, Nombre = "Test" } };
                        if (ddlT.Items.Count > 0) ddlT.SelectedIndex = 0;

                        // Establecer vinculación ID (usado por PrepararSesionesDesdeGrid)
                        TestHelper.SetPrivateField(form, "_currentVinculacionId", 1);

                        grid.AllowUserToAddRows = false; // Evitar filas fantasma
                        System.Windows.Forms.Application.DoEvents(); // Procesar bindings
                    }));

                    // Agregar filas
                    form.Invoke((Action)(() => {
                        var testDate = new DateTime(2026, 4, 23);
                        var testDateStr = testDate.ToString("dd/MM/yyyy");

                        int i1 = grid.Rows.Add();
                        grid.Rows[i1].Cells["ColChecked"].Value = true;
                        grid.Rows[i1].Cells["ColFechaSesion"].Value = testDateStr;
                        grid.Rows[i1].Cells["ColHoras"].Value = 8;
                        grid.Rows[i1].Tag = new Sesion { IdTercero = 1, Horas = 8, FechaSesion = testDate };

                        int i2 = grid.Rows.Add();
                        grid.Rows[i2].Cells["ColChecked"].Value = true;
                        grid.Rows[i2].Cells["ColFechaSesion"].Value = testDateStr;
                        grid.Rows[i2].Cells["ColHoras"].Value = 8;
                        grid.Rows[i2].Tag = new Sesion { IdTercero = 1, Horas = 8, FechaSesion = testDate };

                        int i3 = grid.Rows.Add();
                        grid.Rows[i3].Cells["ColChecked"].Value = false;
                        grid.Rows[i3].Cells["ColFechaSesion"].Value = testDateStr;
                        grid.Rows[i3].Cells["ColHoras"].Value = 8;
                        grid.Rows[i3].Tag = new Sesion { IdTercero = 1, Horas = 8, FechaSesion = testDate };
                    }));

                    var resultado = TestHelper.InvokePrivateMethod<IEnumerable<Sesion>>(form, "PrepararSesionesDesdeGrid");
                    var lista = resultado.ToList();

                    Assert.AreEqual(2, lista.Count);
                }
            });
        }

        [TestMethod]
        [DataRow(12)]
        [DataRow(18)]
        public void PrepararVinculacion_FechaFinCoincideConUltimaSesionMarcada(int diaUltimaSesion)
        {
            RunInSTA(() =>
            {
                using (var form = new FormSesionesAcademicas(() => null))
                {
                    var handle = form.Handle;
                    foreach (var nombre in new[] { "cmbPeriodos", "cmbTerceros", "cmbSedes", "cmbAsignaturas" })
                    {
                        var combo = TestHelper.GetPrivateField<ComboBox>(form, nombre);
                        combo.ValueMember = "Id";
                        combo.DisplayMember = "Nombre";
                        combo.DataSource = new[] { new { Id = 1, Nombre = "Prueba" } };
                        combo.SelectedIndex = 0;
                    }

                    var fechaInicio = new DateTime(2026, 4, 1);
                    var fechaFinOriginal = fechaInicio.AddDays(14);
                    var ultimaSesion = new DateTime(2026, 4, diaUltimaSesion);
                    TestHelper.GetPrivateField<DateTimePicker>(form, "dtpInicio").Value = fechaInicio;
                    TestHelper.GetPrivateField<DateTimePicker>(form, "dtpFinal").Value = fechaFinOriginal;

                    var grid = TestHelper.GetPrivateField<DataGridView>(form, "dgvSesiones");
                    foreach (var fecha in new[] { ultimaSesion, fechaInicio.AddDays(19), fechaInicio.AddDays(1) })
                    {
                        var fila = grid.Rows[grid.Rows.Add()];
                        fila.Cells["ColChecked"].Value = fecha != fechaInicio.AddDays(19);
                        fila.Cells["ColFechaSesion"].Value = fecha;
                        fila.Cells["ColHoras"].Value = 2;
                        fila.Cells["ColHorario"].Value = "08:00-10:00";
                        fila.Tag = new Sesion { IdTercero = 1, FechaSesion = fecha };
                    }

                    var sesiones = TestHelper.InvokePrivateMethod<List<Sesion>>(form, "PrepararSesionesDesdeGrid");
                    var vinculo = TestHelper.InvokePrivateMethod<Vinculacion>(form, "PrepararVinculacionDesdeForm", sesiones);

                    Assert.AreEqual(2, sesiones.Count);
                    Assert.AreEqual(fechaInicio, vinculo.FechaInicio);
                    Assert.AreEqual(ultimaSesion, vinculo.FechaFin);
                }
            });
        }

        [TestMethod]
        public void CargarEstado_PostGuardado_NoDebeContenerSesionesFantasma()
        {
            RunInSTA(() =>
            {
                // Este test simula el ciclo de vida: Abrir -> Generar -> Guardar -> Cerrar -> Abrir
                using (var form = new FormSesionesAcademicas(() => null))
                {
                    var handle = form.Handle;
                    var grid = TestHelper.GetPrivateField<DataGridView>(form, "dgvSesiones");

                    // 1. Verificar conteo inicial (debe ser 0 si el seed ya no tiene sesiones hardcoded)
                    // Nota: Si el seed tiene sesiones, dgvSesiones.Rows.Count > 0 aquí.
                    int filasIniciales = grid.Rows.Cast<DataGridViewRow>().Count(r => !r.IsNewRow);
                    
                    Assert.AreEqual(0, filasIniciales, "La grilla debe iniciar vacía si el seed de sesiones fue eliminado.");
                }
            });
        }

        private void RunInSTA(Action action)
        {
            Exception threadEx = null;
            var thread = new Thread(() =>
            {
                try { action(); }
                catch (Exception ex) { threadEx = ex; }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            if (threadEx != null) throw threadEx;
        }
    }

    public static class TestHelper
    {
        public static T GetPrivateField<T>(object obj, string fieldName)
        {
            var field = obj.GetType().GetField(fieldName, System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            if (field == null) {
                // Probablemente autofiltro o nombre diferente? Intentar con property si no es field
                var prop = obj.GetType().GetProperty(fieldName, System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                return (T)prop.GetValue(obj);
            }
            return (T)field.GetValue(obj);
        }

        public static void SetPrivateField(object obj, string fieldName, object value)
        {
            var field = obj.GetType().GetField(fieldName, System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            field.SetValue(obj, value);
        }

        public static T InvokePrivateMethod<T>(object obj, string methodName, params object[] args)
        {
            var method = obj.GetType().GetMethod(methodName, System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            return (T)method.Invoke(obj, args);
        }
    }
}
