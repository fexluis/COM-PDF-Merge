using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ConversorPDF.Tests.Academic.UI.Integration;
using ConversorPDF.XLL.Academic.Application.Interfaces;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.UI.Forms;
using CSharpFunctionalExtensions;
using Dapper;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Moq;

namespace ConversorPDF.Tests.Academic.UI.Forms
{
    [TestClass]
    public class FormVinculacionesFechasTests
    {
        [TestMethod]
        [DataRow("03/02/2027", "2027-06-19", false, true)]
        [DataRow("2027-08-01", "2027-06-19", false, false)]
        [DataRow("", "2027-06-19", false, false)]
        [DataRow("03/02/2027", "2027-06-19", true, false)]
        public void CargarCatalogos_AlAbrir_AplicaSoloUnRangoConfiguradoValidoEnProduccion(
            string inicio, string fin, bool modoAg, bool esperaFechasConfiguradas)
        {
            ExceptionDispatchInfo error = null;
            var hilo = new Thread(() =>
            {
                try
                {
                    using (var conexion = new SQLiteConnection("Data Source=:memory:;Version=3;New=True;"))
                    {
                        conexion.Open();
                        conexion.Execute(@"
                            CREATE TABLE config (id INTEGER PRIMARY KEY, id_periodo INTEGER, subunidad TEXT,
                                                 fecha_inicio TEXT, fecha_fin TEXT);
                            CREATE TABLE territoriales (subunidad TEXT);
                            INSERT INTO config VALUES (1, 7, 'VALLE', @Inicio, @Fin);", new { Inicio = inicio, Fin = fin });

                        IReadOnlyCollection<LookupItem> vacio = Array.Empty<LookupItem>();
                        IReadOnlyCollection<LookupItem> periodos = new[] { new LookupItem { Id = 7, DisplayName = "2027-1" } };
                        var servicio = new Mock<IVinculacionListService>();
                        servicio.Setup(s => s.GetCatalogosFiltroAsync(It.IsAny<CancellationToken>()))
                            .ReturnsAsync(Result.Success((vacio, vacio, periodos, vacio)));

                        using (var form = new FormVinculaciones(servicio.Object, null, null, () => conexion, null,
                            modoAg ? AgModoDatos.Ag : AgModoDatos.Determinista))
                        {
                            var dtpInicio = TestHelper.GetPrivateField<DateTimePicker>(form, "dtpFechaInicio");
                            var dtpFin = TestHelper.GetPrivateField<DateTimePicker>(form, "dtpFechaFinal");
                            var inicioOriginal = dtpInicio.Value;
                            var finOriginal = dtpFin.Value;

                            TestHelper.InvokePrivateMethod<Task>(form, "CargarCatalogosAsync", true).GetAwaiter().GetResult();

                            Assert.AreEqual(esperaFechasConfiguradas ? new DateTime(2027, 2, 3) : inicioOriginal, dtpInicio.Value);
                            Assert.AreEqual(esperaFechasConfiguradas ? new DateTime(2027, 6, 19) : finOriginal, dtpFin.Value);
                            var periodo = TestHelper.GetPrivateField<ComboBox>(form, "cmbPeriodo");
                            Assert.AreEqual(modoAg ? 0 : 7, ((LookupItem)periodo.SelectedItem).Id);
                        }
                    }
                }
                catch (Exception ex)
                {
                    error = ExceptionDispatchInfo.Capture(ex);
                }
            });
            hilo.SetApartmentState(ApartmentState.STA);
            hilo.Start();
            hilo.Join();
            error?.Throw();
        }
    }
}
