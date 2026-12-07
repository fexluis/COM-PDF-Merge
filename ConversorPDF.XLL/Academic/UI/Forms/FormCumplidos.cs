using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using ConversorPDF.XLL.Academic.Domain.Models;
using ConversorPDF.XLL.Academic.Infrastructure.Persistence.Repositories;
using ConversorPDF.XLL.Academic.Infrastructure.SoportesViaticos;
using ConversorPDF.XLL.Core.Helpers;

namespace ConversorPDF.XLL.Academic.UI.Forms
{
    /// <summary>
    /// Selector de rango de fechas (desde columna M de CONSULTAS) y CDP para generar soportes CUM/INF.
    /// No modifica la hoja Config ni el libro activo del usuario.
    /// </summary>
    public partial class FormCumplidos : Form
    {
        private readonly dynamic _workbook;
        private readonly Func<IDbConnection> _dbFactory;
        private Button[] dayButtons = new Button[42];
        private int currentMonth;
        private int currentYear;
        private TextBox targetTextBox = null;
        private List<CdpDependencia> _cdps = new List<CdpDependencia>();

        public DateTime FechaInicio { get; private set; }
        public DateTime FechaFin { get; private set; }
        public string Cdp { get; private set; }

        public FormCumplidos(dynamic workbook, Func<IDbConnection> dbFactory)
        {
            _workbook = workbook;
            _dbFactory = dbFactory;
            InitializeComponent();
            InitializeCalendarGrid();
            AttachEvents();
            this.Load += FormCumplidos_Load;
        }

        private void InitializeCalendarGrid()
        {
            int btnWidth = 49;
            int btnHeight = 31;

            for (int row = 0; row < 6; row++)
            {
                for (int col = 0; col < 7; col++)
                {
                    int index = row * 7 + col;
                    Button btnDay = new Button
                    {
                        Size = new Size(btnWidth, btnHeight),
                        Location = new Point(col * btnWidth, row * btnHeight),
                        FlatStyle = FlatStyle.Flat,
                        Font = new Font("Segoe UI", 10F),
                        BackColor = Color.White,
                        Cursor = Cursors.Hand,
                        Margin = new Padding(0),
                        Padding = new Padding(0)
                    };
                    btnDay.FlatAppearance.BorderSize = 0;
                    btnDay.Click += BtnDay_Click;

                    dayButtons[index] = btnDay;
                    pnlDaysGrid.Controls.Add(btnDay);
                }
            }
        }

        private void AttachEvents()
        {
            btnPrevMonth.Click += delegate (object s, EventArgs e)
            {
                currentMonth--;
                if (currentMonth < 1) { currentMonth = 12; currentYear--; }
                BuildCalendar(currentYear, currentMonth);
            };

            btnNextMonth.Click += delegate (object s, EventArgs e)
            {
                currentMonth++;
                if (currentMonth > 12) { currentMonth = 1; currentYear++; }
                BuildCalendar(currentYear, currentMonth);
            };

            btnCalInicio.Click += delegate (object s, EventArgs e)
            {
                txtFechaInicio.Focus();
                ToggleCalendar(txtFechaInicio);
            };

            btnCalFinal.Click += delegate (object s, EventArgs e)
            {
                txtFechaFinal.Focus();
                ToggleCalendar(txtFechaFinal);
            };

            txtFechaInicio.Enter += TextBox_Enter;
            txtFechaInicio.Leave += TextBox_Leave;
            txtFechaFinal.Enter += TextBox_Enter;
            txtFechaFinal.Leave += TextBox_Leave;

            txtFechaInicio.KeyPress += TextBox_KeyPress;
            txtFechaFinal.KeyPress += TextBox_KeyPress;

            txtFechaInicio.Validating += TextBox_ValidatingDate;
            txtFechaFinal.Validating += TextBox_ValidatingDate;

            cmbCDP.SelectedIndexChanged += CmbCDP_SelectedIndexChanged;
            btnGenerarSoportes.Click += BtnGenerarSoportes_Click;
        }

        private void FormCumplidos_Load(object sender, EventArgs e)
        {
            DateTime hoy = DateTime.Now.Date;
            DateTime min;
            DateTime max;
            string detalle;

            if (SoportesConsultas.LeerRangoFechas(_workbook, out min, out max, out detalle))
            {
                txtFechaInicio.Text = min.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                txtFechaFinal.Text = max.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                currentMonth = min.Month;
                currentYear = min.Year;
            }
            else
            {
                txtFechaInicio.Text = hoy.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                txtFechaFinal.Text = hoy.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                currentMonth = hoy.Month;
                currentYear = hoy.Year;
            }

            BuildCalendar(currentYear, currentMonth);
            CargarCdp();
        }

        private void CargarCdp()
        {
            var repo = new CdpDependenciaRepository(_dbFactory());
            var r = repo.GetAll();
            if (r.IsFailure)
            {
                LoggerHelper.Error("FormCumplidos: cdpDependencias: " + r.Error);
                MessageBox.Show("No se pudieron cargar los CDP: " + r.Error, App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _cdps = r.Value
                .Where(c => c.Activo != 0 && !string.IsNullOrWhiteSpace(c.CdpNum))
                .OrderBy(c => c.CdpNum)
                .ToList();

            cmbCDP.Items.Clear();
            foreach (CdpDependencia c in _cdps)
            {
                cmbCDP.Items.Add(c.CdpNum);
            }

            if (cmbCDP.Items.Count > 0)
            {
                cmbCDP.SelectedIndex = 0;
            }
            else
            {
                MessageBox.Show("No hay CDP activos en cdpDependencias.", App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void TextBox_Enter(object sender, EventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null)
            {
                tb.BackColor = Color.LightYellow;
                ToggleCalendar(tb);
            }
        }

        private void TextBox_Leave(object sender, EventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null)
            {
                tb.BackColor = SystemColors.Window;
            }
        }

        private void TextBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '/')
            {
                e.Handled = true;
            }
        }

        private void TextBox_ValidatingDate(object sender, System.ComponentModel.CancelEventArgs e)
        {
            TextBox tb = sender as TextBox;
            if (tb != null && !string.IsNullOrWhiteSpace(tb.Text))
            {
                string[] validFormats = { "dd/MM/yyyy", "d/M/yyyy", "d/MM/yyyy", "dd/M/yyyy" };
                DateTime dt;
                if (DateTime.TryParseExact(tb.Text, validFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                {
                    tb.Text = dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                    ValidarSecuenciaFechas();
                }
                else
                {
                    MessageBox.Show("El formato de la fecha debe ser DD/MM/YYYY.", "Formato Inválido",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    tb.Text = string.Empty;
                }
            }
        }

        private void ValidarSecuenciaFechas()
        {
            if (!string.IsNullOrWhiteSpace(txtFechaInicio.Text) && !string.IsNullOrWhiteSpace(txtFechaFinal.Text))
            {
                DateTime dInicio;
                DateTime dFin;
                if (DateTime.TryParseExact(txtFechaInicio.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dInicio) &&
                    DateTime.TryParseExact(txtFechaFinal.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dFin))
                {
                    if (dInicio > dFin)
                    {
                        MessageBox.Show("La fecha de inicio no puede ser mayor que la final.", "Secuencia Inválida",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        txtFechaFinal.Text = string.Empty;
                    }
                }
            }
        }

        private void BuildCalendar(int year, int month)
        {
            DateTime firstDayOfMonth = new DateTime(year, month, 1);
            int daysInMonth = DateTime.DaysInMonth(year, month);
            int startDayOfWeek = (int)firstDayOfMonth.DayOfWeek;

            string monthName = firstDayOfMonth.ToString("MMMM").ToUpper();
            lblMonthYear.Text = monthName + " " + year.ToString();

            DateTime prevMonthDate = firstDayOfMonth.AddMonths(-1);
            int daysInPrevMonth = DateTime.DaysInMonth(prevMonthDate.Year, prevMonthDate.Month);

            for (int i = 0; i < 42; i++)
            {
                Button btn = dayButtons[i];
                btn.Tag = null;

                if (i < startDayOfWeek)
                {
                    int day = daysInPrevMonth - (startDayOfWeek - 1 - i);
                    btn.Text = day.ToString();
                    btn.ForeColor = Color.Gray;
                    btn.BackColor = Color.White;
                }
                else if (i >= startDayOfWeek + daysInMonth)
                {
                    int day = i - (startDayOfWeek + daysInMonth) + 1;
                    btn.Text = day.ToString();
                    btn.ForeColor = Color.Gray;
                    btn.BackColor = Color.White;
                }
                else
                {
                    int day = i - startDayOfWeek + 1;
                    btn.Text = day.ToString();
                    btn.ForeColor = Color.Black;
                    btn.BackColor = Color.White;
                    btn.Tag = new DateTime(year, month, day);

                    if (year == DateTime.Now.Year && month == DateTime.Now.Month && day == DateTime.Now.Day)
                    {
                        btn.BackColor = Color.LightBlue;
                    }
                }
            }
        }

        private void ToggleCalendar(TextBox target)
        {
            this.targetTextBox = target;
            DateTime dt;
            if (DateTime.TryParseExact(target.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out dt)
                || DateTime.TryParse(target.Text, out dt))
            {
                currentMonth = dt.Month;
                currentYear = dt.Year;
            }
            else
            {
                currentMonth = DateTime.Now.Month;
                currentYear = DateTime.Now.Year;
            }

            BuildCalendar(currentYear, currentMonth);
        }

        private void BtnDay_Click(object sender, EventArgs e)
        {
            try
            {
                Button btn = sender as Button;
                if (btn != null && btn.Tag != null && targetTextBox != null)
                {
                    DateTime dt = (DateTime)btn.Tag;
                    targetTextBox.Text = dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                    ValidarSecuenciaFechas();
                    targetTextBox = null;
                }
            }
            catch (Exception ex)
            {
                LoggerHelper.Error("Error al seleccionar día en el calendario", ex);
            }
        }

        private void CmbCDP_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (cmbCDP.SelectedItem == null)
                {
                    return;
                }

                string cdpNum = cmbCDP.SelectedItem.ToString();
                CdpDependencia match = _cdps.FirstOrDefault(c => string.Equals(c.CdpNum, cdpNum, StringComparison.OrdinalIgnoreCase));

                lblCDPValue.Text = cdpNum;
                lblCDPDependencia.Text = match == null || string.IsNullOrWhiteSpace(match.Dependencia)
                    ? "DEPENDENCIA"
                    : match.Dependencia;

                string fullDesc = match == null || string.IsNullOrWhiteSpace(match.DependenciaFull)
                    ? "DESCRIPCION"
                    : match.DependenciaFull;

                lblCDPDependenciaDescripcion.Text = fullDesc.Length > 38 ? fullDesc.Substring(0, 38) : fullDesc;
                Cdp = cdpNum;
            }
            catch (Exception ex)
            {
                LoggerHelper.Error("Error al cambiar CDP seleccionado", ex);
            }
        }

        private bool ValidarEntradas()
        {
            DateTime d1;
            if (!DateTime.TryParseExact(txtFechaInicio.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out d1))
            {
                MessageBox.Show("Fecha de inicio no es válida. Use DD/MM/YYYY", App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            DateTime d2;
            if (!DateTime.TryParseExact(txtFechaFinal.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out d2))
            {
                MessageBox.Show("Fecha final no es válida. Use DD/MM/YYYY", App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (d1 > d2)
            {
                MessageBox.Show("La fecha de inicio no puede ser mayor que la final.", App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (cmbCDP.SelectedItem == null)
            {
                MessageBox.Show("Seleccione un CDP válido.", App.APP_NAME,
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            return true;
        }

        private void BtnGenerarSoportes_Click(object sender, EventArgs e)
        {
            if (!ValidarEntradas())
            {
                return;
            }

            FechaInicio = DateTime.ParseExact(txtFechaInicio.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture);
            FechaFin = DateTime.ParseExact(txtFechaFinal.Text, "dd/MM/yyyy", CultureInfo.InvariantCulture);
            Cdp = cmbCDP.SelectedItem.ToString();

            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
