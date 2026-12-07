using System.Drawing;
using System.Windows.Forms;

namespace ConversorPDF.XLL.Academic.UI.Forms
{
    partial class FormCumplidos
    {
        private System.ComponentModel.IContainer components = null;

        private Label lblFechaInicio;
        private TextBox txtFechaInicio;
        private Button btnCalInicio;

        private Label lblFechaFinal;
        private TextBox txtFechaFinal;
        private Button btnCalFinal;

        private Label lblCambiarCDP;
        private ComboBox cmbCDP;

        private Label lblCDPHeader;
        private Label lblCDPValue;
        private Label lblCDPDependencia;
        private Label lblCDPDependenciaDescripcion;

        private Button btnGenerarSoportes;

        private Panel pnlCalendar;
        private Label lblMonthYear;
        private Button btnPrevMonth;
        private Button btnNextMonth;
        private Panel pnlDaysHeader;
        private Panel pnlDaysGrid;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.SuspendLayout();

            int leftColX = 15;
            int rightColX = 260;

            this.lblFechaInicio = new Label { Text = "Fecha de Inicio:", Location = new Point(leftColX, 15), AutoSize = true, Font = new Font("Segoe UI", 9F) };
            this.txtFechaInicio = new TextBox { Location = new Point(leftColX, 35), Size = new Size(180, 25), Font = new Font("Segoe UI", 12F) };
            this.btnCalInicio = new Button { Text = "📅", Location = new Point(200, 34), Size = new Size(35, 27), Font = new Font("Segoe UI", 10F), FlatStyle = FlatStyle.System };

            this.lblFechaFinal = new Label { Text = "Fecha Final:", Location = new Point(leftColX, 75), AutoSize = true, Font = new Font("Segoe UI", 9F) };
            this.txtFechaFinal = new TextBox { Location = new Point(leftColX, 95), Size = new Size(180, 25), Font = new Font("Segoe UI", 12F) };
            this.btnCalFinal = new Button { Text = "📅", Location = new Point(200, 94), Size = new Size(35, 27), Font = new Font("Segoe UI", 10F), FlatStyle = FlatStyle.System };

            this.lblCambiarCDP = new Label { Text = "Cambiar CDP:", Location = new Point(leftColX, 140), AutoSize = true, Font = new Font("Segoe UI", 9F) };
            this.cmbCDP = new ComboBox { Location = new Point(leftColX, 160), Size = new Size(100, 25), Font = new Font("Segoe UI", 10F), DropDownStyle = ComboBoxStyle.DropDownList };

            this.lblCDPHeader = new Label { Text = "CDP:", Location = new Point(130, 140), AutoSize = true, Font = new Font("Segoe UI", 9F) };
            this.lblCDPValue = new Label { Text = "----", Location = new Point(130, 155), AutoSize = true, Font = new Font("Segoe UI", 24F, FontStyle.Regular), ForeColor = Color.Black };

            this.lblCDPDependencia = new Label { Text = "DEPENDENCIA", Location = new Point(leftColX, 195), AutoSize = true, Font = new Font("Segoe UI", 9F, FontStyle.Bold), ForeColor = Color.Black };
            this.lblCDPDependenciaDescripcion = new Label { Text = "DESCRIPCION", Location = new Point(leftColX, 215), AutoSize = true, Font = new Font("Segoe UI", 8F), ForeColor = Color.DimGray };

            this.btnGenerarSoportes = new Button { Text = "GENERAR CUMPLIDOS E INFORMES", Location = new Point(leftColX, 260), Size = new Size(220, 35), Font = new Font("Segoe UI", 9F), FlatStyle = FlatStyle.Flat, BackColor = Color.LightBlue, Visible = true };

            this.pnlCalendar = new Panel { Location = new Point(rightColX, 15), Size = new Size(345, 280), BorderStyle = BorderStyle.FixedSingle, BackColor = Color.White };

            Panel pnlCalHeaderBg = new Panel { Location = new Point(0, 0), Size = new Size(345, 60), BackColor = Color.DarkBlue };
            this.pnlCalendar.Controls.Add(pnlCalHeaderBg);

            this.lblMonthYear = new Label { Text = "MES AÑO", Location = new Point(15, 15), AutoSize = true, Font = new Font("Segoe UI", 16F, FontStyle.Regular), ForeColor = Color.White, BackColor = Color.Transparent };
            pnlCalHeaderBg.Controls.Add(this.lblMonthYear);

            this.btnPrevMonth = new Button { Text = "◀", Location = new Point(275, 15), Size = new Size(25, 25), FlatStyle = FlatStyle.Flat, ForeColor = Color.White, BackColor = Color.DarkBlue, Cursor = Cursors.Hand };
            this.btnPrevMonth.FlatAppearance.BorderSize = 0;
            this.btnNextMonth = new Button { Text = "▶", Location = new Point(305, 15), Size = new Size(25, 25), FlatStyle = FlatStyle.Flat, ForeColor = Color.White, BackColor = Color.DarkBlue, Cursor = Cursors.Hand };
            this.btnNextMonth.FlatAppearance.BorderSize = 0;
            pnlCalHeaderBg.Controls.Add(this.btnPrevMonth);
            pnlCalHeaderBg.Controls.Add(this.btnNextMonth);

            this.pnlDaysHeader = new Panel { Location = new Point(0, 60), Size = new Size(345, 25), BackColor = Color.DarkBlue };
            string[] days = { "DOM", "LUN", "MAR", "MIE", "JUE", "VIE", "SAB" };
            for (int i = 0; i < 7; i++)
            {
                Label lblDay = new Label { Text = days[i], Location = new Point(i * 49, 5), Size = new Size(49, 15), Font = new Font("Segoe UI", 8F), ForeColor = Color.White, TextAlign = ContentAlignment.MiddleCenter };
                this.pnlDaysHeader.Controls.Add(lblDay);
            }
            this.pnlCalendar.Controls.Add(this.pnlDaysHeader);

            this.pnlDaysGrid = new Panel { Location = new Point(0, 85), Size = new Size(345, 190), BackColor = Color.White };
            this.pnlCalendar.Controls.Add(this.pnlDaysGrid);

            this.ClientSize = new Size(625, 385);
            this.Controls.Add(this.lblFechaInicio);
            this.Controls.Add(this.txtFechaInicio);
            this.Controls.Add(this.btnCalInicio);
            this.Controls.Add(this.lblFechaFinal);
            this.Controls.Add(this.txtFechaFinal);
            this.Controls.Add(this.btnCalFinal);
            this.Controls.Add(this.lblCambiarCDP);
            this.Controls.Add(this.cmbCDP);
            this.Controls.Add(this.lblCDPHeader);
            this.Controls.Add(this.lblCDPValue);
            this.Controls.Add(this.lblCDPDependencia);
            this.Controls.Add(this.lblCDPDependenciaDescripcion);
            this.Controls.Add(this.btnGenerarSoportes);
            this.Controls.Add(this.pnlCalendar);

            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FormCumplidos";
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Text = "GENERAR CUMPLIDOS E INFORMES";
            this.ResumeLayout(false);
            this.PerformLayout();
        }
    }
}
