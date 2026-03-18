using Microsoft.Reporting.WinForms;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace WindowsFormsApp9
{
    public partial class ReportForm2 : Form
    {
        private DataTable _dt;
        public ReportForm2(DataTable dt)
        {
            InitializeComponent();
            _dt = dt;
        }

        private void ReportForm2_Load(object sender, EventArgs e)
        {
            reportViewer1.LocalReport.ReportPath = "Report2.rdlc";

            ReportDataSource rds = new ReportDataSource("EidosAdeiasDataSet", _dt);

            reportViewer1.LocalReport.DataSources.Clear();
            reportViewer1.LocalReport.DataSources.Add(rds);

            this.reportViewer1.RefreshReport();
        }
    }
}
