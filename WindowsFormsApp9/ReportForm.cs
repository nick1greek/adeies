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
    public partial class ReportForm : Form
    {
        private DataTable _dt;
        public ReportForm(DataTable dt)
        {
            InitializeComponent();
            _dt = dt;
        }

        private void ReportForm_Load(object sender, EventArgs e)
        {
            reportViewer1.LocalReport.ReportPath = "Report1.rdlc";

            ReportDataSource rds = new ReportDataSource("adeiesDataSet", _dt);

            reportViewer1.LocalReport.DataSources.Clear();
            reportViewer1.LocalReport.DataSources.Add(rds);

            reportViewer1.RefreshReport();
            //this.reportViewer1.RefreshReport();
        }

        
    }
}
