using Google.Protobuf.WellKnownTypes;
using Microsoft.Reporting.WinForms;
using MySql.Data.MySqlClient;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace WindowsFormsApp9
{
    public partial class Form1 : Form
    {
        MySql.Data.MySqlClient.MySqlConnection conn;
        string connStr;
        DataTable adeiesTable;
        MySqlDataAdapter adeiesAdapter;

        DataTable stoixeiaTable;
        MySqlDataAdapter stoixeiaAdapter;

        int AM;

        private string _username;
        public Form1(string username)
        {
            InitializeComponent();
            _username=username;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
             connStr ="server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            
             conn = new MySql.Data.MySqlClient.MySqlConnection(connStr);
            try
            {
                conn.Open();
            }
            catch { }

            LoadStoixeia();
            
            
            //comboBox1.SelectedValue = 229627   ;

            textBox2.ReadOnly = true;

            //this.reportViewer1.RefreshReport();
        }

        private void LoadStoixeia()
        {
            string queryString = @"
            SELECT AM,EPWNYMO, ONOMA, PATRWNYMO, MHTRWNYMO, KLADOS, ORGANIKH_THESH, SXOLEIO_POY_YPHRETEI, SEX, KINHTO, EPWNYMO_AIT, ONOMA_AIT, THLEFWNO,
                   CONCAT(EPWNYMO,' ',ONOMA,' ',PATRWNYMO,' ',KLADOS) AS FullName
            FROM stoixeia
            ORDER BY EPWNYMO ASC, ONOMA ASC, PATRWNYMO ASC";


            stoixeiaAdapter = new MySqlDataAdapter(queryString, conn);
            MySqlCommandBuilder stoixeiaBuilder = new MySqlCommandBuilder(stoixeiaAdapter);

            stoixeiaTable = new DataTable();
            stoixeiaAdapter.Fill(stoixeiaTable);

            comboBox1.DataSource = stoixeiaTable;

            //DataTable table = stoixeia.Tables["stoixeia"];

            comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox1.AutoCompleteSource = AutoCompleteSource.ListItems;

            //comboBox1.DataSource = stoixeia.Tables["stoixeia"];

            // 2. Ορίζεις ποια στήλη θα βλέπει ο χρήστης
            comboBox1.DisplayMember = "FullName";


            comboBox1.ValueMember = "AM";
        }

        private void comboBox1_SelectedValueChanged(object sender, EventArgs e)

        {
            

            if (comboBox1.SelectedValue != null && comboBox1.SelectedValue is int)
            {
                AM = (int)comboBox1.SelectedValue;
                textBox1.Text = comboBox1.SelectedValue.ToString();
                if (comboBox1.SelectedItem is DataRowView row)
                {
                    textBox2.Text = row["AM"].ToString();
                    textBox3.Text = row["EPWNYMO"].ToString();
                    textBox4.Text = row["ONOMA"].ToString();
                    textBox5.Text = row["PATRWNYMO"].ToString();
                    textBox6.Text = row["MHTRWNYMO"].ToString();
                    textBox10.Text = row["EPWNYMO_AIT"].ToString();
                    textBox9.Text = row["ONOMA_AIT"].ToString();
                    textBox8.Text = row["KLADOS"].ToString();
                    textBox7.Text = row["ORGANIKH_THESH"].ToString();
                    textBox11.Text = row["SXOLEIO_POY_YPHRETEI"].ToString();
                    textBox13.Text = row["THLEFWNO"].ToString();
                    textBox12.Text = row["KINHTO"].ToString();
                    //checkBox1.Checked= row["SEX"].ToString();
                    if (row["SEX"].ToString() == "1")
                    {
                        checkBox1.Checked = true;
                    }
                    else
                    {
                        checkBox1.Checked = false;
                    }

                }
                LoadAdeies();
            }

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (!int.TryParse(textBox1.Text, out int typedAM))
            {
                comboBox1.SelectedIndex = -1; // αν δεν είναι έγκυρος αριθμός
                return;
            }

            AM = typedAM;

            DataTable dt = comboBox1.DataSource as DataTable;
            if (dt == null) return;

            // Τώρα η σύγκριση είναι int με int
            DataRow[] rows = dt.Select($"AM = {typedAM}");

            if (rows.Length > 0)
            {
                comboBox1.SelectedValue = rows[0]["AM"];

                //if (comboBox1.SelectedItem is DataRowView row)
                //{
                   // textBox2.Text = row["AM"].ToString();
                   // textBox3.Text = row["EPWNYMO"].ToString();
                   // textBox4.Text = row["ONOMA"].ToString();
                   // textBox5.Text = row["PATRWNYMO"].ToString();
                    //textBox6.Text = row["MHTRWNYMO"].ToString();
                //}
                //LoadAdeies();
            }
            else
            {
                comboBox1.SelectedIndex = -1;
            }
        }


        private void LoadAdeies()
        {
            
                string query = "SELECT adeies.* FROM adeies WHERE AM = @AM";

                adeiesAdapter = new MySqlDataAdapter(query, conn);
                adeiesAdapter.SelectCommand.Parameters.AddWithValue("@AM", AM);

                // VERY IMPORTANT → Needed for automatic update
                MySqlCommandBuilder builder = new MySqlCommandBuilder(adeiesAdapter);

                adeiesTable = new DataTable();
                adeiesAdapter.Fill(adeiesTable);
                

                dataGridView1.DataSource = adeiesTable;
                //dataGridView1.Dock = DockStyle.Fill;

            // Optional: Make OrderId readonly
            //dataGridView1.Columns["AM"].ReadOnly = true;

                dataGridView1.AutoGenerateColumns = false;

                dataGridView1.Columns.Clear();

                DataGridViewTextBoxColumn colAR_PROTOCOL = new DataGridViewTextBoxColumn();
                colAR_PROTOCOL.Name = "AR_PROTOCOL";
                colAR_PROTOCOL.HeaderText = "ΑΡ_ΠΡΩΤΟΚΟΛΛΟΥ";
                colAR_PROTOCOL.DataPropertyName = "AR_PROTOCOL";   // must match property name in your data source
                dataGridView1.Columns.Add(colAR_PROTOCOL);

                CalendarColumn colDATE_PROTOCOL = new CalendarColumn();
                colDATE_PROTOCOL.Name = "DATE_PROTOCOL";
                colDATE_PROTOCOL.HeaderText = "ΗΜΕΡΟΜΗΝΙΑ ΠΡΩΤΟΚΟΛΛΟΥ";
                colDATE_PROTOCOL.DataPropertyName = "DATE_PROTOCOL";
                dataGridView1.Columns.Add(colDATE_PROTOCOL);


                DataGridViewTextBoxColumn colLEAVE_NO = new DataGridViewTextBoxColumn();
                colLEAVE_NO.Name = "LEAVE_NO";
                colLEAVE_NO.HeaderText = "ΚΩΔΙΚΟΣ ΑΔΕΙΑΣ";
                colLEAVE_NO.DataPropertyName = "LEAVE_NO";
                dataGridView1.Columns.Add(colLEAVE_NO);

                CalendarColumn colAPO = new CalendarColumn();
                colAPO.Name = "APO";
                colAPO.HeaderText = "ΑΠΟ";
                colAPO.DataPropertyName = "APO";
                dataGridView1.Columns.Add(colAPO);

                CalendarColumn colEWS = new CalendarColumn();
                colEWS.Name = "EWS";
                colEWS.HeaderText = "ΕΩΣ";
                colEWS.DataPropertyName = "EWS";
                dataGridView1.Columns.Add(colEWS);

                DataGridViewTextBoxColumn colDAYS = new DataGridViewTextBoxColumn();
                colDAYS.Name = "DAYS";
                colDAYS.HeaderText = "ΗΜΕΡΕΣ";
                colDAYS.DataPropertyName = "DAYS";
                dataGridView1.Columns.Add(colDAYS);



            
        }

        private void buttonSave_Click(object sender, EventArgs e)
        {
            try
            {

                // ----- Update stoixeia -----
                if (comboBox1.SelectedItem is DataRowView row)
                {
                    row["EPWNYMO"] = textBox3.Text;
                    row["ONOMA"] = textBox4.Text;
                    row["PATRWNYMO"] = textBox5.Text;
                    row["MHTRWNYMO"] = textBox6.Text;
                }

                stoixeiaAdapter.Update(stoixeiaTable);

                dataGridView1.EndEdit();
                //adeiesBS.EndEdit();
                foreach (DataRow row2 in adeiesTable.Rows)
                {
                    if (row2.RowState == DataRowState.Added)
                    {
                        row2["AM"] = AM; // AM of the currently selected person
                    }
                }

                int rows = adeiesAdapter.Update(adeiesTable);

                MessageBox.Show(rows + " record(s) updated successfully in adeies table!");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        private void btnReport_Click(object sender, EventArgs e)
        {
            ReportForm frm = new ReportForm(adeiesTable);
            frm.ShowDialog();
        }

        private void buttonChangeAM_Click(object sender, EventArgs e)
        {
            using (InputAMDialog dlg = new InputAMDialog())
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    // Validate numeric input
                    if (!int.TryParse(dlg.UserInput1, out int oldAMInt) ||
                        !int.TryParse(dlg.UserInput2, out int newAMInt))
                    {
                        MessageBox.Show("Τα ΑΜ πρέπει να είναι αριθμοί.");
                        textBox1.Clear();
                        textBox2.Clear();
                        return;
                    }

                    if (EmployeeExists(oldAMInt)){
                        if (!EmployeeExists(newAMInt))
                        {
                            MessageBox.Show("Ο υπάλληλος με ΑΜ: " + dlg.UserInput1 + " πράγματι υπάρχει και ο " + dlg.UserInput2 + " δεν υπάρχει!");
                            UpdateEmployeeAM(oldAMInt, newAMInt);

                        }
                        
                    }

                    //MessageBox.Show("You entered: " + value);
                }
            }
            LoadStoixeia();
            LoadAdeies();
        }

        private bool EmployeeExists(int am)
        {
            string connectionString = "server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek;";

            using (MySqlConnection con = new MySqlConnection(connectionString))
            {
                string query = "SELECT COUNT(*) FROM stoixeia WHERE AM = @am";

                using (MySqlCommand cmd = new MySqlCommand(query, con))
                {
                    cmd.Parameters.AddWithValue("@am", am);

                    con.Open();
                    object result = cmd.ExecuteScalar();
                    int count = Convert.ToInt32(result);

                    return count > 0;
                }
            }
        }

        private void UpdateEmployeeAM(int oldAM, int newAM)
        {
            using (MySqlConnection con = new MySqlConnection(connStr))
            {
                con.Open();

                using (MySqlTransaction transaction = con.BeginTransaction())
                {
                    try
                    {
                        // 1️⃣ Update child table FIRST
                        string query1 = @"
                UPDATE adeies
                SET AM = @newAM
                WHERE AM = @oldAM;";

                        using (MySqlCommand cmd1 = new MySqlCommand(query1, con, transaction))
                        {
                            cmd1.Parameters.AddWithValue("@newAM", newAM);
                            cmd1.Parameters.AddWithValue("@oldAM", oldAM);
                            cmd1.ExecuteNonQuery();
                        }

                        // 2️⃣ Update parent table
                        string query2 = @"
                UPDATE stoixeia
                SET AM = @newAM
                WHERE AM = @oldAM;";

                        using (MySqlCommand cmd2 = new MySqlCommand(query2, con, transaction))
                        {
                            cmd2.Parameters.AddWithValue("@newAM", newAM);
                            cmd2.Parameters.AddWithValue("@oldAM", oldAM);
                            cmd2.ExecuteNonQuery();
                        }

                        transaction.Commit();
                    }
                    catch
                    {
                        transaction.Rollback();
                        throw;
                    }
                }
            }
        }

        private void Form1_FormClosed(object sender, FormClosedEventArgs e)
        {
            Application.Exit(); // exit app when main form closes
        }
    }
}
