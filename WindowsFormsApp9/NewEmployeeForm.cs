using MySql.Data.MySqlClient;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;

namespace WindowsFormsApp9
{
    public partial class NewEmployeeForm : Form
    {


        private DataTable _stoixeiaTable;
        public string newAM { get; private set; }

        public NewEmployeeForm(DataTable stoixeiaTable)
        {
            InitializeComponent();
            _stoixeiaTable = stoixeiaTable;
        }

        private void NewEmployeeForm_Load(object sender, EventArgs e)
        {
            // Standard modal dialog behavior
            buttonOK.DialogResult = DialogResult.OK;
            buttonCancel.DialogResult = DialogResult.Cancel;

            this.AcceptButton = buttonOK;    // Enter triggers OK
            this.CancelButton = buttonCancel; // Esc triggers Cancel

            this.EmployeeTypeComboBox.Items.AddRange(new string[]
            {
                "Διοικητικός",
                 "Εκπαιδευτικός Μόνιμος",
                 "Αναπληρωτής Τακτικού",
                "Αναπληρωτής ΕΣΠΑ Π.Ε.Π. ΑΤΤΙΚΗ",
                "Αναπληρωτής ΕΣΠΑ ΚΟΙΝΩΝΙΚΗ ΣΥΝΟΧΗ"
             });

            string queryString2 = @"
SELECT * FROM schools";

            String connStr = "server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            //connStr = "server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            var conn = new MySql.Data.MySqlClient.MySqlConnection(connStr);
            try
            {
                conn.Open();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }


            // Δημιουργία Adapter και DataTable
            var SchoolsTable = new DataTable();
            MySqlDataAdapter SchoolsAdapter = new MySqlDataAdapter(queryString2, conn);
            SchoolsAdapter.Fill(SchoolsTable);


            comboBoxOrganiki.DataSource = SchoolsTable;
            comboBoxOrganiki.DisplayMember = "school";
            comboBoxOrganiki.ValueMember = "school"; // since you're storing the string itself
            comboBoxOrganiki.DropDownStyle = ComboBoxStyle.DropDownList;
            
        }

        

        private void buttonOK_Click_1(object sender, EventArgs e)
        {
            //MessageBox.Show("buttonOK_Click fired");
            try
            {
                // Validate required fields (example: AM, ONOMA, EPWNYMO)
                if (string.IsNullOrWhiteSpace(textBox2.Text) ||
                    string.IsNullOrWhiteSpace(textBox3.Text) ||
                    string.IsNullOrWhiteSpace(textBox4.Text))
                {
                    MessageBox.Show("Παρακαλώ συμπληρώστε AM, επώνυμο, όνομα.");
                    this.DialogResult = DialogResult.None; // prevent closing
                    return;
                }

                // Convert numeric fields
                if (!int.TryParse(textBox2.Text, out int am))
                {
                    MessageBox.Show("Το ΑΜ πρέπει να είναι αριθμός.");
                    this.DialogResult = DialogResult.None;
                    return;
                }

                // 3️⃣ Έλεγχος ότι το AM δεν υπάρχει ήδη στη DataTable
                if (_stoixeiaTable.Rows.Find(am) != null)
                {
                    MessageBox.Show("Υπάρχει ήδη υπάλληλος με το ίδιο ΑΜ.");
                    this.DialogResult = DialogResult.None;
                    return;
                }

                // Create new DataRow
                DataRow newRow = _stoixeiaTable.NewRow();
                newRow["TYPOS_YPAL"] = this.EmployeeTypeComboBox.SelectedItem;
                newRow["AM"] = am;
                newRow["EPWNYMO"] = textBox3.Text;
                newRow["ONOMA"] = textBox4.Text;
                newRow["PATRWNYMO"] = textBox5.Text;
                newRow["MHTRWNYMO"] = textBox6.Text;
                newRow["KLADOS"] = textBox8.Text;
                newRow["ORGANIKH_THESH"] = comboBoxOrganiki.SelectedValue;
                newRow["SXOLEIO_POY_YPHRETEI"] = textBox11.Text;
                newRow["SEX"] = checkBox1.Checked;
                newRow["KINHTO"] = textBox12.Text;
                newRow["EPWNYMO_AIT"] = textBox10.Text;
                newRow["ONOMA_AIT"] = textBox9.Text;
                newRow["THLEFWNO"] = textBox13.Text;

                // Add to parent DataTable
                _stoixeiaTable.Rows.Add(newRow);
                newAM = textBox2.Text;
                //MessageBox.Show("RowState after Add: " + newRow.RowState.ToString());

                // Form will close automatically because DialogResult = OK
            }
            catch (Exception ex)
            {
                MessageBox.Show("Σφάλμα κατά την εισαγωγή νέου υπαλλήλου: " + ex.Message);
                this.DialogResult = DialogResult.None; // prevent closing
            }

        }
    }
}
