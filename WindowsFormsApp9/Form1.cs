using Google.Protobuf.WellKnownTypes;
using Microsoft.Office.Interop.Word;
using Microsoft.Reporting.WinForms;
using Microsoft.ReportingServices.ReportProcessing.ReportObjectModel;
using MySql.Data.MySqlClient;
using Mysqlx.Crud;
using MySqlX.XDevAPI.Relational;
using Org.BouncyCastle.Asn1.Cmp;
using Org.BouncyCastle.Asn1.Cms;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using ZstdSharp.Unsafe;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.ToolBar;
using Application = System.Windows.Forms.Application;
using DataTable = System.Data.DataTable;
using Word = Microsoft.Office.Interop.Word;

namespace WindowsFormsApp9
{
    public partial class Form1 : Form
    {
        MySql.Data.MySqlClient.MySqlConnection conn;
        string connStr;
        DataTable adeiesTable;
        MySqlDataAdapter adeiesAdapter;

        DataTable kladoiTable;
        MySqlDataAdapter kladoiAdapter;

        DataTable titlosTable;
        MySqlDataAdapter titlosAdapter;

        DataTable stoixeiaTable;
        MySqlDataAdapter stoixeiaAdapter;

        DataRowView dr;

        DataTable kwdikoiAdeiwnTable;
        MySqlDataAdapter kwdikoiAdeiwnAdapter;

        DataTable SchoolsTable;
        MySqlDataAdapter SchoolsAdapter;

        String AM;
        int adeiesRowSelected;
        String epwnymo;
        String onoma;
        //int absenceLeaveNo;
        private BindingSource bsAdeies = new BindingSource();
        private string _username;

        private BindingSource bsTitlos = new BindingSource();

        BindingSource bsEmployees;
        BindingSource bsKwdikoiAdeiwn = new BindingSource();
        BindingSource bsKladoi = new BindingSource();

        private Word.Application _wordApp;
        private Word.Document _wordDoc;
        private bool _createdWordApp;


        public Form1(string username)
        {
            InitializeComponent();
            _username=username;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            textBox2.Tag = "AM";
            textBox3.Tag = "EPWNYMO";
            textBox4.Tag = "ONOMA";
            textBox5.Tag = "PATRWNYMO";
            textBox6.Tag = "MHTRWNYMO";
            textBox7.Tag = "ORGANIKH_THESH";
            comboBoxThesisYpiretisis.Tag = "SXOLEIO_POY_YPHRETEI";
            textBox8.Tag = "KLADOS";
            textBox9.Tag = "ONOMA_AIT";
            textBox10.Tag = "EPWNYMO_AIT";
            //textBox11.Tag = "SXOLEIO_POY_YPHRETEI";
            textBox12.Tag = "KINHTO";
            textBox13.Tag = "THLEFWNO";
            //connStr ="server=KT-484054;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            connStr = "server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            conn = new MySql.Data.MySqlClient.MySqlConnection(connStr);
            try
            {
                conn.Open();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }

            
            LoadStoixeia();
            //stoixeiaTable.RowDeleted += StoixeiaTable_RowDeleted;
            //stoixeiaTable.RowChanged += StoixeiaTable_RowChanged;
            

            //comboBox1.SelectedValue = 229627   ;

            textBox2.ReadOnly = true; //AM

            dataGridView1.AutoGenerateColumns = false;
            dataGridView1.DataSource = bsAdeies;

            // Create columns once
            if (dataGridView1.Columns.Count == 0)
            {
                dataGridView1.Columns.Clear();
                //IMEROM_AITISI
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "AR_PROTOCOL", DataPropertyName = "AR_PROTOCOL", HeaderText = "ΑΡ_ΠΡΩΤΟΚΟΛΛΟΥ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "DATE_PROTOCOL", DataPropertyName = "DATE_PROTOCOL", HeaderText = "ΗΜΕΡΟΜΗΝΙΑ ΠΡΩΤΟΚΟΛΛΟΥ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "IMEROM_AITISI", DataPropertyName = "IMEROM_AITISI", HeaderText = "ΗΜΕΡΟΜΗΝΙΑ ΑΙΤΗΣΗΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "LEAVE_NO", DataPropertyName = "LEAVE_NO", HeaderText = "ΚΩΔΙΚΟΣ ΑΔΕΙΑΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "APO", DataPropertyName = "APO", HeaderText = "ΑΠΟ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "EWS", DataPropertyName = "EWS", HeaderText = "ΕΩΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "DAYS", DataPropertyName = "DAYS", HeaderText = "ΗΜΕΡΕΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "PROS_A_THMIA", DataPropertyName = "PROS_A_THMIA", HeaderText = "ΠΡΟΣ Α'ΘΜΙΑ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "APO_A_THMIA", DataPropertyName = "APO_A_THMIA", HeaderText = "ΑΠΟ Α'ΘΜΙΑ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "HMERES_NOSHLEIAS", DataPropertyName = "HMERES_NOSHLEIAS", HeaderText = "ΗΜΕΡΕΣ ΝΟΣΗΛΕΙΑΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "BEBAIWSH", DataPropertyName = "BEBAIWSH", HeaderText = "ΒΕΒΑΙΩΣΗ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "FOREAS_BEBAIWSHS", DataPropertyName = "FOREAS_BEBAIWSHS", HeaderText = "ΦΟΡΕΑΣ ΒΕΒΑΙΩΣΗΣ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "HMER_TOKETOU", DataPropertyName = "HMER_TOKETOU", HeaderText = "ΗΜΕΡΟΜΗΝΙΑ ΤΟΚΕΤΟΥ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "child_no", DataPropertyName = "child_no", HeaderText = "ΑΡΙΘΜ. ΤΕΚΝΟΥ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "child_birth_date", DataPropertyName = "child_birth_date", HeaderText = "ΗΜΕΡΟΜ. ΓΕΝΝ. ΤΕΚΝΟΥ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "AAA_salary_start_date", DataPropertyName = "AAA_salary_start_date", HeaderText = "ΗΜΕΡΟΜ. ΕΝΑΡΞΗΣ ΜΙΣΘΟΥ ΑΑΑ" });
                dataGridView1.Columns.Add(new DataGridViewTextBoxColumn { Name = "AAA_salary_end_date", DataPropertyName = "AAA_salary_end_date", HeaderText = "ΗΜΕΡΟΜ. ΛΗΞΗΣ ΜΙΣΘΟΥ ΑΑΑ" });


            }
            tabPage1.AutoScroll = true;
            tabPage2.AutoScroll = true;
            dataGridView1.DefaultCellStyle.Font = new System.Drawing.Font("Microsoft Sans Serif", 10, FontStyle.Bold);
            dataGridView1.DefaultCellStyle.ForeColor = Color.Black;
            dataGridView1.EnableHeadersVisualStyles = false;
            dataGridView1.ColumnHeadersDefaultCellStyle.Font =
            new System.Drawing.Font("Microsoft Sans Serif", 10);
            dataGridView1.ColumnHeadersDefaultCellStyle.ForeColor = Color.Blue;
            dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            dataGridView1.ScrollBars = ScrollBars.Both;

            /*dataGridView1.DefaultValuesNeeded += (s, ev) =>
            {
                ev.Row.Cells["APO"].Value = DateTime.Now;
            };*/

            dataGridView2.AutoGenerateColumns = false;
            dataGridView2.DataSource = bsKladoi;
            if (dataGridView2.Columns.Count == 0)
            {
                dataGridView2.Columns.Clear();

                dataGridView2.Columns.Add(new DataGridViewTextBoxColumn { Name = "KLADOS", DataPropertyName = "KLADOS", HeaderText = "ΚΛΑΔΟΣ" });
                dataGridView2.Columns.Add(new DataGridViewTextBoxColumn { Name = "PERIGRAFH", DataPropertyName = "PERIGRAFH", HeaderText = "ΠΕΡΙΓΡΑΦΗ" });
                dataGridView2.Columns[1].Width = 500;
            }

            dataGridView2.DefaultCellStyle.Font = new System.Drawing.Font("Microsoft Sans Serif", 10, FontStyle.Bold);
            dataGridView2.DefaultCellStyle.ForeColor = Color.Black;

            LoadTitlos();
            LoadKwdikoiAdeiwn();
            LoadKladoi();
            radioButton1.Checked = true; 
            radioButton2.Checked = false;
            tableLayoutPanel4.Visible = true;
            dataGridView2.Visible = false;
            buttonTransferToWord.Enabled = false;

        }

        private void LoadKwdikoiAdeiwn()
        {
            string queryString = @"SELECT KWDIKOS_ADEIAS, THEMA, LEKTIKO, d1, d2, d3, d4,d5,d6,d7,d8,d9, d10 FROM eidos_adeias order by KWDIKOS_ADEIAS";

            kwdikoiAdeiwnTable = new DataTable();
            kwdikoiAdeiwnAdapter = new MySqlDataAdapter(queryString, conn);

            kwdikoiAdeiwnAdapter.MissingSchemaAction = MissingSchemaAction.AddWithKey;
            kwdikoiAdeiwnAdapter.Fill(kwdikoiAdeiwnTable);

            //DataGridViewComboBoxColumn col =(DataGridViewComboBoxColumn)dataGridView1.Columns["LEAVE_NO"];

            //col.DataSource = kwdikoiAdeiwnTable;
            //col.ValueMember = "KWDIKOS_ADEIAS";

            if (!kwdikoiAdeiwnTable.Columns.Contains("Display"))
            {
                kwdikoiAdeiwnTable.Columns.Add(
                    "Display",
                    typeof(string),
                    "KWDIKOS_ADEIAS + ' ' + THEMA"
                );
            }
            //col.DisplayMember = "KWDIKOS_ADEIAS";

            kwdikoiAdeiwnAdapter.UpdateCommand = new MySqlCommand(
@"UPDATE eidos_adeias SET
    THEMA=@THEMA,
    LEKTIKO=@LEKTIKO,
    d1=@d1,
    d2=@d2,
    d3=@d3,
    d4=@d4,
    d5=@d5,
    d6=@d6,
    d7=@d7,
    d8=@d8,
    d9=@d9,
    d10=@d10
WHERE KWDIKOS_ADEIAS=@KWDIKOS_ADEIAS", conn);

            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@THEMA", MySqlDbType.VarChar, 150, "THEMA");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@LEKTIKO", MySqlDbType.VarChar, 50, "LEKTIKO");

            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d1", MySqlDbType.VarChar, 250, "d1");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d2", MySqlDbType.VarChar, 250, "d2");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d3", MySqlDbType.VarChar, 250, "d3");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d4", MySqlDbType.VarChar, 250, "d4");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d5", MySqlDbType.VarChar, 250, "d5");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d6", MySqlDbType.VarChar, 250, "d6");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d7", MySqlDbType.VarChar, 250, "d7");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d8", MySqlDbType.VarChar, 250, "d8");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d9", MySqlDbType.VarChar, 250, "d9");
            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add("@d10", MySqlDbType.VarChar, 250, "d10");

            kwdikoiAdeiwnAdapter.UpdateCommand.Parameters.Add(
                "@KWDIKOS_ADEIAS",
                MySqlDbType.Int32,
                0,
                "KWDIKOS_ADEIAS"
            ).SourceVersion = DataRowVersion.Original;

            bsKwdikoiAdeiwn.DataSource = kwdikoiAdeiwnTable;

            //kwdikoiAdeiwnTable.PrimaryKey = new DataColumn[] { kwdikoiAdeiwnTable.Columns["KWDIKOS_ADEIAS"] };

            //var builder = new MySqlCommandBuilder(kwdikoiAdeiwnAdapter);
            //kwdikoiAdeiwnAdapter.InsertCommand = builder.GetInsertCommand();
            //kwdikoiAdeiwnAdapter.UpdateCommand = builder.GetUpdateCommand();
            //kwdikoiAdeiwnAdapter.DeleteCommand = builder.GetDeleteCommand();

            

            comboBox2.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox2.DataSource = bsKwdikoiAdeiwn;
            comboBox2.DisplayMember = "Display";
            comboBox2.ValueMember = "KWDIKOS_ADEIAS";

            textBox14.DataBindings.Clear();
            textBox14.DataBindings.Add("Text", bsKwdikoiAdeiwn, "THEMA", true);
            textBox15.DataBindings.Clear();
            textBox15.DataBindings.Add("Text", bsKwdikoiAdeiwn, "LEKTIKO", true);
            textBox16.DataBindings.Clear();
            textBox16.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d1", true);
            textBox17.DataBindings.Clear();
            textBox17.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d2", true);
            textBox18.DataBindings.Clear();
            textBox18.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d3", true);
            textBox19.DataBindings.Clear();
            textBox19.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d4", true);
            textBox20.DataBindings.Clear();
            textBox20.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d5", true);
            textBox21.DataBindings.Clear();
            textBox21.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d6", true);
            textBox22.DataBindings.Clear();
            textBox22.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d7", true);
            textBox23.DataBindings.Clear();
            textBox23.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d8", true);
            textBox24.DataBindings.Clear();
            textBox24.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d9", true);
            textBox25.DataBindings.Clear();
            textBox25.DataBindings.Add("Text", bsKwdikoiAdeiwn, "d10", true);


        }

        private void LoadTitlos()
        {
            string queryString = @"SELECT * FROM m_titlos";

            titlosTable=new DataTable();
            titlosAdapter= new MySqlDataAdapter(queryString, conn);

            titlosAdapter.Fill(titlosTable);

            bsTitlos.DataSource = titlosTable;

            var builder = new MySqlCommandBuilder(titlosAdapter);
            // This automatically sets:
            // da.UpdateCommand, da.InsertCommand, da.DeleteCommand

            t1.DataBindings.Add("Text", bsTitlos, "t1", true);
            t2.DataBindings.Add("Text", bsTitlos, "t2", true);
            t3.DataBindings.Add("Text", bsTitlos, "t3", true);
            t4.DataBindings.Add("Text", bsTitlos, "t4", true);
            t5.DataBindings.Add("Text", bsTitlos, "t5", true);
            t6.DataBindings.Add("Text", bsTitlos, "t6", true);
            t7.DataBindings.Add("Text", bsTitlos, "t7", true);
            t8.DataBindings.Add("Text", bsTitlos, "t8", true);
            t9.DataBindings.Add("Text", bsTitlos, "t9", true);
            t10.DataBindings.Add("Text", bsTitlos, "t10", true);
            t11.DataBindings.Add("Text", bsTitlos, "t11", true);

            t12.DataBindings.Add("Text", bsTitlos, "t12", true);
            t13.DataBindings.Add("Text", bsTitlos, "t13", true);
            t14.DataBindings.Add("Text", bsTitlos, "t14", true);
            t15.DataBindings.Add("Text", bsTitlos, "t15", true);
            t17.DataBindings.Add("Text", bsTitlos, "t17", true);
            t18.DataBindings.Add("Text", bsTitlos, "t18", true);

            t25.DataBindings.Add("Text", bsTitlos, "t25", true);
            t26.DataBindings.Add("Text", bsTitlos, "t26", true);
            
            t31.DataBindings.Add("Text", bsTitlos, "t31", true);
            t32.DataBindings.Add("Text", bsTitlos, "t32", true);
            //t33.DataBindings.Add("Text", bsTitlos, "t33", true);
            t33.ReadOnly = true;
            t33.Text =": " + _username;
            t34.DataBindings.Add("Text", bsTitlos, "t34", true);
            t35.DataBindings.Add("Text", bsTitlos, "t35", true);
            t36.DataBindings.Add("Text", bsTitlos, "t36", true);

            t27.DataBindings.Add("Text", bsTitlos, "t27", true);
            t28.DataBindings.Add("Text", bsTitlos, "t28", true);
            t29.DataBindings.Add("Text", bsTitlos, "t29", true);
            t30.DataBindings.Add("Text", bsTitlos, "t30", true);

            t37.DataBindings.Add("Text", bsTitlos, "t37", true);
            t38.DataBindings.Add("Text", bsTitlos, "t38", true);
            t39.DataBindings.Add("Text", bsTitlos, "t39", true);
            t40.DataBindings.Add("Text", bsTitlos, "t40", true);

        }
        private void LoadStoixeia()
        {
            string queryString = @"
SELECT *
FROM stoixeia
ORDER BY EPWNYMO ASC, ONOMA ASC, PATRWNYMO ASC";

            string queryString2 = @"
SELECT school FROM schools ORDER BY school ASC";


            // Δημιουργία Adapter και DataTable
            stoixeiaAdapter = new MySqlDataAdapter(queryString, conn);
            stoixeiaAdapter.MissingSchemaAction = MissingSchemaAction.AddWithKey;

            stoixeiaTable = new DataTable();
            stoixeiaAdapter.Fill(stoixeiaTable);

            SchoolsTable=new DataTable();
            MySqlDataAdapter SchoolsAdapter= new MySqlDataAdapter(queryString2, conn);
            SchoolsAdapter.Fill(SchoolsTable);

            
            // Computed column για display
            if (!stoixeiaTable.Columns.Contains("FullName"))
            {
                stoixeiaTable.Columns.Add(
                    "FullName",
                    typeof(string),
                    "EPWNYMO + ' ' + ONOMA + ' ' + ISNULL(PATRWNYMO, '') + ' ' + KLADOS"
                );
            }

            stoixeiaTable.PrimaryKey = new DataColumn[] { stoixeiaTable.Columns["AM"] };
            stoixeiaTable.Columns["TYPOS_YPAL"].MaxLength = 50; // ή όσο χρειάζεται


            // Auto-generate Insert/Update/Delete commands
            MySqlCommandBuilder builder = new MySqlCommandBuilder(stoixeiaAdapter);
            stoixeiaAdapter.UpdateCommand = builder.GetUpdateCommand();
            stoixeiaAdapter.InsertCommand = builder.GetInsertCommand();
            stoixeiaAdapter.DeleteCommand = builder.GetDeleteCommand();

            // ================================
            // BindingSource
            // ================================
            bsEmployees = new BindingSource();
            bsEmployees.DataSource = stoixeiaTable;

            // ================================
            // ComboBox navigation
            // ================================
            comboBox1.DataSource = bsEmployees;
            comboBox1.DisplayMember = "FullName";
            comboBox1.ValueMember = "AM";
            comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox1.AutoCompleteSource = AutoCompleteSource.ListItems;

            // ================================
            // TextBoxes / CheckBoxes bindings
            // ================================
            textBox1.DataBindings.Clear();
            textBox1.DataBindings.Add("Text", bsEmployees, "AM", true, DataSourceUpdateMode.Never); // textBox1 εκτός dirty

            //================================
            // EmployeeTypeComboBox
            // ================================
            EmployeeTypeComboBox.DataSource = new string[] { "Διοικητικός", "Εκπαιδευτικός Μόνιμος", "Αναπληρωτής Τακτικού", "Αναπληρωτής ΕΣΠΑ Π.Ε.Π. ΑΤΤΙΚΗ", "Αναπληρωτής ΕΣΠΑ ΚΟΙΝΩΝΙΚΗ ΣΥΝΟΧΗ" };
            EmployeeTypeComboBox.DataBindings.Clear();
            EmployeeTypeComboBox.DataBindings.Add("Text", bsEmployees, "TYPOS_YPAL", true, DataSourceUpdateMode.OnPropertyChanged);
            EmployeeTypeComboBox.SelectedIndexChanged -= EmployeeTypeComboBox_SelectedIndexChanged;
            EmployeeTypeComboBox.SelectedIndexChanged += EmployeeTypeComboBox_SelectedIndexChanged;

            // ==================================
            // comboBoxThesisYpiretisis
            // ==================================
            string SXOLEIO_POY_YPHRETEI = ((DataRowView)bsEmployees.Current)["SXOLEIO_POY_YPHRETEI"]?.ToString();
            bool exists = SchoolsTable.AsEnumerable()
    .Any(r => r["school"].ToString() == SXOLEIO_POY_YPHRETEI);

            if (!string.IsNullOrEmpty(SXOLEIO_POY_YPHRETEI) && !exists)
            {
                SchoolsTable.Rows.Add(SXOLEIO_POY_YPHRETEI);
            }
            comboBoxThesisYpiretisis.DataSource = SchoolsTable;
            comboBoxThesisYpiretisis.DisplayMember = "school";
            //comboBoxThesisYpiretisis.ValueMember = "school"; // since you're storing the string itself
            comboBoxThesisYpiretisis.DropDownStyle = ComboBoxStyle.DropDown;
            comboBoxThesisYpiretisis.DataBindings.Clear();
            comboBoxThesisYpiretisis.DataBindings.Add("Text", bsEmployees, "SXOLEIO_POY_YPHRETEI", true, DataSourceUpdateMode.OnPropertyChanged);
            comboBoxThesisYpiretisis.SelectedIndexChanged -= comboBoxThesisYpiretisis_SelectedIndexChanged;
            comboBoxThesisYpiretisis.SelectedIndexChanged += comboBoxThesisYpiretisis_SelectedIndexChanged;

            // Αναδρομική binding για όλα τα TextBoxes/CheckBoxes με Tag
            BindTextBoxesAndCheckBoxes(this.tabPage1);

            // ================================
            // Dirty tracking στο DataTable
            // ================================
            //tb.TextChanged -= TextBox_TextChanged;
            stoixeiaTable.RowChanged += (s, e) => UpdateDirtyUI();
            stoixeiaTable.RowDeleted += (s, e) => UpdateDirtyUI();

            bsEmployees.CurrentItemChanged += (s, e) => UpdateDirtyUI();

            // ================================
            // ComboBox PositionChanged
            // ================================

            bsEmployees.PositionChanged -= BsEmployees_PositionChanged;
            bsEmployees.PositionChanged += BsEmployees_PositionChanged;
            

            // ================================
            // Initial UI state
            // ================================
            UpdateDirtyUI();
            buttonTransferToWord.Enabled = false;
            
        }

        void BsEmployees_PositionChanged(object sender, EventArgs e)
        {
            if (bsEmployees.Current == null) return;
            DataRowView row = (DataRowView)bsEmployees.Current;
            //epwnymo = row["EPWNYMO"].ToString();
            //onoma = row["ONOMA"].ToString();
            AM = row["AM"].ToString();
            LoadAdeies();
        }

        private void LoadSpecificEmployee(String newAM)
        {
            //stoixeiaTable.AcceptChanges();
            int index = bsEmployees.Find("AM", newAM);
            if (index != -1)
            {
                bsEmployees.Position = index;
            }
                        
        }

        // Αναδρομική μέθοδος για binding και dirty tracking
        // Αναδρομική μέθοδος για binding και dirty tracking

        private void EmployeeTypeComboBox_SelectedIndexChanged(object sender, EventArgs e)
        {
            bsEmployees.EndEdit();
            UpdateDirtyUI();
        }

        private void comboBoxThesisYpiretisis_SelectedIndexChanged(object sender, EventArgs e)
        {
            bsEmployees.EndEdit();
            UpdateDirtyUI();
        }

        private void TextBox_TextChanged(object sender, EventArgs e)
        {
            bsEmployees.EndEdit();
            UpdateDirtyUI();
        }
        private void BindTextBoxesAndCheckBoxes(System.Windows.Forms.Control parent)
        {
            foreach (System.Windows.Forms.Control ctrl in parent.Controls)
            {
                if (ctrl is System.Windows.Forms.TextBox tb && tb != textBox1 && tb.Tag is string columnName)
                {
                    tb.DataBindings.Clear();
                    tb.DataBindings.Add("Text", bsEmployees, columnName, true, DataSourceUpdateMode.OnPropertyChanged);

                    tb.TextChanged -= TextBox_TextChanged;
                    tb.TextChanged += TextBox_TextChanged;
                }
                
                
            }

            checkBox1.DataBindings.Clear();
            checkBox1.DataBindings.Add("Checked", bsEmployees, "SEX", true, DataSourceUpdateMode.OnPropertyChanged);
            checkBox1.CheckedChanged -= TextBox_TextChanged;
            checkBox1.CheckedChanged += TextBox_TextChanged;
                        
        }


        private bool HasChanges()
        {
            return stoixeiaTable.GetChanges() != null ||
                   (adeiesTable != null && adeiesTable.GetChanges() != null);
        }

        private void UpdateDirtyUI()
        {
            bool dirty = HasChanges();

            comboBox1.Enabled = !dirty;
            textBox1.Enabled = !dirty;
            buttonTransferToWord.Enabled = !dirty;

            buttonSave.Enabled = dirty;
            buttonCancel.Enabled = dirty;
        }

        
        
        private void LoadKladoi()
        {
            string queryString = @"SELECT id, KLADOS, PERIGRAFH FROM KLADOS ORDER BY id ASC";


            // Δημιουργία Adapter και DataTable
            kladoiAdapter = new MySqlDataAdapter(queryString, conn);
            kladoiAdapter.MissingSchemaAction = MissingSchemaAction.AddWithKey;

            kladoiTable = new DataTable();
            kladoiAdapter.Fill(kladoiTable);

            kladoiTable.PrimaryKey = new DataColumn[] { kladoiTable.Columns["id"] };

            // Auto-generate Insert/Update/Delete commands
            MySqlCommandBuilder builder = new MySqlCommandBuilder(kladoiAdapter);
            bsKladoi.DataSource = kladoiTable;


        }
        private void LoadAdeies()
        {
            if (AM == null) return;

            // Fill the DataTable for current AM
            adeiesTable = new DataTable();
            string query = "SELECT * FROM adeies WHERE AM = @AM ORDER BY aa DESC";
            //ORDER BY aa DESC
            adeiesAdapter = new MySqlDataAdapter(query, conn);
            adeiesAdapter.SelectCommand.Parameters.AddWithValue("@AM", AM);
            adeiesAdapter.Fill(adeiesTable);

            // Default value for new rows
            if (adeiesTable.Columns.Contains("AM"))
                adeiesTable.Columns["AM"].DefaultValue = AM;

            // Build commands for Update/Insert/Delete
            MySqlCommandBuilder builder = new MySqlCommandBuilder(adeiesAdapter);
            adeiesAdapter.UpdateCommand = builder.GetUpdateCommand();
            adeiesAdapter.InsertCommand = builder.GetInsertCommand();
            adeiesAdapter.DeleteCommand = builder.GetDeleteCommand();

            // Assign the DataTable to the BindingSource
            bsAdeies.DataSource = adeiesTable;

            // Bind to DataGridView only once

            // Dirty tracking
            adeiesTable.RowChanged += (s, e) => UpdateDirtyUI();
            adeiesTable.RowDeleted += (s, e) => UpdateDirtyUI();
        }


       
        private void buttonSave_Click(object sender, EventArgs e)
        {
                        
            try
            {
               
                // End any pending edits
                this.Validate();
                bsEmployees.EndEdit();
                dataGridView1.EndEdit();

                using (MySqlConnection con = new MySqlConnection(connStr))
                {
                    con.Open();

                    using (MySqlTransaction transaction = con.BeginTransaction())
                    {
                        try
                        {
                            // =============================
                            // SAVE stoixeia
                            // =============================
                           
                            stoixeiaAdapter.UpdateCommand.Transaction = transaction;
                            stoixeiaAdapter.InsertCommand.Transaction = transaction;
                            stoixeiaAdapter.DeleteCommand.Transaction = transaction;

                           
                            stoixeiaAdapter.Update(stoixeiaTable);

                            // =============================
                            // SAVE adeies
                            // =============================
                            if (adeiesAdapter != null && adeiesTable != null)
                            {
                                adeiesAdapter.UpdateCommand.Transaction = transaction;
                                adeiesAdapter.InsertCommand.Transaction = transaction;
                                adeiesAdapter.DeleteCommand.Transaction = transaction;

                                adeiesAdapter.Update(adeiesTable);
                            }

                            transaction.Commit();
                        }
                        catch (Exception ex)
                        {
                            transaction.Rollback();
                            MessageBox.Show("Σφάλμα κατά την αποθήκευση:\n" + ex.Message);
                            return;
                        }
                    }
                }

                
                MessageBox.Show("Οι αλλαγές αποθηκεύτηκαν επιτυχώς.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Γενικό σφάλμα:\n" + ex.Message);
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
                            DataRow foundRow;
                            DataRow[] rows = stoixeiaTable.Select($"AM = '{dlg.UserInput1}'");
                            
                            foundRow = rows[0];
                            foundRow["AM"] = dlg.UserInput2;
                            
                            

                            UpdateEmployeeAM(oldAMInt, newAMInt); //saves only to db, not to datatable
                            LoadStoixeia();
                            

                            LoadSpecificEmployee(dlg.UserInput2);
                            MessageBox.Show("Η αλλαγή ολοκληρώθηκε.");


                        }
                        
                    }

                    if (EmployeeExists(oldAMInt))
                    {
                        if (EmployeeExists(newAMInt))
                        {
                            MessageBox.Show("Υπάρχει ήδη υπάλληλος με ΑΜ: " + dlg.UserInput2 );
                            //UpdateEmployeeAM(oldAMInt, newAMInt);

                        }

                    }

                    //MessageBox.Show("You entered: " + value);
                }
            }
            //LoadStoixeia();
            //LoadAdeies();
        }

        private void LoadAdeiesForSpecificEmployee(string newAM)
        {
            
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
        private void buttonAddNewEmployee_Click(object sender, EventArgs e)
        {
            //MessageBox.Show("ΜΠΛΑ ΜΠΛΑ");
            using (NewEmployeeForm dlg = new NewEmployeeForm(stoixeiaTable))
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        bsEmployees.EndEdit();

                        if (conn.State != ConnectionState.Open)
                            conn.Open();

                        stoixeiaAdapter.InsertCommand.Connection = conn;
                        stoixeiaAdapter.Update(stoixeiaTable);
                        //MessageBox.Show("Rows inserted: " + rowsAffected);

                        MessageBox.Show("Ο νέος υπάλληλος αποθηκεύτηκε");
                        LoadSpecificEmployee(dlg.newAM);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                    }
                }
            }
        }
        private void buttonCancel_Click(object sender, EventArgs e)
        {
            // 1️⃣ Τερματίζουμε τυχόν pending edits σε BindingSources
            bsEmployees.CancelEdit();
            if (bsAdeies != null)
                bsAdeies.CancelEdit();

            // 2️⃣ Τερματίζουμε τυχόν pending edits στο DataGridView
            dataGridView1.EndEdit();

            // 3️⃣ Απορρίπτουμε όλες τις αλλαγές στα DataTables
            ((DataTable)bsEmployees.DataSource).RejectChanges();
            if (adeiesTable != null)
                adeiesTable.RejectChanges();

            // 4️⃣ Ενημέρωση UI
            UpdateDirtyUI();
        }
        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (!int.TryParse(textBox1.Text, out int am))
                return;

            int pos = bsEmployees.Find("AM", am);

            if (pos >= 0)
                bsEmployees.Position = pos;
        }
        private void tabPage3_Leave(object sender, EventArgs e)
        {
            try
            {
                bsTitlos.EndEdit();
                // Only save if data changed
                if (titlosTable.GetChanges() != null)
                {
                        // Finish editing current row
                    titlosAdapter.Update(titlosTable);    // Save changes to DB
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to save changes: " + ex.Message);
            }
        }
        private void tabPage2_Leave(object sender, EventArgs e)
        {
            try
            {
                bsKwdikoiAdeiwn.EndEdit();
                // Only save if data changed
                if (kwdikoiAdeiwnTable.GetChanges() != null)
                {
                    // Finish editing current row
                    //MessageBox.Show(kwdikoiAdeiwnAdapter.UpdateCommand.CommandText);
                    kwdikoiAdeiwnAdapter.Update(kwdikoiAdeiwnTable);    // Save changes to DB
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to save changes: " + ex.Message);
            }

            try
            {
                bsKladoi.EndEdit();
                // Only save if data changed
                if (kladoiTable.GetChanges() != null)
                {
                    // Finish editing current row
                    kladoiAdapter.Update(kladoiTable);    // Save changes to DB
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to save changes: " + ex.Message);
            }
        }
        private void radioButton1_CheckedChanged_1(object sender, EventArgs e)
        {
            if (radioButton1.Checked)
            {
                tableLayoutPanel4.BringToFront();
                tableLayoutPanel4.Visible = true;
                comboBox2.Visible = true;
                dataGridView2.Visible = false;
            }
                
        }
        private void radioButton2_CheckedChanged_1(object sender, EventArgs e)
        {
            //MessageBox.Show(dataGridView2.Visible.ToString());
            if (radioButton2.Checked)
            {
                dataGridView2.BringToFront();
                dataGridView2.Visible = true;
                tableLayoutPanel4.Visible = false;
                comboBox2.Visible = false;
            }
                
        }
        private void buttonKwdikoiAdeiwnReport_Click(object sender, EventArgs e)
        {
            ReportForm2 frm = new ReportForm2(kwdikoiAdeiwnTable);
            frm.ShowDialog();
        }
        private void buttonTransferToWord_Click(object sender, EventArgs e)
        {
            
            try
            {
                // Attach to running Word instance
                _wordApp = (Word.Application)Marshal.GetActiveObject("Word.Application");
                _createdWordApp = false;
            }
            catch
            {
                // If Word is not running, start a new one
                _wordApp = new Word.Application();
                _wordApp.Visible = true;
                _createdWordApp = true;
            }

            if (_wordApp != null)
            {
                _wordApp.DocumentBeforeClose -= WordApp_DocumentBeforeClose;
                _wordApp.DocumentBeforeClose += WordApp_DocumentBeforeClose;
            }


            // Add document to the existing Word session
            _wordDoc = _wordApp.Documents.Add();
            _wordDoc.PageSetup.LeftMargin = 50;
            _wordDoc.PageSetup.RightMargin = 50;
            _wordDoc.PageSetup.TopMargin = _wordApp.CentimetersToPoints(0.2f);
            _wordDoc.PageSetup.BottomMargin = _wordApp.CentimetersToPoints(0.2f);
            
            DataRowView row = (DataRowView)bsEmployees.Current;
            
            CreateLogo(_wordDoc, titlosTable.Rows[0], adeiesTable.Rows[adeiesRowSelected], _username, row["TYPOS_YPAL"].ToString());
            CreateThemaAndNomous(_wordDoc, adeiesTable.Rows[adeiesRowSelected],(int)adeiesTable.Rows[adeiesRowSelected]["LEAVE_NO"], kwdikoiAdeiwnTable, row["TYPOS_YPAL"].ToString(), (bool)row["SEX"]);
            CreateXorigisi(_wordDoc, adeiesTable.Rows[adeiesRowSelected], kwdikoiAdeiwnTable, row);
            CreateYpografi(_wordDoc, titlosTable.Rows[0], row["TYPOS_YPAL"].ToString());

            try
            {
                //_wordDoc.SaveAs(@"C:\Users\user\Desktop\SOS\" + row["EPWNYMO"].ToString() + " " + row["ONOMA"].ToString() + " " + new Random().Next(10000, 100000) + ".docx");
                //_wordDoc.SaveAs(@"C:\Users\temp\" + row["EPWNYMO"].ToString() + " " + row["ONOMA"].ToString() + " " + new Random().Next(10000, 100000) + ".docx");           
                _wordDoc.SaveAs(@"C:\Users\chatz\temp\" + row["EPWNYMO"].ToString() + " " + row["ONOMA"].ToString() + " " + new Random().Next(10000, 100000) + ".docx");     
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error saving document: " + ex.Message);
            }

        }

        private void WordApp_DocumentBeforeClose(Word.Document Doc, ref bool Cancel)
        {
            if (Doc.FullName == _wordDoc.FullName)
            {
                CleanupWord();
            }
        }

        private void CleanupWord()
        {
            try
            {
                if (_wordDoc != null)
                {
                    Marshal.ReleaseComObject(_wordDoc);
                    _wordDoc = null;
                }

                if (_wordApp != null)

                {
                    if (_createdWordApp)
                    {
                        _wordApp.Quit();
                    }

                    Marshal.ReleaseComObject(_wordApp);
                    _wordApp = null;
                }
            }
            catch { }

            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        private void CreateXorigisi(Document doc, DataRow dr_adeies, DataTable kwdikoiAdeiwnTable, DataRowView dr_employee)
        {
            DataRow[] rows = kwdikoiAdeiwnTable.Select("KWDIKOS_ADEIAS =" + adeiesTable.Rows[adeiesRowSelected]["LEAVE_NO"].ToString());
            String lektiko = (String)rows[0]["LEKTIKO"];
            String hmerwn="";
            String ews = "";
            String apo = "";
            String child_birth_date = "";
            String AAA_salary_start_date = "";
            String AAA_salary_end_date = "";
            

            if (!dr_adeies.IsNull("EWS"))
            {
                ews = (String)dr_adeies["EWS"];
                DateTime dt = DateTime.Parse(ews);
                ews = dt.ToString("d/M/yyyy");
            }

            if (!dr_adeies.IsNull("APO"))
            {
                apo = (String)dr_adeies["APO"];
                DateTime dt = DateTime.Parse(apo);
                apo = dt.ToString("d/M/yyyy");
            }
            

            if (!dr_adeies.IsNull("child_birth_date"))
            {
                child_birth_date = (String)dr_adeies["child_birth_date"];
                DateTime dt = DateTime.Parse(child_birth_date);
                child_birth_date = dt.ToString("d/M/yyyy");
            }

            
            if (!dr_adeies.IsNull("AAA_salary_start_date"))
            {
                AAA_salary_start_date = (String)dr_adeies["AAA_salary_start_date"];
                DateTime dt = DateTime.Parse(AAA_salary_start_date);
                AAA_salary_start_date = dt.ToString("d/M/yyyy");
            }

            if (!dr_adeies.IsNull("AAA_salary_end_date"))
            {
                AAA_salary_end_date = (String)dr_adeies["AAA_salary_start_date"];
                DateTime dt = DateTime.Parse(AAA_salary_end_date);
                AAA_salary_end_date = dt.ToString("d/M/yyyy");
            }


            String klados = "";
            if (dr_employee["KLADOS"] != DBNull.Value)
            {
                klados = (String)dr_employee["KLADOS"];
            }



            String epwnymo_ait = "";

            if (dr_employee["EPWNYMO_AIT"] != DBNull.Value)
            {
                epwnymo_ait = (String)dr_employee["EPWNYMO_AIT"];
            }

            String onoma_ait = "";

            if (dr_employee["ONOMA_AIT"] != DBNull.Value)
            {
                onoma_ait = (String)dr_employee["ONOMA_AIT"];
            }

            String sxoleio_poy_ypiretei = "";
            if (dr_employee["SXOLEIO_POY_YPHRETEI"] != DBNull.Value)
            {
                sxoleio_poy_ypiretei = (String)dr_employee["SXOLEIO_POY_YPHRETEI"];
            }

            String sxoleio_oranikis = "";
            
            if (dr_employee["ORGANIKH_THESH"] != DBNull.Value)
            {
                sxoleio_oranikis = (String)dr_employee["ORGANIKH_THESH"];
            }

            // Απόκτηση range στο τέλος του εγγράφου
            Word.Range endRange = doc.Content;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            endRange.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;

            String ston_sthn = ((bool)dr_employee["sex"] == true) ? "στον": "στην";
            String toy_ths = ((bool)dr_employee["sex"] == true) ? "του" : "της";
            String employeeType;
            String endiaferomen= ((bool)dr_employee["sex"] == true) ? "Ενδιαφερόμενο" : "Ενδιαφερόμενη";
            
            if ((String)dr_employee["TYPOS_YPAL"]=="Διοικητικός")
            {
                if(toy_ths=="του")
                employeeType = "διοικητικό υπάλληλο";
                else employeeType = "διοικητική υπάλληλο";
            }
            else if ((String)dr_employee["TYPOS_YPAL"] == "Εκπαιδευτικός Μόνιμος")
            {
                
                employeeType = "εκπαιδευτικό";
            }
            else
            {
                if (toy_ths == "του")
                    employeeType = "αναπληρωτή εκπαιδευτικό";
                else
                    employeeType = "αναπληρώτρια εκπαιδευτικό";

            }
            
            if (!dr_adeies.IsNull("DAYS") && (int)dr_adeies["DAYS"] == 1)
            {
                hmerwn = "1 ημέρας, με πλήρεις αποδοχές, την " + apo + ".";
            }
            else if(!dr_adeies.IsNull("DAYS") && (int)dr_adeies["DAYS"] >= 1)
            {
                
                hmerwn = (int)dr_adeies["DAYS"] + " ημερών, με πλήρεις αποδοχές, από " + apo + " έως " + ews+ ".";
            }
            else if (dr_adeies.IsNull("DAYS")) 
                hmerwn = " ημερών, με πλήρεις αποδοχές, από " + apo + " έως " + ews + ".";

            // Θέση του κειμένου

            endRange = doc.Content;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            endRange.InsertParagraphAfter();
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            
            endRange.Text="\nΧορηγούμε " + ston_sthn + " κ. " + epwnymo_ait + " " + onoma_ait + ", " + employeeType + " κλάδου " + klados + ", ";
            if ( (String)dr_employee["TYPOS_YPAL"] == "Διοικητικός" || (String)dr_employee["TYPOS_YPAL"] == "Εκπαιδευτικός Μόνιμος")
            {
                endRange.Text += "με Αριθμό Μητρώου " + AM;
            }


            if ((int)dr_adeies["LEAVE_NO"] == 21 || (int)dr_adeies["LEAVE_NO"] == 22 || (int)dr_adeies["LEAVE_NO"] == 34)
            {
                
            endRange.Text += " που υπηρετεί στο " + sxoleio_poy_ypiretei + " " + lektiko;
                if ((int)adeiesTable.Rows[adeiesRowSelected]["LEAVE_NO"] == 34)
                {
                    String lektiko_child_no = "";

                    if (!dr_adeies.IsNull("child_no"))
                    {
                        switch ((int)dr_adeies["child_no"])
                        {
                            case 1:
                                lektiko_child_no = "πρώτου";
                                break;

                            case 2:
                                lektiko_child_no = "δεύτερου";
                                break;

                            case 3:
                                lektiko_child_no = "τρίτου";
                                break;
                            case 4:
                                lektiko_child_no = "τέταρτου";
                                break;
                            case 5:
                                lektiko_child_no = "πέμπτου";
                                break;
                            case 6:
                                lektiko_child_no = "έκτου";
                                break;
                            case 7:
                                lektiko_child_no = "έβδομου";
                                break;
                            case 8:
                                lektiko_child_no = "όγδοου";
                                break;


                            default:
                                // code if no case matches
                                break;
                        }

                        Word.Find find = endRange.Find;

                        find.Text = "χωρίς αποδοχές για την ανατροφή τέκνου";
                        find.Replacement.Text = "χωρίς αποδοχές για την ανατροφή του "+ lektiko_child_no + " τέκνου";

                        object replaceAll = Word.WdReplace.wdReplaceAll;

                        find.Execute(Replace: ref replaceAll);

                    }
                    endRange.Text += " (με ημερομηνία γέννησης " + child_birth_date + ")";
                    

                }
                

                if (dr_adeies.IsNull("DAYS"))
                    hmerwn = " ημερών από " + ((String)dr_adeies["APO"]).ToString() + " έως " + ews + ".";
                else
                    hmerwn = " " + ((int)dr_adeies["DAYS"]) + " ημερών από " + ((String)dr_adeies["APO"]).ToString() + " έως " + ews + ".";
                endRange.Text += hmerwn;

                if ((String)dr_employee["TYPOS_YPAL"] == "Διοικητικός" || (String)dr_employee["TYPOS_YPAL"] == "Εκπαιδευτικός Μόνιμος")
                {
                    endRange.Text += "\nΟ εκκαθαριστής απόδοχών παρακαλείται να καταβάλει ποσό ίσο με τον ελάχιστο νομοθετημένο μισθό για το χρονικό διάστημα από " + AAA_salary_start_date + " έως " + AAA_salary_end_date;
                }
            }
            else
            {
                endRange.Text += " που υπηρετεί στο " + sxoleio_poy_ypiretei + " " + lektiko + " " + hmerwn;
            }

            
            ///// adeiesTable.Rows[adeiesRowSelected]["LEAVE_NO"].ToString()
            
            
            endRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
            endRange.Bold = 0;
            endRange.Font.Size = 12;

            String s = dr_employee["EPWNYMO_AIT"].ToString() + " " + dr_employee["ONOMA_AIT"].ToString();
            endRange.Document.Range(endRange.Start + 19, endRange.Start + 19 +s.Length).Bold=1;



            endRange = doc.Content;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            endRange.Text = "\n\nΚΟΙΝΟΠΟΙΗΣΗ:";
            endRange.Bold = 1;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            endRange.Text = "\n1. " + endiaferomen;
            if ((String)dr_employee["TYPOS_YPAL"] == "Διοικητικός" || (String)dr_employee["TYPOS_YPAL"] == "Εκπαιδευτικός Μόνιμος")
            {

            endRange.InsertAfter("\n2. Σχολείο οργανικής θέσης: " + sxoleio_oranikis + "\n");
            endRange.InsertAfter("3. Π.Μ.");
            endRange.Bold = 0;
            }
            else
            {
                endRange.InsertAfter("\n2. Π.Μ.");
                endRange.Bold = 0;
            }
        }


        private void CreateThemaAndNomous(Document doc, DataRow dr_adeies, int absenceLeaveNo, DataTable kwdikoiAdeiwnTable, String typos_ypal, bool sex)
        {
            DataRow[] rows = kwdikoiAdeiwnTable.Select("KWDIKOS_ADEIAS =" + absenceLeaveNo);
            String thema = (String)rows[0]["THEMA"];
            String lektiko=(String)rows[0]["LEKTIKO"];
            String imerom_aitisi = "";
            String HMER_TOKETOU = "";
            String pros_A_THMIA = "";
            String apo_A_THMIA = "";


            /*String BEBAIWSH = "";
            String FOREAS_BEBAIWSHS = "";*/

            List<string> nomoi = new List<string>();
            for (int i = 1; i < 11; i++)
            {
                if (rows[0]["d" + i] != DBNull.Value)
                    nomoi.Add((String)rows[0]["d" + i]);
            }

            if (!dr_adeies.IsNull("PROS_A_THMIA"))
            {
                pros_A_THMIA = (String)dr_adeies["PROS_A_THMIA"];             
            }

            if (!dr_adeies.IsNull("APO_A_THMIA"))
            {
                apo_A_THMIA = (String)dr_adeies["APO_A_THMIA"];
            }

            //
            if (!dr_adeies.IsNull("IMEROM_AITISI"))
            {
                imerom_aitisi = (String)dr_adeies["IMEROM_AITISI"];
                DateTime dt = DateTime.Parse(imerom_aitisi);
                imerom_aitisi = dt.ToString("d/M/yyyy");
            }

            if (!dr_adeies.IsNull("HMER_TOKETOU"))
            {
                HMER_TOKETOU = (String)dr_adeies["IMEROM_AITISI"];
                DateTime dt = DateTime.Parse(HMER_TOKETOU);
                HMER_TOKETOU = dt.ToString("d/M/yyyy");
            }

            String toy_ths_endiaferom = (sex == true) ? "του ενδιαφερόμενου" : "της ενδιαφερόμενης";
            nomoi.Add("την από " + imerom_aitisi+ " αίτηση " + toy_ths_endiaferom);

            if(absenceLeaveNo== 7){
                nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["PROS_A_THMIA"] + " έγγραφο της υπηρεσίας μας προς την Α'θμια Υγειονομική επιτροπη");
                nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["APO_A_THMIA"] + " έγγραφο της Α'θμιας Υγειονομικής επιτροπής προς την υπηρεσία μας");

            }
            if (absenceLeaveNo == 6)
            {
                nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["PROS_A_THMIA"] + " έγγραφο της υπηρεσίας μας προς την Α'θμια Υγειονομική επιτροπη-ΙΚΑ");
                nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["APO_A_THMIA"] + " έγγραφο της Α'θμιας Υγειονομικής επιτροπής-ΙΚΑ προς την υπηρεσία μας");
            }

            if (absenceLeaveNo == 17)
            {
                //nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["PROS_A_THMIA"] + " έγγραφο της υπηρεσίας μας προς την Α'θμια Υγειονομική επιτροπη-ΙΚΑ");
                //nomoi.Add("το αρ. πρωτ. " + (String)dr_adeies["APO_A_THMIA"] + " έγγραφο της Α'θμιας Υγειονομικής επιτροπής-ΙΚΑ προς την υπηρεσία μας");
                if (!dr_adeies.IsNull("FOREAS_BEBAIWSHS") && !dr_adeies.IsNull("BEBAIWSH"))
                {
                    nomoi.Add("τη με αρ. πρωτ. " + (String)dr_adeies["BEBAIWSH"] + " βεβαίωση από το " + (String)dr_adeies["FOREAS_BEBAIWSHS"]);

                }
                else if(!dr_adeies.IsNull("FOREAS_BEBAIWSHS") && dr_adeies.IsNull("BEBAIWSH"))
                {
                    nomoi.Add("τη βεβαίωση από το " + (String)dr_adeies["FOREAS_BEBAIWSHS"]);
                }
            }

            if (typos_ypal != "Διοικητικός" ) {
                if (typos_ypal != "Εκπαιδευτικός Μόνιμος" && (absenceLeaveNo == 18 || absenceLeaveNo == 20) )
                {
                    nomoi.Add("τη συνημμένη απόφαση του ΕΦΚΑ στην οποία εμφανίζεται ως πιαθανή ημερομηνία τοκετού η " + HMER_TOKETOU);

                }

                nomoi.Add("Τη σύμφωνη γνώμη του Διευθυντή της Δ.Δ.Ε. Β' Αθήνας");
            }
            if (typos_ypal == "Διοικητικός")
            {
                nomoi.RemoveAll(item => item.Contains("171/2003"));
                nomoi.Add("Τις διατάξεις του άρθρου 7 (ΦΕΚ 6895 τ. Β' 29/12/2022) \"Εκχώρηση αρμοδιότητας και δικαιώματος τελικής υπογραφής στους Προϊσταμένους των Τμημάτων Γ' Προσωπικού των Διευθύνσεων Εκπαίδευσης\"");

            }


            // Απόκτηση range στο τέλος του εγγράφου
            Word.Range endRange = doc.Content;
            endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

            // Θέση του κειμένου
            endRange.Text = "ΘΕΜΑ: " + thema + "\n";
            endRange.Bold = 1;

            Word.Paragraph pText = doc.Paragraphs.Add();
            pText.Range.Text = "\nΈχοντας υπόψη:\n";
            Word.Range range = doc.Content;
            range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

            foreach (string nomos in nomoi)
            {
                range.InsertAfter(nomos + "\n");
            }

            range = doc.Range(range.Start, doc.Content.End);
            range.ListFormat.ApplyNumberDefault();
            range.ParagraphFormat.LeftIndent = 0;
            range.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            range.ParagraphFormat.LineSpacing = 13; // points

            Word.Paragraph p = doc.Paragraphs.Add();

            p.Range.Text = "ΑΠΟΦΑΣΙΖΟΥΜΕ";
            p.Range.ListFormat.RemoveNumbers();  // stop list
            p.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            p.Range.Font.Bold = 1;
            p.Range.Font.Size = 13;

            }

        private void CreateLogo(Document doc, DataRow dr, DataRow dr_adeies, String username, String typos_ypal)
        {
            // Create a 2x2 table
            Word.Table table = doc.Tables.Add(doc.Range(0, 0), 2, 2);

            float pageWidth = doc.PageSetup.PageWidth;
            float leftMargin = doc.PageSetup.LeftMargin;
            float rightMargin = doc.PageSetup.RightMargin;

            float usableWidth = pageWidth - leftMargin - rightMargin;

            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitFixed);

            table.Columns[1].Width = usableWidth * 0.5f; // 50%
            table.Columns[2].Width = usableWidth * 0.5f; // 50%
            table.Range.Font.Name = "Calibri";
            table.Range.Font.Size = 12;

            Word.Range r = table.Cell(1, 1).Range;

            r.End = r.End - 1;
            r.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            Word.InlineShape img = r.InlineShapes.AddPicture(
                Path.Combine(Application.StartupPath, "Εικόνα1.png"),
                false,
                true
            );

            // move cursor after image
            r = img.Range;
            r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            // add text AFTER image
            r.InsertParagraphAfter();
            if (dr["t11"].ToString()!="")
                r.InsertAfter(dr["t1"].ToString() + "\n" + dr["t2"].ToString() + "\n" + dr["t3"].ToString() + "\n" + dr["t4"].ToString() + "\n" + dr["t5"].ToString() + "\n" + dr["t6"].ToString() + "\n" + dr["t7"].ToString() + "\n" + dr["t8"].ToString() + "\n" + dr["t9"].ToString() + dr["t10"].ToString() + "\n" + dr["t11"].ToString());
            else
                r.InsertAfter(dr["t1"].ToString() + "\n" + dr["t2"].ToString() + "\n" + dr["t3"].ToString() + "\n" + dr["t4"].ToString() + "\n" + dr["t5"].ToString() + "\n" + dr["t6"].ToString() + "\n" + dr["t7"].ToString() + "\n" + dr["t8"].ToString() + "\n" + dr["t9"].ToString() + dr["t10"].ToString() );


            r.Bold = 1;
            r.ParagraphFormat.LineSpacing = 12;
            table.Cell(1, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

            // Vertical alignment (middle)
            table.Cell(1, 1).VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalTop;
            
            r = table.Cell(1, 2).Range;
           
            if ((typos_ypal=="Αναπληρωτής ΕΣΠΑ Π.Ε.Π. ΑΤΤΙΚΗ") || (typos_ypal == "Αναπληρωτής ΕΣΠΑ ΚΟΙΝΩΝΙΚΗ ΣΥΝΟΧΗ")) 
            {
                r.Text = "\n\n\t\t\t";
                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                r.End = r.End - 1;
                //r.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                Word.InlineShape img2 = r.InlineShapes.AddPicture(
        Path.Combine(Application.StartupPath, "EE-flag.png"),
        false,
        true
    );
               
                // move cursor after image
                r = img2.Range;
                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                // add text AFTER image
                
                r.InsertParagraphAfter();

                r.InsertAfter("\t                      ΕΥΡΩΠΑΪΚΗ ΕΝΩΣΗ\r     ΕΥΡΩΠΑΪΚΟ ΚΟΙΝΩΝΙΚΟ ΤΑΜΕΙΟ + (ΕΚΤ+)");
                // Move to new line
                r.InsertParagraphAfter();
                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                r.MoveEnd(Word.WdUnits.wdCharacter, -1);
                // Add text

            }
            r.InsertParagraphAfter();
            r.InsertParagraphAfter();
            
            String date_protocol;
            if (!dr_adeies.IsNull("DATE_PROTOCOL"))
            {
                date_protocol = (string)dr_adeies["DATE_PROTOCOL"];
                DateTime dt = DateTime.Parse(date_protocol);
                date_protocol= dt.ToString("d/M/yyyy");
            }
            else
                date_protocol = "";
            //date_protocol = ((DateTime)dr_adeies["DATE_PROTOCOL"]).ToString("d-M-yyyy");

            r.InsertAfter("\t      "+dr["t25"].ToString() + ", " + date_protocol + "\n\t      " + dr["t26"].ToString() + " " + dr_adeies["AR_PROTOCOL"].ToString() );
            //r.InsertParagraphAfter();
            
            //table.Cell(1, 2).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

            

            Word.Cell cell = table.Cell(2, 1);
            cell.Split(NumRows: 1, NumColumns: 2);
            r = table.Cell(2, 1).Range;
            r.Text = dr["t12"].ToString() + "\n" + dr["t13"].ToString() + "\n" + dr["t14"].ToString() + "\n" + dr["t15"].ToString() + "\n" + dr["t17"].ToString() + "\n" + dr["t18"].ToString();
            r.Bold = 0;
            r.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            r.ParagraphFormat.LineSpacing = 12; // points
            r = table.Cell(2, 2).Range;
            r.Text = dr["t31"].ToString() + "\n" + dr["t32"].ToString() + "\n: " + username + "\n" + dr["t34"].ToString() + "\n" + dr["t35"].ToString() + "\n" + dr["t36"].ToString();
            r.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            r.ParagraphFormat.LineSpacing = 12; // points


            table.Cell(2, 1).Width = 0.33f * table.Cell(1, 1).Width; // αριστερό
            table.Cell(2, 2).Width = 0.9f * table.Cell(1, 1).Width; // δεξί

            // Remove any spacing before the table
            table.Range.ParagraphFormat.SpaceBefore = 0;
            table.Range.ParagraphFormat.SpaceAfter = 0;


            table.TopPadding = 0;
            table.BottomPadding = 0;

            doc.Content.ParagraphFormat.SpaceAfter = 0;
            doc.Content.ParagraphFormat.SpaceBefore = 0;

            Word.Range rangeAfterTable = table.Range;
            rangeAfterTable.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

            rangeAfterTable.InsertParagraphAfter();
            rangeAfterTable.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

            Word.Range r2 = table.Cell(2, 3).Range;
            r2.Text="ΑΠΟΦΑΣΗ"; // select "ΑΠΟΦΑΣΗ"
            r2.Font.Bold = 1;
            //r2.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

        }


        private void CreateYpografi(Document doc, DataRow dr_titlos, String typos_ypal)
        {

            Word.Range rng = doc.Content;
            rng.InsertAfter("\n");
            rng.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            Word.Table table = doc.Tables.Add(rng, 2, 1);

            table.Rows.LeftIndent = 260;
            table.Columns[1].Width = 240;
            
            

            if ( (typos_ypal== "Εκπαιδευτικός Μόνιμος") || (typos_ypal == "Αναπληρωτής Τακτικού") || (typos_ypal == "Αναπληρωτής ΕΣΠΑ Π.Ε.Π. ΑΤΤΙΚΗ") || (typos_ypal == "Αναπληρωτής ΕΣΠΑ ΚΟΙΝΩΝΙΚΗ ΣΥΝΟΧΗ"))
            {
                table.Cell(1, 1).Range.Text = dr_titlos["t27"].ToString()+ "\n" + dr_titlos["t28"].ToString() + "\n"+ dr_titlos["t29"].ToString()+"\n" ;
                table.Cell(2, 1).Range.Text = dr_titlos["t30"].ToString();
            }
            else
            {
                table.Cell(1, 1).Range.Text = dr_titlos["t37"].ToString() + "\n" + dr_titlos["t38"].ToString() + "\n" + dr_titlos["t39"].ToString() + "\n";
                table.Cell(2, 1).Range.Text = dr_titlos["t40"].ToString();
            }

            table.Cell(1, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            table.Cell(2, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            table.Range.Font.Size = 12;

            if (typos_ypal == "Αναπληρωτής ΕΣΠΑ Π.Ε.Π. ΑΤΤΙΚΗ")
            {
                Word.Section section = doc.Sections[1];
                Word.HeaderFooter footer = section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                Word.Range range = footer.Range;

                range.InlineShapes.AddPicture(Path.Combine(Application.StartupPath, "ESPA-footer.png"),
       false,
       true);
            }

            if (typos_ypal == "Αναπληρωτής ΕΣΠΑ ΚΟΙΝΩΝΙΚΗ ΣΥΝΟΧΗ")
            {
                Word.Section section = doc.Sections[1];
                Word.HeaderFooter footer = section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];

                Word.Range range = footer.Range;

                range.InlineShapes.AddPicture(Path.Combine(Application.StartupPath, "ESPAFooter-KoinwnikiSynoxi.jpg"),
       false,
       true);
            }

        }


        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            CleanupWord();
        }

        private void dataGridView1_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            // Έλεγχος μόνο για τη συγκεκριμένη στήλη
            if (dataGridView1.Columns[e.ColumnIndex].Name == "APO" || dataGridView1.Columns[e.ColumnIndex].Name == "EWS" || dataGridView1.Columns[e.ColumnIndex].Name == "DATE_PROTOCOL" || dataGridView1.Columns[e.ColumnIndex].Name == "IMEROM_AITISI" || dataGridView1.Columns[e.ColumnIndex].Name == "HMER_TOKETOU" || dataGridView1.Columns[e.ColumnIndex].Name == "child_birth_date" || dataGridView1.Columns[e.ColumnIndex].Name == "AAA_start_date" ||  dataGridView1.Columns[e.ColumnIndex].Name == "AAA_end_date" ||   dataGridView1.Columns[e.ColumnIndex].Name == "AAA_salary_start_date" ||   dataGridView1.Columns[e.ColumnIndex].Name == "AAA_salary_end_date" )
            {
                string input = e.FormattedValue?.ToString(); 

                // Αν επιτρέπεις κενό
                if (string.IsNullOrWhiteSpace(input))
                    return;

                // Έλεγχος αν είναι valid ημερομηνία
                DateTime date;
                if (!DateTime.TryParse(input, out date))
                {
                    dataGridView1.Rows[e.RowIndex].ErrorText = "Μη έγκυρη ημερομηνία";
                    e.Cancel = true; // ⛔ μπλοκάρει την έξοδο από το cell
                }
                else
                {
                    dataGridView1.Rows[e.RowIndex].ErrorText = "";
                }
            }

            if (dataGridView1.Columns[e.ColumnIndex].Name == "LEAVE_NO")
            {
                string input = e.FormattedValue?.ToString();
                if (string.IsNullOrWhiteSpace(input))
                    return;
                //Step 1: must be integer
                if (!int.TryParse(input, out int value))
                {
                    e.Cancel = true; // ⛔ μπλοκάρει την έξοδο από το cell
                    dataGridView1.Rows[e.RowIndex].ErrorText = "Μη έγκυρος κωδικός άδειας";
                    
                }
                //Step 2: must exist in kwdikoiAdeiwnTable

                bool exists = kwdikoiAdeiwnTable.AsEnumerable().Any(r=> r.Field<int>("kwdikos_adeias")==value);
                if (!exists)
                {
                    e.Cancel = true; // ⛔ μπλοκάρει την έξοδο από το cell
                    dataGridView1.Rows[e.RowIndex].ErrorText = "Μη έγκυρος κωδικός άδειας";
                }
                
            }

        }

        private void dataGridView1_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == -1 && e.RowIndex >= 0)
            {
                adeiesRowSelected = e.RowIndex;
                buttonTransferToWord.Enabled = true;
                
            }
        }

        private void ResetSelection()
        {
            adeiesRowSelected = -1;
            buttonTransferToWord.Enabled = false;

            dataGridView1.ClearSelection();
        }

        private void dataGridView1_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            this.BeginInvoke(new Action(() =>
            {
                ResetSelection();
            }));
        }

        private void buttonDiagrafiAdeieas_Click(object sender, EventArgs e)
        {
            //adeiesTable.Rows[adeiesRowSelected]
        }

        
    }
}
