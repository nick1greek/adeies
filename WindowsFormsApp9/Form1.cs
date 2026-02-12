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

namespace WindowsFormsApp9
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            string connStr =
        "server=localhost;user=root;database=movedb;port=3306;password=root;CHARSET=greek";
            
            MySql.Data.MySqlClient.MySqlConnection conn = new MySql.Data.MySqlClient.MySqlConnection(connStr);
            try
            {
                conn.Open();
            }
            catch { }

            string queryString = @"
            SELECT AM,
                   CONCAT(EPWNYMO,' ',ONOMA,' ',PATRWNYMO,' ',KLADOS) AS FullName
            FROM stoixeia
            ORDER BY EPWNYMO ASC, ONOMA ASC, PATRWNYMO ASC";

            
            var adapter = new MySqlDataAdapter(queryString, conn);
            var stoixeia = new DataSet();
            adapter.Fill(stoixeia, "stoixeia");

            DataTable table = stoixeia.Tables["stoixeia"];

            comboBox1.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            comboBox1.AutoCompleteSource = AutoCompleteSource.ListItems;

            comboBox1.DataSource = stoixeia.Tables["stoixeia"];

            // 2. Ορίζεις ποια στήλη θα βλέπει ο χρήστης
            comboBox1.DisplayMember = "FullName";

            //seffqwerf
            comboBox1.ValueMember = "AM";
            Console.WriteLine("ERG");
            comboBox1.SelectedValue = 229627   ;

        }

        private void comboBox1_SelectedValueChanged(object sender, EventArgs e)

        {
            if (comboBox1.SelectedValue != null)
            {
                textBox1.Text = comboBox1.SelectedValue.ToString();
            }
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            if (!int.TryParse(textBox1.Text, out int typedAM))
            {
                comboBox1.SelectedIndex = -1; // αν δεν είναι έγκυρος αριθμός
                return;
            }

            DataTable dt = comboBox1.DataSource as DataTable;
            if (dt == null) return;

            // Τώρα η σύγκριση είναι int με int
            DataRow[] rows = dt.Select($"AM = {typedAM}");

            if (rows.Length > 0)
            {
                comboBox1.SelectedValue = rows[0]["AM"];
            }
            else
            {
                comboBox1.SelectedIndex = -1;
            }
        }

        
    }
}
