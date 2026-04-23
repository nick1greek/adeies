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
    public partial class LoginForm : Form
    {
        public LoginForm()
        {
            InitializeComponent();
            this.AcceptButton = button1;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            string username = textBox1.Text;

            Form1 main = new Form1(username);

            // Show main form **non-modally** and close the current form
            main.Show();
            main.FormClosed += (s, ev) => this.Close(); // close login form when main closes
            this.Hide();
        }
    }
}
