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
    public partial class InputAMDialog : Form
    {
        public string UserInput1
        {
            get { return textBox1.Text; }
        }

        public string UserInput2
        {
            get { return textBox2.Text; }
        }
        public InputAMDialog()
        {
            InitializeComponent();
        }

        private void InputAMDialog_Load(object sender, EventArgs e)
        {
            buttonOK.DialogResult = DialogResult.OK;
            buttonCancel.DialogResult = DialogResult.Cancel;
        }

        

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
