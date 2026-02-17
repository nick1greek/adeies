using System;
using System.Windows.Forms;

namespace WindowsFormsApp9
{
    public class CalendarCell : DataGridViewTextBoxCell
    {

        public CalendarCell()
            : base()
        {
            // Use the short date format.
            this.Style.Format = "d";
        }

        public override void InitializeEditingControl(int rowIndex, object initialFormattedValue,DataGridViewCellStyle dataGridViewCellStyle)
        {
            base.InitializeEditingControl(rowIndex, initialFormattedValue,
                dataGridViewCellStyle);

            CalendarEditingControl ctl =
                DataGridView.EditingControl as CalendarEditingControl;

            if (this.Value == null || this.Value == DBNull.Value)
            {
                ctl.Value = DateTime.Today;
            }
            else
            {
                DateTime dateValue;

                if (DateTime.TryParse(this.Value.ToString(), out dateValue))
                {
                    ctl.Value = dateValue;
                }
                else
                {
                    ctl.Value = DateTime.Today;
                }
            }
        }

        public override Type EditType
        {
            get
            {
                // Return the type of the editing control that CalendarCell uses.
                return typeof(CalendarEditingControl);
            }
        }

        public override Type ValueType
        {
            get { return typeof(DateTime?); }
        }

        public override object DefaultNewRowValue
        {
            get
            {
                return null;
            }
        }
    }
}
