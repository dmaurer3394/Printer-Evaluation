using Microsoft.VisualBasic;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    public partial class HomeForm : UserControl
    {
        public HomeForm()
        {
            InitializeComponent();
        }

        private void pictureBoxZE511_Click(object sender, EventArgs e)
        {
            MainForm main = (MainForm)this.ParentForm;
            main.LoadScreen(new ZE511_ZE521());
        }

        private void pictureBoxZE500_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Coming soon.");
        }

        private void pictureBoxS84ex_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Coming soon.");
        }

        private void pictureBoxSnx_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Coming soon.");
        }
    }
}
