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
    public partial class HomeForm : Form
    {
        public HomeForm()
        {
            InitializeComponent();
        }

        private void pictureBoxZE511_Click(object sender, EventArgs e)
        {
            this.Hide();

            using (ZE511_ZE521 zeForm = new ZE511_ZE521())
            {
                // Open the form and capture the result when it closes
                DialogResult result = zeForm.ShowDialog();

                if (result == DialogResult.OK)
                {
                    // The Back button was clicked
                    this.Show();
                }
                else
                {
                    // The 'X' was clicked. Closing the startup form ends the entire application.
                    this.Close();
                }
            }
        }

        private void pictureBoxZE500_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Coming soon.");
            //this.Hide();

            //using (ZE500 zeForm = new ZE500())
            //{
            //    // Open the form and capture the result when it closes
            //    DialogResult result = zeForm.ShowDialog();

            //    if (result == DialogResult.OK)
            //    {
            //        // The Back button was clicked
            //        this.Show();
            //    }
            //    else
            //    {
            //        // The 'X' was clicked. Closing the startup form ends the entire application.
            //        this.Close();
            //    }
            //}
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
