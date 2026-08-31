using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    public partial class MainForm : UserControl
    {
        public MainForm()
        {
            InitializeComponent();
        }

        public void LoadScreen(UserControl newScreen)
        {
            panelContainer.Controls.Clear();
            newScreen.Dock = DockStyle.Fill;
            panelContainer.Controls.Add(newScreen);

            tileLayout.Visible = false;
            panelContainer.Visible = true;
            btnHome.Visible = true;
        }

        public void ShowHome()
        {
            panelContainer.Controls.Clear();
            panelContainer.Visible = false;
            tileLayout.Visible = true;
            btnHome.Visible = false;
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            ShowHome();
        }

        private void panel1_Resize(object sender, EventArgs e)
        {
            pictureBox1.Left = (panel1.ClientSize.Width - pictureBox1.Width) / 2;
            pictureBox1.Top = (panel1.ClientSize.Height - pictureBox1.Height) / 2;
        }

        private void pictureBoxZE511_Click(object sender, EventArgs e)
        {
            LoadScreen(new ZE511_ZE521());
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

        public static MainForm? FindMainForm(Control control)
        {
            for (Control? current = control.Parent; current != null; current = current.Parent)
            {
                if (current is MainForm mainForm)
                {
                    return mainForm;
                }
            }

            return null;
        }
    }
}
