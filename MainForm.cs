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
        private const string DefaultTitle = "Zebra and Sato Printer Evaluation";

        public MainForm()
        {
            InitializeComponent();
        }

        public void LoadScreen(UserControl newScreen, string title)
        {
            panelContainer.Controls.Clear();
            newScreen.Dock = DockStyle.Fill;
            panelContainer.Controls.Add(newScreen);

            tileLayout.Visible = false;
            panelContainer.Visible = true;
            btnHome.Visible = true;
            lblTitle.Text = title;
        }

        public void ShowHome()
        {
            panelContainer.Controls.Clear();
            panelContainer.Visible = false;
            tileLayout.Visible = true;
            btnHome.Visible = false;
            lblTitle.Text = DefaultTitle;
        }

        private void btnHome_Click(object sender, EventArgs e)
        {
            if (panelContainer.Controls.Count > 0)
            {
                DialogResult result = MessageBox.Show(
                    "Return to the home screen? All entered data will be lost.",
                    "Confirm Return Home",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.None,
                    MessageBoxDefaultButton.Button2);

                if (result != DialogResult.Yes)
                {
                    return;
                }
            }

            ShowHome();
        }

        private void pictureBoxZE511_Click(object sender, EventArgs e)
        {
            LoadScreen(new ZE511_ZE521(), "ZE511 / ZE521 Evaluation");
        }

        private void pictureBoxZE500_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Zebra ZE500 evaluation module is in development.", "Zebra ZE500");
            //LoadScreen(new ZE500(), "ZE500 Evaluation");
        }

        private void pictureBoxS84ex_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Sato S84ex evaluation module is in development.", "Sato S84/84-ex");
            //LoadScreen(new S84_S86ex(), "Sato S84/86-ex Evaluation");
        }

        private void pictureBoxSnx_Click(object sender, EventArgs e)
        {
            MessageBox.Show("Sato S84nx evaluation module is in development.", "Sato S84/86NX");
            //LoadScreen(new S84_S86NX(), "Sato S84/86NX Evaluation");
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
