using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace ZE_Printer_Evaluation
{
    public partial class MainForm : Form
    {
        public MainForm()
        {
            InitializeComponent();
            LoadScreen(new HomeForm());
        }

        public void LoadScreen(UserControl newScreen)
        {
            panelContainer.Controls.Clear();
            newScreen.Dock = DockStyle.Fill;
            panelContainer.Controls.Add(newScreen);
        }
    }
}
