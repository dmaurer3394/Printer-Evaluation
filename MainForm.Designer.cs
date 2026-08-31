namespace ZE_Printer_Evaluation
{
    partial class MainForm
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Component Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(MainForm));
            panelHeader = new Panel();
            btnHome = new Button();
            headerLayout = new TableLayoutPanel();
            panel1 = new Panel();
            pictureBox1 = new PictureBox();
            lblTitle = new Label();
            panelBody = new Panel();
            panelContainer = new Panel();
            tileLayout = new TableLayoutPanel();
            panelZE511 = new Panel();
            lblZE511 = new Label();
            pictureBoxZE511 = new PictureBox();
            panelZE500 = new Panel();
            lblZE500 = new Label();
            pictureBoxZE500 = new PictureBox();
            panelS84ex = new Panel();
            lblS84ex = new Label();
            pictureBoxS84ex = new PictureBox();
            panelSnx = new Panel();
            lblSnx = new Label();
            pictureBoxSnx = new PictureBox();
            panelHeader.SuspendLayout();
            headerLayout.SuspendLayout();
            panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
            panelBody.SuspendLayout();
            tileLayout.SuspendLayout();
            panelZE511.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxZE511).BeginInit();
            panelZE500.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxZE500).BeginInit();
            panelS84ex.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxS84ex).BeginInit();
            panelSnx.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxSnx).BeginInit();
            SuspendLayout();
            //
            // panelHeader
            //
            panelHeader.BackColor = Color.FromArgb(0, 56, 149);
            panelHeader.Controls.Add(btnHome);
            panelHeader.Controls.Add(headerLayout);
            panelHeader.Dock = DockStyle.Top;
            panelHeader.Location = new Point(0, 0);
            panelHeader.MinimumSize = new Size(0, 260);
            panelHeader.Name = "panelHeader";
            panelHeader.Size = new Size(1924, 260);
            panelHeader.TabIndex = 1;
            //
            // btnHome
            //
            btnHome.Anchor = AnchorStyles.Top | AnchorStyles.Left;
            btnHome.BackColor = Color.White;
            btnHome.Cursor = Cursors.Hand;
            btnHome.FlatStyle = FlatStyle.Flat;
            btnHome.Font = new Font("Microsoft JhengHei", 12F, FontStyle.Bold, GraphicsUnit.Point, 0);
            btnHome.Location = new Point(24, 16);
            btnHome.Name = "btnHome";
            btnHome.Size = new Size(120, 44);
            btnHome.TabIndex = 5;
            btnHome.Text = "Home";
            btnHome.UseVisualStyleBackColor = false;
            btnHome.Visible = false;
            btnHome.Click += btnHome_Click;
            //
            // headerLayout
            //
            headerLayout.ColumnCount = 1;
            headerLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            headerLayout.Controls.Add(panel1, 0, 0);
            headerLayout.Controls.Add(lblTitle, 0, 1);
            headerLayout.Dock = DockStyle.Fill;
            headerLayout.Location = new Point(0, 0);
            headerLayout.Name = "headerLayout";
            headerLayout.RowCount = 2;
            headerLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 160F));
            headerLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            headerLayout.Size = new Size(1924, 260);
            headerLayout.TabIndex = 6;
            //
            // panel1
            //
            panel1.BackColor = Color.White;
            panel1.Controls.Add(pictureBox1);
            panel1.Dock = DockStyle.Fill;
            panel1.Location = new Point(0, 0);
            panel1.Margin = new Padding(0);
            panel1.Name = "panel1";
            panel1.Size = new Size(1924, 160);
            panel1.TabIndex = 4;
            panel1.Resize += panel1_Resize;
            //
            // pictureBox1
            //
            pictureBox1.BackColor = Color.White;
            pictureBox1.Image = (Image)resources.GetObject("pictureBox1.Image");
            pictureBox1.Location = new Point(794, 8);
            pictureBox1.Name = "pictureBox1";
            pictureBox1.Size = new Size(336, 144);
            pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBox1.TabIndex = 3;
            pictureBox1.TabStop = false;
            //
            // lblTitle
            //
            lblTitle.Anchor = AnchorStyles.None;
            lblTitle.AutoSize = true;
            lblTitle.Font = new Font("Microsoft JhengHei", 27.75F, FontStyle.Bold, GraphicsUnit.Point, 0);
            lblTitle.ForeColor = Color.White;
            lblTitle.Location = new Point(654, 27);
            lblTitle.Name = "lblTitle";
            lblTitle.Size = new Size(617, 47);
            lblTitle.TabIndex = 2;
            lblTitle.Text = "Zebra and Sato Printer Evaluation";
            lblTitle.TextAlign = ContentAlignment.MiddleCenter;
            //
            // panelBody
            //
            panelBody.Controls.Add(panelContainer);
            panelBody.Controls.Add(tileLayout);
            panelBody.Dock = DockStyle.Fill;
            panelBody.Location = new Point(0, 260);
            panelBody.Name = "panelBody";
            panelBody.Size = new Size(1924, 806);
            panelBody.TabIndex = 6;
            //
            // panelContainer
            //
            panelContainer.Dock = DockStyle.Fill;
            panelContainer.Location = new Point(0, 0);
            panelContainer.Name = "panelContainer";
            panelContainer.Size = new Size(1924, 806);
            panelContainer.TabIndex = 1;
            panelContainer.Visible = false;
            //
            // tileLayout
            //
            tileLayout.ColumnCount = 4;
            tileLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tileLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tileLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tileLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            tileLayout.Controls.Add(panelZE511, 0, 0);
            tileLayout.Controls.Add(panelZE500, 1, 0);
            tileLayout.Controls.Add(panelS84ex, 2, 0);
            tileLayout.Controls.Add(panelSnx, 3, 0);
            tileLayout.Dock = DockStyle.Fill;
            tileLayout.Location = new Point(0, 0);
            tileLayout.Name = "tileLayout";
            tileLayout.RowCount = 1;
            tileLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            tileLayout.Size = new Size(1924, 806);
            tileLayout.TabIndex = 0;
            //
            // panelZE511
            //
            panelZE511.Anchor = AnchorStyles.None;
            panelZE511.BackColor = Color.White;
            panelZE511.BorderStyle = BorderStyle.FixedSingle;
            panelZE511.Controls.Add(lblZE511);
            panelZE511.Controls.Add(pictureBoxZE511);
            panelZE511.Location = new Point(89, 237);
            panelZE511.Name = "panelZE511";
            panelZE511.Size = new Size(332, 332);
            panelZE511.TabIndex = 2;
            //
            // lblZE511
            //
            lblZE511.AutoSize = true;
            lblZE511.Font = new Font("Microsoft JhengHei", 14.25F, FontStyle.Bold, GraphicsUnit.Point, 0);
            lblZE511.Location = new Point(64, 296);
            lblZE511.Name = "lblZE511";
            lblZE511.Size = new Size(199, 24);
            lblZE511.TabIndex = 4;
            lblZE511.Text = "Zebra ZE511 / ZE521";
            //
            // pictureBoxZE511
            //
            pictureBoxZE511.Cursor = Cursors.Hand;
            pictureBoxZE511.Image = (Image)resources.GetObject("pictureBoxZE511.Image");
            pictureBoxZE511.Location = new Point(16, 0);
            pictureBoxZE511.Name = "pictureBoxZE511";
            pictureBoxZE511.Size = new Size(296, 280);
            pictureBoxZE511.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBoxZE511.TabIndex = 0;
            pictureBoxZE511.TabStop = false;
            pictureBoxZE511.Click += pictureBoxZE511_Click;
            //
            // panelZE500
            //
            panelZE500.Anchor = AnchorStyles.None;
            panelZE500.BackColor = Color.White;
            panelZE500.BorderStyle = BorderStyle.FixedSingle;
            panelZE500.Controls.Add(lblZE500);
            panelZE500.Controls.Add(pictureBoxZE500);
            panelZE500.Location = new Point(449, 237);
            panelZE500.Name = "panelZE500";
            panelZE500.Size = new Size(332, 332);
            panelZE500.TabIndex = 5;
            //
            // lblZE500
            //
            lblZE500.AutoSize = true;
            lblZE500.Font = new Font("Microsoft JhengHei", 14.25F, FontStyle.Bold, GraphicsUnit.Point, 0);
            lblZE500.Location = new Point(104, 296);
            lblZE500.Name = "lblZE500";
            lblZE500.Size = new Size(125, 24);
            lblZE500.TabIndex = 4;
            lblZE500.Text = "Zebra ZE500";
            //
            // pictureBoxZE500
            //
            pictureBoxZE500.Cursor = Cursors.Hand;
            pictureBoxZE500.Image = (Image)resources.GetObject("pictureBoxZE500.Image");
            pictureBoxZE500.Location = new Point(16, 0);
            pictureBoxZE500.Name = "pictureBoxZE500";
            pictureBoxZE500.Size = new Size(296, 280);
            pictureBoxZE500.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBoxZE500.TabIndex = 0;
            pictureBoxZE500.TabStop = false;
            pictureBoxZE500.Click += pictureBoxZE500_Click;
            //
            // panelS84ex
            //
            panelS84ex.Anchor = AnchorStyles.None;
            panelS84ex.BackColor = Color.White;
            panelS84ex.BorderStyle = BorderStyle.FixedSingle;
            panelS84ex.Controls.Add(lblS84ex);
            panelS84ex.Controls.Add(pictureBoxS84ex);
            panelS84ex.Location = new Point(809, 237);
            panelS84ex.Name = "panelS84ex";
            panelS84ex.Size = new Size(332, 332);
            panelS84ex.TabIndex = 5;
            //
            // lblS84ex
            //
            lblS84ex.AutoSize = true;
            lblS84ex.Font = new Font("Microsoft JhengHei", 14.25F, FontStyle.Bold, GraphicsUnit.Point, 0);
            lblS84ex.Location = new Point(96, 296);
            lblS84ex.Name = "lblS84ex";
            lblS84ex.Size = new Size(148, 24);
            lblS84ex.TabIndex = 4;
            lblS84ex.Text = "Sato S84/86-ex";
            //
            // pictureBoxS84ex
            //
            pictureBoxS84ex.Cursor = Cursors.Hand;
            pictureBoxS84ex.Image = (Image)resources.GetObject("pictureBoxS84ex.Image");
            pictureBoxS84ex.Location = new Point(16, 0);
            pictureBoxS84ex.Name = "pictureBoxS84ex";
            pictureBoxS84ex.Size = new Size(296, 280);
            pictureBoxS84ex.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBoxS84ex.TabIndex = 0;
            pictureBoxS84ex.TabStop = false;
            pictureBoxS84ex.Click += pictureBoxS84ex_Click;
            //
            // panelSnx
            //
            panelSnx.Anchor = AnchorStyles.None;
            panelSnx.BackColor = Color.White;
            panelSnx.BorderStyle = BorderStyle.FixedSingle;
            panelSnx.Controls.Add(lblSnx);
            panelSnx.Controls.Add(pictureBoxSnx);
            panelSnx.Location = new Point(1169, 237);
            panelSnx.Name = "panelSnx";
            panelSnx.Size = new Size(332, 332);
            panelSnx.TabIndex = 5;
            //
            // lblSnx
            //
            lblSnx.AutoSize = true;
            lblSnx.Font = new Font("Microsoft JhengHei", 14.25F, FontStyle.Bold, GraphicsUnit.Point, 0);
            lblSnx.Location = new Point(96, 296);
            lblSnx.Name = "lblSnx";
            lblSnx.Size = new Size(148, 24);
            lblSnx.TabIndex = 4;
            lblSnx.Text = "Sato S84/86NX";
            //
            // pictureBoxSnx
            //
            pictureBoxSnx.Cursor = Cursors.Hand;
            pictureBoxSnx.Image = (Image)resources.GetObject("pictureBoxSnx.Image");
            pictureBoxSnx.Location = new Point(16, 0);
            pictureBoxSnx.Name = "pictureBoxSnx";
            pictureBoxSnx.Size = new Size(296, 280);
            pictureBoxSnx.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBoxSnx.TabIndex = 0;
            pictureBoxSnx.TabStop = false;
            pictureBoxSnx.Click += pictureBoxSnx_Click;
            //
            // MainForm
            //
            AutoScaleDimensions = new SizeF(7F, 15F);
            AutoScaleMode = AutoScaleMode.Font;
            Controls.Add(panelBody);
            Controls.Add(panelHeader);
            MinimumSize = new Size(1060, 700);
            Name = "MainForm";
            Size = new Size(1924, 1066);
            panelHeader.ResumeLayout(false);
            headerLayout.ResumeLayout(false);
            headerLayout.PerformLayout();
            panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
            panelBody.ResumeLayout(false);
            tileLayout.ResumeLayout(false);
            panelZE511.ResumeLayout(false);
            panelZE511.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxZE511).EndInit();
            panelZE500.ResumeLayout(false);
            panelZE500.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxZE500).EndInit();
            panelS84ex.ResumeLayout(false);
            panelS84ex.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxS84ex).EndInit();
            panelSnx.ResumeLayout(false);
            panelSnx.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)pictureBoxSnx).EndInit();
            ResumeLayout(false);
        }

        #endregion

        private Panel panelHeader;
        private Button btnHome;
        private TableLayoutPanel headerLayout;
        private Label lblTitle;
        private Panel panel1;
        private PictureBox pictureBox1;
        private Panel panelBody;
        private Panel panelContainer;
        private TableLayoutPanel tileLayout;
        private Panel panelZE511;
        private Label lblZE511;
        private PictureBox pictureBoxZE511;
        private Panel panelZE500;
        private Label lblZE500;
        private PictureBox pictureBoxZE500;
        private Panel panelS84ex;
        private Label lblS84ex;
        private PictureBox pictureBoxS84ex;
        private Panel panelSnx;
        private Label lblSnx;
        private PictureBox pictureBoxSnx;
    }
}
