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
            this.panelHeader = new System.Windows.Forms.Panel();
            this.headerLayout = new System.Windows.Forms.TableLayoutPanel();
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.btnHome = new System.Windows.Forms.Button();
            this.lblTitle = new System.Windows.Forms.Label();
            this.panelBody = new System.Windows.Forms.Panel();
            this.tileLayout = new System.Windows.Forms.TableLayoutPanel();
            this.panelZE511 = new System.Windows.Forms.Panel();
            this.lblZE511 = new System.Windows.Forms.Label();
            this.pictureBoxZE511 = new System.Windows.Forms.PictureBox();
            this.panelZE500 = new System.Windows.Forms.Panel();
            this.lblZE500 = new System.Windows.Forms.Label();
            this.pictureBoxZE500 = new System.Windows.Forms.PictureBox();
            this.panelS84ex = new System.Windows.Forms.Panel();
            this.lblS84ex = new System.Windows.Forms.Label();
            this.pictureBoxS84ex = new System.Windows.Forms.PictureBox();
            this.panelSnx = new System.Windows.Forms.Panel();
            this.lblSnx = new System.Windows.Forms.Label();
            this.pictureBoxSnx = new System.Windows.Forms.PictureBox();
            this.panelContainer = new System.Windows.Forms.Panel();
            this.panelHeader.SuspendLayout();
            this.headerLayout.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.panelBody.SuspendLayout();
            this.tileLayout.SuspendLayout();
            this.panelZE511.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxZE511)).BeginInit();
            this.panelZE500.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxZE500)).BeginInit();
            this.panelS84ex.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxS84ex)).BeginInit();
            this.panelSnx.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxSnx)).BeginInit();
            this.SuspendLayout();
            // 
            // panelHeader
            // 
            this.panelHeader.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(56)))), ((int)(((byte)(149)))));
            this.panelHeader.Controls.Add(this.headerLayout);
            this.panelHeader.Dock = System.Windows.Forms.DockStyle.Top;
            this.panelHeader.Location = new System.Drawing.Point(0, 0);
            this.panelHeader.MinimumSize = new System.Drawing.Size(0, 60);
            this.panelHeader.Name = "panelHeader";
            this.panelHeader.Size = new System.Drawing.Size(1649, 60);
            this.panelHeader.TabIndex = 1;
            // 
            // headerLayout
            // 
            this.headerLayout.ColumnCount = 3;
            this.headerLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 88F));
            this.headerLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.headerLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Absolute, 200F));
            this.headerLayout.Controls.Add(this.pictureBox1, 2, 0);
            this.headerLayout.Controls.Add(this.btnHome, 0, 0);
            this.headerLayout.Controls.Add(this.lblTitle, 1, 0);
            this.headerLayout.Dock = System.Windows.Forms.DockStyle.Fill;
            this.headerLayout.Location = new System.Drawing.Point(0, 0);
            this.headerLayout.Name = "headerLayout";
            this.headerLayout.RowCount = 1;
            this.headerLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.headerLayout.Size = new System.Drawing.Size(1649, 60);
            this.headerLayout.TabIndex = 6;
            // 
            // pictureBox1
            // 
            this.pictureBox1.BackColor = System.Drawing.Color.White;
            this.pictureBox1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.pictureBox1.Image = ((System.Drawing.Image)(resources.GetObject("pictureBox1.Image")));
            this.pictureBox1.Location = new System.Drawing.Point(1452, 3);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(194, 54);
            this.pictureBox1.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBox1.TabIndex = 3;
            this.pictureBox1.TabStop = false;
            // 
            // btnHome
            // 
            this.btnHome.BackColor = System.Drawing.Color.White;
            this.btnHome.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnHome.Dock = System.Windows.Forms.DockStyle.Fill;
            this.btnHome.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHome.Font = new System.Drawing.Font("Microsoft JhengHei", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnHome.Location = new System.Drawing.Point(3, 3);
            this.btnHome.Name = "btnHome";
            this.btnHome.Size = new System.Drawing.Size(82, 54);
            this.btnHome.TabIndex = 5;
            this.btnHome.Text = "Home";
            this.btnHome.UseVisualStyleBackColor = false;
            this.btnHome.Visible = false;
            this.btnHome.Click += new System.EventHandler(this.btnHome_Click);
            // 
            // lblTitle
            // 
            this.lblTitle.AutoSize = true;
            this.lblTitle.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lblTitle.Font = new System.Drawing.Font("Microsoft JhengHei", 14F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblTitle.ForeColor = System.Drawing.Color.White;
            this.lblTitle.Location = new System.Drawing.Point(91, 0);
            this.lblTitle.Name = "lblTitle";
            this.lblTitle.Size = new System.Drawing.Size(1355, 60);
            this.lblTitle.TabIndex = 2;
            this.lblTitle.Text = "Zebra and Sato Printer Evaluation";
            this.lblTitle.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // panelBody
            // 
            this.panelBody.Controls.Add(this.tileLayout);
            this.panelBody.Controls.Add(this.panelContainer);
            this.panelBody.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panelBody.Location = new System.Drawing.Point(0, 60);
            this.panelBody.Name = "panelBody";
            this.panelBody.Size = new System.Drawing.Size(1649, 864);
            this.panelBody.TabIndex = 6;
            // 
            // tileLayout
            // 
            this.tileLayout.ColumnCount = 4;
            this.tileLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tileLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tileLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tileLayout.ColumnStyles.Add(new System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 25F));
            this.tileLayout.Controls.Add(this.panelZE511, 0, 0);
            this.tileLayout.Controls.Add(this.panelZE500, 1, 0);
            this.tileLayout.Controls.Add(this.panelS84ex, 2, 0);
            this.tileLayout.Controls.Add(this.panelSnx, 3, 0);
            this.tileLayout.Dock = System.Windows.Forms.DockStyle.Fill;
            this.tileLayout.Location = new System.Drawing.Point(0, 0);
            this.tileLayout.Name = "tileLayout";
            this.tileLayout.RowCount = 1;
            this.tileLayout.RowStyles.Add(new System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100F));
            this.tileLayout.Size = new System.Drawing.Size(1649, 864);
            this.tileLayout.TabIndex = 0;
            // 
            // panelZE511
            // 
            this.panelZE511.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.panelZE511.BackColor = System.Drawing.Color.White;
            this.panelZE511.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.panelZE511.Controls.Add(this.lblZE511);
            this.panelZE511.Controls.Add(this.pictureBoxZE511);
            this.panelZE511.Location = new System.Drawing.Point(18, 217);
            this.panelZE511.Name = "panelZE511";
            this.panelZE511.Size = new System.Drawing.Size(375, 430);
            this.panelZE511.TabIndex = 2;
            // 
            // lblZE511
            // 
            this.lblZE511.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lblZE511.Font = new System.Drawing.Font("Microsoft JhengHei", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblZE511.Location = new System.Drawing.Point(0, 392);
            this.lblZE511.Name = "lblZE511";
            this.lblZE511.Size = new System.Drawing.Size(373, 36);
            this.lblZE511.TabIndex = 4;
            this.lblZE511.Text = "Zebra ZE511 / ZE521";
            this.lblZE511.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // pictureBoxZE511
            // 
            this.pictureBoxZE511.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pictureBoxZE511.Dock = System.Windows.Forms.DockStyle.Top;
            this.pictureBoxZE511.Image = ((System.Drawing.Image)(resources.GetObject("pictureBoxZE511.Image")));
            this.pictureBoxZE511.Location = new System.Drawing.Point(0, 0);
            this.pictureBoxZE511.Name = "pictureBoxZE511";
            this.pictureBoxZE511.Size = new System.Drawing.Size(373, 392);
            this.pictureBoxZE511.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBoxZE511.TabIndex = 0;
            this.pictureBoxZE511.TabStop = false;
            this.pictureBoxZE511.Click += new System.EventHandler(this.pictureBoxZE511_Click);
            // 
            // panelZE500
            // 
            this.panelZE500.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.panelZE500.BackColor = System.Drawing.Color.White;
            this.panelZE500.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.panelZE500.Controls.Add(this.lblZE500);
            this.panelZE500.Controls.Add(this.pictureBoxZE500);
            this.panelZE500.Location = new System.Drawing.Point(430, 217);
            this.panelZE500.Name = "panelZE500";
            this.panelZE500.Size = new System.Drawing.Size(375, 430);
            this.panelZE500.TabIndex = 5;
            // 
            // lblZE500
            // 
            this.lblZE500.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lblZE500.Font = new System.Drawing.Font("Microsoft JhengHei", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblZE500.Location = new System.Drawing.Point(0, 392);
            this.lblZE500.Name = "lblZE500";
            this.lblZE500.Size = new System.Drawing.Size(373, 36);
            this.lblZE500.TabIndex = 4;
            this.lblZE500.Text = "Zebra ZE500";
            this.lblZE500.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // pictureBoxZE500
            // 
            this.pictureBoxZE500.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pictureBoxZE500.Dock = System.Windows.Forms.DockStyle.Top;
            this.pictureBoxZE500.Image = ((System.Drawing.Image)(resources.GetObject("pictureBoxZE500.Image")));
            this.pictureBoxZE500.Location = new System.Drawing.Point(0, 0);
            this.pictureBoxZE500.Name = "pictureBoxZE500";
            this.pictureBoxZE500.Size = new System.Drawing.Size(373, 392);
            this.pictureBoxZE500.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBoxZE500.TabIndex = 0;
            this.pictureBoxZE500.TabStop = false;
            this.pictureBoxZE500.Click += new System.EventHandler(this.pictureBoxZE500_Click);
            // 
            // panelS84ex
            // 
            this.panelS84ex.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.panelS84ex.BackColor = System.Drawing.Color.White;
            this.panelS84ex.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.panelS84ex.Controls.Add(this.lblS84ex);
            this.panelS84ex.Controls.Add(this.pictureBoxS84ex);
            this.panelS84ex.Location = new System.Drawing.Point(842, 217);
            this.panelS84ex.Name = "panelS84ex";
            this.panelS84ex.Size = new System.Drawing.Size(375, 430);
            this.panelS84ex.TabIndex = 5;
            // 
            // lblS84ex
            // 
            this.lblS84ex.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lblS84ex.Font = new System.Drawing.Font("Microsoft JhengHei", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblS84ex.Location = new System.Drawing.Point(0, 392);
            this.lblS84ex.Name = "lblS84ex";
            this.lblS84ex.Size = new System.Drawing.Size(373, 36);
            this.lblS84ex.TabIndex = 4;
            this.lblS84ex.Text = "Sato S84/86-ex";
            this.lblS84ex.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // pictureBoxS84ex
            // 
            this.pictureBoxS84ex.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pictureBoxS84ex.Dock = System.Windows.Forms.DockStyle.Top;
            this.pictureBoxS84ex.Image = ((System.Drawing.Image)(resources.GetObject("pictureBoxS84ex.Image")));
            this.pictureBoxS84ex.Location = new System.Drawing.Point(0, 0);
            this.pictureBoxS84ex.Name = "pictureBoxS84ex";
            this.pictureBoxS84ex.Size = new System.Drawing.Size(373, 392);
            this.pictureBoxS84ex.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBoxS84ex.TabIndex = 0;
            this.pictureBoxS84ex.TabStop = false;
            this.pictureBoxS84ex.Click += new System.EventHandler(this.pictureBoxS84ex_Click);
            // 
            // panelSnx
            // 
            this.panelSnx.Anchor = System.Windows.Forms.AnchorStyles.None;
            this.panelSnx.BackColor = System.Drawing.Color.White;
            this.panelSnx.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.panelSnx.Controls.Add(this.lblSnx);
            this.panelSnx.Controls.Add(this.pictureBoxSnx);
            this.panelSnx.Location = new System.Drawing.Point(1255, 217);
            this.panelSnx.Name = "panelSnx";
            this.panelSnx.Size = new System.Drawing.Size(375, 430);
            this.panelSnx.TabIndex = 5;
            // 
            // lblSnx
            // 
            this.lblSnx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.lblSnx.Font = new System.Drawing.Font("Microsoft JhengHei", 18F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSnx.Location = new System.Drawing.Point(0, 392);
            this.lblSnx.Name = "lblSnx";
            this.lblSnx.Size = new System.Drawing.Size(373, 36);
            this.lblSnx.TabIndex = 4;
            this.lblSnx.Text = "Sato S84/86NX";
            this.lblSnx.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // pictureBoxSnx
            // 
            this.pictureBoxSnx.Cursor = System.Windows.Forms.Cursors.Hand;
            this.pictureBoxSnx.Dock = System.Windows.Forms.DockStyle.Top;
            this.pictureBoxSnx.Image = ((System.Drawing.Image)(resources.GetObject("pictureBoxSnx.Image")));
            this.pictureBoxSnx.Location = new System.Drawing.Point(0, 0);
            this.pictureBoxSnx.Name = "pictureBoxSnx";
            this.pictureBoxSnx.Size = new System.Drawing.Size(373, 392);
            this.pictureBoxSnx.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
            this.pictureBoxSnx.TabIndex = 0;
            this.pictureBoxSnx.TabStop = false;
            this.pictureBoxSnx.Click += new System.EventHandler(this.pictureBoxSnx_Click);
            // 
            // panelContainer
            // 
            this.panelContainer.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panelContainer.Location = new System.Drawing.Point(0, 0);
            this.panelContainer.Name = "panelContainer";
            this.panelContainer.Size = new System.Drawing.Size(1649, 864);
            this.panelContainer.TabIndex = 1;
            this.panelContainer.Visible = false;
            // 
            // MainForm
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.panelBody);
            this.Controls.Add(this.panelHeader);
            this.MinimumSize = new System.Drawing.Size(909, 607);
            this.Name = "MainForm";
            this.Size = new System.Drawing.Size(1649, 924);
            this.panelHeader.ResumeLayout(false);
            this.headerLayout.ResumeLayout(false);
            this.headerLayout.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.panelBody.ResumeLayout(false);
            this.tileLayout.ResumeLayout(false);
            this.panelZE511.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxZE511)).EndInit();
            this.panelZE500.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxZE500)).EndInit();
            this.panelS84ex.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxS84ex)).EndInit();
            this.panelSnx.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBoxSnx)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private Panel panelHeader;
        private Button btnHome;
        private TableLayoutPanel headerLayout;
        private Label lblTitle;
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
