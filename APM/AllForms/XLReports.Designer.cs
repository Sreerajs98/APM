namespace APM
{
    partial class XLReports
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

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            this.toolTipBtn = new System.Windows.Forms.ToolTip(this.components);
            this.CheckBox_All = new System.Windows.Forms.CheckBox();
            this.CheckBox_CurrentRev = new System.Windows.Forms.CheckBox();
            this.btnHrIdentifier = new System.Windows.Forms.Button();
            this.btnCancel = new System.Windows.Forms.Button();
            this.clbReportTypes = new System.Windows.Forms.CheckedListBox();
            this.checkBox1 = new System.Windows.Forms.CheckBox();
            this.dataGridView1 = new System.Windows.Forms.DataGridView();
            this.panel3 = new System.Windows.Forms.Panel();
            this.label1 = new System.Windows.Forms.Label();
            this.backgroundWorker1 = new System.ComponentModel.BackgroundWorker();
            this.backgroundWorker2 = new System.ComponentModel.BackgroundWorker();
            this.backgroundWorker3 = new System.ComponentModel.BackgroundWorker();
            this.backgroundWorker4 = new System.ComponentModel.BackgroundWorker();
            this.btnCreate = new ComponentFactory.Krypton.Toolkit.KryptonButton();
            this.label2 = new System.Windows.Forms.Label();
            this.lblPhaseID = new System.Windows.Forms.Label();
            this.lblPhaseRevID = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.timer1 = new System.Windows.Forms.Timer(this.components);
            this.label3 = new System.Windows.Forms.Label();
            this.toolStrip2 = new System.Windows.Forms.ToolStrip();
            this.toolStripLabel1 = new System.Windows.Forms.ToolStripLabel();
            this.statusfolderloc = new System.Windows.Forms.ToolStripStatusLabel();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).BeginInit();
            this.panel3.SuspendLayout();
            this.toolStrip2.SuspendLayout();
            this.SuspendLayout();
            // 
            // toolTipBtn
            // 
            this.toolTipBtn.AutomaticDelay = 200;
            this.toolTipBtn.AutoPopDelay = 750;
            this.toolTipBtn.InitialDelay = 200;
            this.toolTipBtn.ReshowDelay = 40;
            // 
            // CheckBox_All
            // 
            this.CheckBox_All.AutoSize = true;
            this.CheckBox_All.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.CheckBox_All.ForeColor = System.Drawing.Color.Black;
            this.CheckBox_All.Location = new System.Drawing.Point(18, 113);
            this.CheckBox_All.Name = "CheckBox_All";
            this.CheckBox_All.Size = new System.Drawing.Size(72, 21);
            this.CheckBox_All.TabIndex = 1147;
            this.CheckBox_All.Text = "Select All";
            this.toolTipBtn.SetToolTip(this.CheckBox_All, "Select All Reports");
            this.CheckBox_All.UseVisualStyleBackColor = true;
            this.CheckBox_All.CheckedChanged += new System.EventHandler(this.CheckBox_All_CheckedChanged);
            // 
            // CheckBox_CurrentRev
            // 
            this.CheckBox_CurrentRev.AutoSize = true;
            this.CheckBox_CurrentRev.BackColor = System.Drawing.Color.Ivory;
            this.CheckBox_CurrentRev.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.CheckBox_CurrentRev.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(0)))));
            this.CheckBox_CurrentRev.Location = new System.Drawing.Point(158, 113);
            this.CheckBox_CurrentRev.Name = "CheckBox_CurrentRev";
            this.CheckBox_CurrentRev.Size = new System.Drawing.Size(132, 21);
            this.CheckBox_CurrentRev.TabIndex = 1154;
            this.CheckBox_CurrentRev.Text = "Current Revision Data";
            this.toolTipBtn.SetToolTip(this.CheckBox_CurrentRev, "Get Only the Current Revision Data");
            this.CheckBox_CurrentRev.UseVisualStyleBackColor = false;
            this.CheckBox_CurrentRev.CheckedChanged += new System.EventHandler(this.CheckBox_CurrentRev_CheckedChanged);
            // 
            // btnHrIdentifier
            // 
            this.btnHrIdentifier.BackColor = System.Drawing.Color.OldLace;
            this.btnHrIdentifier.FlatAppearance.BorderColor = System.Drawing.Color.Gold;
            this.btnHrIdentifier.FlatAppearance.BorderSize = 2;
            this.btnHrIdentifier.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnHrIdentifier.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnHrIdentifier.Image = global::APM.Properties.Resources.BU;
            this.btnHrIdentifier.ImageAlign = System.Drawing.ContentAlignment.BottomLeft;
            this.btnHrIdentifier.Location = new System.Drawing.Point(238, 379);
            this.btnHrIdentifier.Name = "btnHrIdentifier";
            this.btnHrIdentifier.Size = new System.Drawing.Size(48, 30);
            this.btnHrIdentifier.TabIndex = 1158;
            this.btnHrIdentifier.Text = "HR Identifier";
            this.btnHrIdentifier.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.toolTipBtn.SetToolTip(this.btnHrIdentifier, "Grouped Assm List.. HR/BU/ANG/Misc...etc");
            this.btnHrIdentifier.UseVisualStyleBackColor = false;
            this.btnHrIdentifier.Click += new System.EventHandler(this.btnHrIdentifier_Click);
            // 
            // btnCancel
            // 
            this.btnCancel.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Right)));
            this.btnCancel.BackColor = System.Drawing.Color.WhiteSmoke;
            this.btnCancel.BackgroundImage = global::APM.Properties.Resources.close;
            this.btnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.btnCancel.Location = new System.Drawing.Point(276, 5);
            this.btnCancel.Name = "btnCancel";
            this.btnCancel.Size = new System.Drawing.Size(28, 28);
            this.btnCancel.TabIndex = 5;
            this.toolTipBtn.SetToolTip(this.btnCancel, "Cancel");
            this.btnCancel.UseVisualStyleBackColor = false;
            this.btnCancel.Click += new System.EventHandler(this.btnCancel_Click);
            // 
            // clbReportTypes
            // 
            this.clbReportTypes.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.clbReportTypes.BackColor = System.Drawing.Color.Ivory;
            this.clbReportTypes.CheckOnClick = true;
            this.clbReportTypes.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.clbReportTypes.FormattingEnabled = true;
            this.clbReportTypes.Location = new System.Drawing.Point(15, 134);
            this.clbReportTypes.Name = "clbReportTypes";
            this.clbReportTypes.Size = new System.Drawing.Size(271, 242);
            this.clbReportTypes.TabIndex = 1147;
            // 
            // checkBox1
            // 
            this.checkBox1.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.checkBox1.AutoSize = true;
            this.checkBox1.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.checkBox1.Location = new System.Drawing.Point(18, 379);
            this.checkBox1.Name = "checkBox1";
            this.checkBox1.Size = new System.Drawing.Size(134, 21);
            this.checkBox1.TabIndex = 1140;
            this.checkBox1.Text = "Without Customer Info";
            this.checkBox1.UseVisualStyleBackColor = true;
            this.checkBox1.CheckedChanged += new System.EventHandler(this.checkBox1_CheckedChanged);
            // 
            // dataGridView1
            // 
            this.dataGridView1.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridView1.Location = new System.Drawing.Point(304, 52);
            this.dataGridView1.Name = "dataGridView1";
            this.dataGridView1.Size = new System.Drawing.Size(207, 225);
            this.dataGridView1.TabIndex = 1;
            // 
            // panel3
            // 
            this.panel3.BackColor = System.Drawing.Color.SteelBlue;
            this.panel3.Controls.Add(this.label1);
            this.panel3.Location = new System.Drawing.Point(0, 5);
            this.panel3.Name = "panel3";
            this.panel3.Size = new System.Drawing.Size(276, 25);
            this.panel3.TabIndex = 1147;
            this.panel3.MouseDown += new System.Windows.Forms.MouseEventHandler(this.Common_MouseDown);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Impact", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.White;
            this.label1.Location = new System.Drawing.Point(12, 1);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(61, 20);
            this.label1.TabIndex = 0;
            this.label1.Text = "Reports";
            this.label1.MouseDown += new System.Windows.Forms.MouseEventHandler(this.Common_MouseDown);
            // 
            // backgroundWorker1
            // 
            this.backgroundWorker1.DoWork += new System.ComponentModel.DoWorkEventHandler(this.backgroundWorker1_DoWork);
            this.backgroundWorker1.RunWorkerCompleted += new System.ComponentModel.RunWorkerCompletedEventHandler(this.backgroundWorker1_RunWorkerCompleted);
            // 
            // backgroundWorker2
            // 
            this.backgroundWorker2.DoWork += new System.ComponentModel.DoWorkEventHandler(this.backgroundWorker2_DoWork);
            this.backgroundWorker2.RunWorkerCompleted += new System.ComponentModel.RunWorkerCompletedEventHandler(this.backgroundWorker2_RunWorkerCompleted);
            // 
            // backgroundWorker3
            // 
            this.backgroundWorker3.DoWork += new System.ComponentModel.DoWorkEventHandler(this.backgroundWorker3_DoWork);
            this.backgroundWorker3.RunWorkerCompleted += new System.ComponentModel.RunWorkerCompletedEventHandler(this.backgroundWorker3_RunWorkerCompleted);
            // 
            // backgroundWorker4
            // 
            this.backgroundWorker4.DoWork += new System.ComponentModel.DoWorkEventHandler(this.backgroundWorker4_DoWork);
            this.backgroundWorker4.RunWorkerCompleted += new System.ComponentModel.RunWorkerCompletedEventHandler(this.backgroundWorker4_RunWorkerCompleted);
            // 
            // btnCreate
            // 
            this.btnCreate.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.btnCreate.Location = new System.Drawing.Point(15, 425);
            this.btnCreate.Name = "btnCreate";
            this.btnCreate.Size = new System.Drawing.Size(271, 41);
            this.btnCreate.StateCommon.Back.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.CenterLeft;
            this.btnCreate.StateCommon.Border.Color1 = System.Drawing.Color.Silver;
            this.btnCreate.StateCommon.Border.Color2 = System.Drawing.Color.Red;
            this.btnCreate.StateCommon.Border.ColorStyle = ComponentFactory.Krypton.Toolkit.PaletteColorStyle.SolidAllLine;
            this.btnCreate.StateCommon.Border.Draw = ComponentFactory.Krypton.Toolkit.InheritBool.True;
            this.btnCreate.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.btnCreate.StateCommon.Border.Rounding = 8;
            this.btnCreate.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium", 12F);
            this.btnCreate.TabIndex = 1148;
            this.btnCreate.Values.ExtraText = "(Reports)";
            this.btnCreate.Values.Image = global::APM.Properties.Resources.download2;
            this.btnCreate.Values.Text = "Download";
            this.btnCreate.Click += new System.EventHandler(this.Create_Click);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.Color.Transparent;
            this.label2.Font = new System.Drawing.Font("Arial Narrow", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.SlateGray;
            this.label2.Location = new System.Drawing.Point(13, 75);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(47, 15);
            this.label2.TabIndex = 1151;
            this.label2.Text = "Revision:";
            this.label2.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // lblPhaseID
            // 
            this.lblPhaseID.AutoSize = true;
            this.lblPhaseID.BackColor = System.Drawing.Color.Ivory;
            this.lblPhaseID.Font = new System.Drawing.Font("Impact", 18F);
            this.lblPhaseID.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(0)))));
            this.lblPhaseID.Location = new System.Drawing.Point(61, 35);
            this.lblPhaseID.Name = "lblPhaseID";
            this.lblPhaseID.Size = new System.Drawing.Size(73, 29);
            this.lblPhaseID.TabIndex = 1149;
            this.lblPhaseID.Text = "phase";
            this.lblPhaseID.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblPhaseRevID
            // 
            this.lblPhaseRevID.AutoSize = true;
            this.lblPhaseRevID.BackColor = System.Drawing.Color.Ivory;
            this.lblPhaseRevID.Font = new System.Drawing.Font("Impact", 18F);
            this.lblPhaseRevID.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(0)))));
            this.lblPhaseRevID.Location = new System.Drawing.Point(61, 68);
            this.lblPhaseRevID.Name = "lblPhaseRevID";
            this.lblPhaseRevID.Size = new System.Drawing.Size(73, 29);
            this.lblPhaseRevID.TabIndex = 1152;
            this.lblPhaseRevID.Text = "phase";
            this.lblPhaseRevID.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            this.lblPhaseRevID.MouseLeave += new System.EventHandler(this.lblPhaseRevID_MouseLeave);
            this.lblPhaseRevID.MouseMove += new System.Windows.Forms.MouseEventHandler(this.lblPhaseRevID_MouseMove);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.Transparent;
            this.label4.Font = new System.Drawing.Font("Arial Narrow", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.SlateGray;
            this.label4.Location = new System.Drawing.Point(13, 42);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(47, 15);
            this.label4.TabIndex = 1153;
            this.label4.Text = "Phase ID:";
            this.label4.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // timer1
            // 
            this.timer1.Interval = 250;
            this.timer1.Tick += new System.EventHandler(this.timer1_Tick);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.Gainsboro;
            this.label3.Font = new System.Drawing.Font("Impact", 14.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.White;
            this.label3.Location = new System.Drawing.Point(64, 202);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(174, 115);
            this.label3.TabIndex = 1155;
            this.label3.Text = "There is no BOM Data\r\nfound  for the \r\n\' Phase \' \r\nwith the \r\nselected Revision";
            this.label3.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // toolStrip2
            // 
            this.toolStrip2.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.toolStrip2.AutoSize = false;
            this.toolStrip2.BackColor = System.Drawing.Color.WhiteSmoke;
            this.toolStrip2.Dock = System.Windows.Forms.DockStyle.None;
            this.toolStrip2.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.toolStrip2.GripStyle = System.Windows.Forms.ToolStripGripStyle.Hidden;
            this.toolStrip2.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.toolStrip2.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.toolStripLabel1,
            this.statusfolderloc});
            this.toolStrip2.Location = new System.Drawing.Point(1, 467);
            this.toolStrip2.Name = "toolStrip2";
            this.toolStrip2.RenderMode = System.Windows.Forms.ToolStripRenderMode.System;
            this.toolStrip2.Size = new System.Drawing.Size(300, 22);
            this.toolStrip2.TabIndex = 1156;
            this.toolStrip2.Text = "toolStrip2";
            // 
            // toolStripLabel1
            // 
            this.toolStripLabel1.BackColor = System.Drawing.Color.Silver;
            this.toolStripLabel1.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.toolStripLabel1.ForeColor = System.Drawing.Color.DarkGray;
            this.toolStripLabel1.Name = "toolStripLabel1";
            this.toolStripLabel1.Size = new System.Drawing.Size(0, 19);
            // 
            // statusfolderloc
            // 
            this.statusfolderloc.IsLink = true;
            this.statusfolderloc.Name = "statusfolderloc";
            this.statusfolderloc.Size = new System.Drawing.Size(101, 17);
            this.statusfolderloc.Spring = true;
            this.statusfolderloc.Text = "Open file location";
            this.statusfolderloc.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.statusfolderloc.Visible = false;
            this.statusfolderloc.Click += new System.EventHandler(this.statusfolderloc_Click);
            // 
            // XLReports
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.ClientSize = new System.Drawing.Size(303, 488);
            this.ControlBox = false;
            this.Controls.Add(this.btnHrIdentifier);
            this.Controls.Add(this.toolStrip2);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.lblPhaseRevID);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.lblPhaseID);
            this.Controls.Add(this.btnCreate);
            this.Controls.Add(this.checkBox1);
            this.Controls.Add(this.clbReportTypes);
            this.Controls.Add(this.CheckBox_All);
            this.Controls.Add(this.dataGridView1);
            this.Controls.Add(this.btnCancel);
            this.Controls.Add(this.panel3);
            this.Controls.Add(this.CheckBox_CurrentRev);
            this.Name = "XLReports";
            this.ShadowType = MetroFramework.Forms.MetroFormShadowType.AeroShadow;
            this.ShowInTaskbar = false;
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
            this.Style = MetroFramework.MetroColorStyle.Default;
            this.Load += new System.EventHandler(this.IniEdit_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView1)).EndInit();
            this.panel3.ResumeLayout(false);
            this.panel3.PerformLayout();
            this.toolStrip2.ResumeLayout(false);
            this.toolStrip2.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button btnCancel;
        private System.Windows.Forms.ToolTip toolTipBtn;
        private System.Windows.Forms.CheckBox checkBox1;
        private System.Windows.Forms.CheckedListBox clbReportTypes;
        private System.Windows.Forms.CheckBox CheckBox_All;
        private System.Windows.Forms.DataGridView dataGridView1;
        private System.Windows.Forms.Panel panel3;
        private System.Windows.Forms.Label label1;
        private System.ComponentModel.BackgroundWorker backgroundWorker1;
        private System.ComponentModel.BackgroundWorker backgroundWorker2;
        private System.ComponentModel.BackgroundWorker backgroundWorker3;
        private System.ComponentModel.BackgroundWorker backgroundWorker4;
        private ComponentFactory.Krypton.Toolkit.KryptonButton btnCreate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label lblPhaseID;
        private System.Windows.Forms.Label lblPhaseRevID;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Timer timer1;
        private System.Windows.Forms.CheckBox CheckBox_CurrentRev;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ToolStrip toolStrip2;
        private System.Windows.Forms.ToolStripLabel toolStripLabel1;
        private System.Windows.Forms.ToolStripStatusLabel statusfolderloc;
        private System.Windows.Forms.Button btnHrIdentifier;
    }
}