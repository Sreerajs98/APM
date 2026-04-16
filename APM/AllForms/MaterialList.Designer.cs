namespace APM.AllForms
{
    partial class MaterialList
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
            this.kryptonGroupBox2 = new ComponentFactory.Krypton.Toolkit.KryptonGroupBox();
            this.dgvSelectedPhaseData = new ComponentFactory.Krypton.Toolkit.KryptonDataGridView();
            this.PhaseId = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.PhaseRev = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.JobId = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.statusStrip1 = new System.Windows.Forms.StatusStrip();
            this.statusLabel = new System.Windows.Forms.ToolStripStatusLabel();
            this.statusfolderloc = new System.Windows.Forms.ToolStripStatusLabel();
            this.kryptonGroupBox1 = new ComponentFactory.Krypton.Toolkit.KryptonGroupBox();
            this.dgvPhaseData = new ComponentFactory.Krypton.Toolkit.KryptonDataGridView();
            this.SrchBtn = new ComponentFactory.Krypton.Toolkit.KryptonButton();
            this.tbSearchBox = new System.Windows.Forms.TextBox();
            this.cmsAdd = new System.Windows.Forms.ContextMenuStrip(this.components);
            this.tsmAdd = new System.Windows.Forms.ToolStripMenuItem();
            this.kryptonButton2 = new ComponentFactory.Krypton.Toolkit.KryptonButton();
            this.toolTipBtn = new System.Windows.Forms.ToolTip(this.components);
            this.pictureBox1 = new System.Windows.Forms.PictureBox();
            this.btnErpCheck = new ComponentFactory.Krypton.Toolkit.KryptonButton();
            this.panel1 = new System.Windows.Forms.Panel();
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox2)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox2.Panel)).BeginInit();
            this.kryptonGroupBox2.Panel.SuspendLayout();
            this.kryptonGroupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvSelectedPhaseData)).BeginInit();
            this.statusStrip1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox1.Panel)).BeginInit();
            this.kryptonGroupBox1.Panel.SuspendLayout();
            this.kryptonGroupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvPhaseData)).BeginInit();
            this.cmsAdd.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).BeginInit();
            this.panel1.SuspendLayout();
            this.SuspendLayout();
            // 
            // kryptonGroupBox2
            // 
            this.kryptonGroupBox2.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.kryptonGroupBox2.CaptionOverlap = 0.1D;
            this.kryptonGroupBox2.CaptionStyle = ComponentFactory.Krypton.Toolkit.LabelStyle.BoldControl;
            this.kryptonGroupBox2.GroupBackStyle = ComponentFactory.Krypton.Toolkit.PaletteBackStyle.ControlRibbonAppMenu;
            this.kryptonGroupBox2.GroupBorderStyle = ComponentFactory.Krypton.Toolkit.PaletteBorderStyle.ButtonLowProfile;
            this.kryptonGroupBox2.Location = new System.Drawing.Point(405, 66);
            this.kryptonGroupBox2.Name = "kryptonGroupBox2";
            this.kryptonGroupBox2.PaletteMode = ComponentFactory.Krypton.Toolkit.PaletteMode.Office2010Silver;
            // 
            // kryptonGroupBox2.Panel
            // 
            this.kryptonGroupBox2.Panel.Controls.Add(this.dgvSelectedPhaseData);
            this.kryptonGroupBox2.Size = new System.Drawing.Size(308, 628);
            this.kryptonGroupBox2.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.kryptonGroupBox2.StateCommon.Border.Rounding = 3;
            this.kryptonGroupBox2.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.kryptonGroupBox2.TabIndex = 1128;
            this.kryptonGroupBox2.Values.Heading = "Selected PhaseIds";
            // 
            // dgvSelectedPhaseData
            // 
            this.dgvSelectedPhaseData.AllowUserToAddRows = false;
            this.dgvSelectedPhaseData.ColumnHeadersHeight = 18;
            this.dgvSelectedPhaseData.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.dgvSelectedPhaseData.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.PhaseId,
            this.PhaseRev,
            this.JobId});
            this.dgvSelectedPhaseData.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dgvSelectedPhaseData.Location = new System.Drawing.Point(0, 0);
            this.dgvSelectedPhaseData.Name = "dgvSelectedPhaseData";
            this.dgvSelectedPhaseData.PaletteMode = ComponentFactory.Krypton.Toolkit.PaletteMode.Office2010Silver;
            this.dgvSelectedPhaseData.ReadOnly = true;
            this.dgvSelectedPhaseData.RowHeadersWidth = 30;
            this.dgvSelectedPhaseData.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.dgvSelectedPhaseData.RowTemplate.Height = 24;
            this.dgvSelectedPhaseData.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvSelectedPhaseData.Size = new System.Drawing.Size(304, 607);
            this.dgvSelectedPhaseData.StateCommon.Background.Color1 = System.Drawing.Color.LightSteelBlue;
            this.dgvSelectedPhaseData.StateCommon.Background.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.BottomMiddle;
            this.dgvSelectedPhaseData.StateCommon.BackStyle = ComponentFactory.Krypton.Toolkit.PaletteBackStyle.GridBackgroundList;
            this.dgvSelectedPhaseData.StateCommon.DataCell.Back.Color1 = System.Drawing.Color.Honeydew;
            this.dgvSelectedPhaseData.StateCommon.DataCell.Border.Color1 = System.Drawing.Color.FromArgb(((int)(((byte)(213)))), ((int)(((byte)(227)))), ((int)(((byte)(208)))));
            this.dgvSelectedPhaseData.StateCommon.DataCell.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.dgvSelectedPhaseData.StateCommon.DataCell.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvSelectedPhaseData.StateCommon.HeaderColumn.Back.Color2 = System.Drawing.Color.LightBlue;
            this.dgvSelectedPhaseData.StateCommon.HeaderColumn.Border.Color1 = System.Drawing.Color.Gainsboro;
            this.dgvSelectedPhaseData.StateCommon.HeaderColumn.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.dgvSelectedPhaseData.StateCommon.HeaderColumn.Content.Color1 = System.Drawing.Color.Purple;
            this.dgvSelectedPhaseData.StateCommon.HeaderColumn.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Back.Color1 = System.Drawing.Color.White;
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Back.Color2 = System.Drawing.Color.White;
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Border.Color1 = System.Drawing.Color.Gainsboro;
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left)));
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Content.Color1 = System.Drawing.Color.DarkGray;
            this.dgvSelectedPhaseData.StateCommon.HeaderRow.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvSelectedPhaseData.StateSelected.DataCell.Back.Color1 = System.Drawing.Color.PapayaWhip;
            this.dgvSelectedPhaseData.StateSelected.DataCell.Content.Color1 = System.Drawing.Color.Black;
            this.dgvSelectedPhaseData.StateSelected.HeaderRow.Back.Color1 = System.Drawing.Color.Khaki;
            this.dgvSelectedPhaseData.TabIndex = 1124;
            this.dgvSelectedPhaseData.RowPostPaint += new System.Windows.Forms.DataGridViewRowPostPaintEventHandler(this.dgvSelectedPhaseData_RowPostPaint);
            this.dgvSelectedPhaseData.UserDeletingRow += new System.Windows.Forms.DataGridViewRowCancelEventHandler(this.dgvSelectedPhaseData_UserDeletingRow);
            // 
            // PhaseId
            // 
            this.PhaseId.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
            this.PhaseId.FillWeight = 120F;
            this.PhaseId.HeaderText = "PhaseId";
            this.PhaseId.Name = "PhaseId";
            this.PhaseId.ReadOnly = true;
            // 
            // PhaseRev
            // 
            this.PhaseRev.FillWeight = 50F;
            this.PhaseRev.HeaderText = "Rev";
            this.PhaseRev.Name = "PhaseRev";
            this.PhaseRev.ReadOnly = true;
            this.PhaseRev.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.PhaseRev.Width = 50;
            // 
            // JobId
            // 
            this.JobId.HeaderText = "JobId";
            this.JobId.Name = "JobId";
            this.JobId.ReadOnly = true;
            this.JobId.Visible = false;
            // 
            // statusStrip1
            // 
            this.statusStrip1.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.statusStrip1.AutoSize = false;
            this.statusStrip1.BackColor = System.Drawing.Color.LightSteelBlue;
            this.statusStrip1.Dock = System.Windows.Forms.DockStyle.None;
            this.statusStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.statusLabel,
            this.statusfolderloc});
            this.statusStrip1.Location = new System.Drawing.Point(0, 692);
            this.statusStrip1.Name = "statusStrip1";
            this.statusStrip1.Size = new System.Drawing.Size(1200, 22);
            this.statusStrip1.SizingGrip = false;
            this.statusStrip1.TabIndex = 1129;
            this.statusStrip1.Text = "statusStrip1";
            // 
            // statusLabel
            // 
            this.statusLabel.Name = "statusLabel";
            this.statusLabel.Size = new System.Drawing.Size(39, 17);
            this.statusLabel.Text = "Status";
            // 
            // statusfolderloc
            // 
            this.statusfolderloc.IsLink = true;
            this.statusfolderloc.Name = "statusfolderloc";
            this.statusfolderloc.Size = new System.Drawing.Size(1146, 17);
            this.statusfolderloc.Spring = true;
            this.statusfolderloc.Text = "Open file location";
            this.statusfolderloc.Visible = false;
            this.statusfolderloc.Click += new System.EventHandler(this.statusfolderloc_Click);
            // 
            // kryptonGroupBox1
            // 
            this.kryptonGroupBox1.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.kryptonGroupBox1.CaptionOverlap = 0.1D;
            this.kryptonGroupBox1.CaptionStyle = ComponentFactory.Krypton.Toolkit.LabelStyle.BoldControl;
            this.kryptonGroupBox1.GroupBackStyle = ComponentFactory.Krypton.Toolkit.PaletteBackStyle.ButtonNavigatorMini;
            this.kryptonGroupBox1.GroupBorderStyle = ComponentFactory.Krypton.Toolkit.PaletteBorderStyle.ButtonLowProfile;
            this.kryptonGroupBox1.Location = new System.Drawing.Point(8, 31);
            this.kryptonGroupBox1.Name = "kryptonGroupBox1";
            this.kryptonGroupBox1.PaletteMode = ComponentFactory.Krypton.Toolkit.PaletteMode.Office2010Silver;
            // 
            // kryptonGroupBox1.Panel
            // 
            this.kryptonGroupBox1.Panel.Controls.Add(this.dgvPhaseData);
            this.kryptonGroupBox1.Size = new System.Drawing.Size(269, 592);
            this.kryptonGroupBox1.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.kryptonGroupBox1.StateCommon.Border.Rounding = 3;
            this.kryptonGroupBox1.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.kryptonGroupBox1.TabIndex = 1149;
            this.kryptonGroupBox1.Values.Heading = "Engineering Released Phase Ids:";
            // 
            // dgvPhaseData
            // 
            this.dgvPhaseData.AllowUserToAddRows = false;
            this.dgvPhaseData.AllowUserToDeleteRows = false;
            this.dgvPhaseData.ColumnHeadersHeight = 18;
            this.dgvPhaseData.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.dgvPhaseData.Dock = System.Windows.Forms.DockStyle.Fill;
            this.dgvPhaseData.Location = new System.Drawing.Point(0, 0);
            this.dgvPhaseData.Name = "dgvPhaseData";
            this.dgvPhaseData.PaletteMode = ComponentFactory.Krypton.Toolkit.PaletteMode.Office2010Silver;
            this.dgvPhaseData.ReadOnly = true;
            this.dgvPhaseData.RowHeadersWidth = 30;
            this.dgvPhaseData.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.dgvPhaseData.RowTemplate.Height = 24;
            this.dgvPhaseData.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvPhaseData.Size = new System.Drawing.Size(265, 571);
            this.dgvPhaseData.StateCommon.Background.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.BottomMiddle;
            this.dgvPhaseData.StateCommon.BackStyle = ComponentFactory.Krypton.Toolkit.PaletteBackStyle.GridBackgroundList;
            this.dgvPhaseData.StateCommon.DataCell.Back.Color1 = System.Drawing.Color.Honeydew;
            this.dgvPhaseData.StateCommon.DataCell.Border.Color1 = System.Drawing.Color.Beige;
            this.dgvPhaseData.StateCommon.DataCell.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.dgvPhaseData.StateCommon.DataCell.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F);
            this.dgvPhaseData.StateCommon.HeaderColumn.Back.Color2 = System.Drawing.Color.LightBlue;
            this.dgvPhaseData.StateCommon.HeaderColumn.Border.Color1 = System.Drawing.Color.Gainsboro;
            this.dgvPhaseData.StateCommon.HeaderColumn.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.dgvPhaseData.StateCommon.HeaderColumn.Content.Color1 = System.Drawing.Color.Purple;
            this.dgvPhaseData.StateCommon.HeaderColumn.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvPhaseData.StateCommon.HeaderRow.Back.Color1 = System.Drawing.Color.White;
            this.dgvPhaseData.StateCommon.HeaderRow.Back.Color2 = System.Drawing.Color.White;
            this.dgvPhaseData.StateCommon.HeaderRow.Border.Color1 = System.Drawing.Color.Gainsboro;
            this.dgvPhaseData.StateCommon.HeaderRow.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left)));
            this.dgvPhaseData.StateCommon.HeaderRow.Content.Color1 = System.Drawing.Color.DarkGray;
            this.dgvPhaseData.StateCommon.HeaderRow.Content.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dgvPhaseData.StateSelected.DataCell.Back.Color1 = System.Drawing.Color.PapayaWhip;
            this.dgvPhaseData.StateSelected.HeaderRow.Back.Color1 = System.Drawing.Color.Khaki;
            this.dgvPhaseData.TabIndex = 1123;
            this.dgvPhaseData.CellMouseDoubleClick += new System.Windows.Forms.DataGridViewCellMouseEventHandler(this.dgvPhaseData_CellMouseDoubleClick);
            this.dgvPhaseData.RowPostPaint += new System.Windows.Forms.DataGridViewRowPostPaintEventHandler(this.dgvPhaseData_RowPostPaint);
            this.dgvPhaseData.MouseDown += new System.Windows.Forms.MouseEventHandler(this.dgvPhaseData_MouseDown);
            // 
            // SrchBtn
            // 
            this.SrchBtn.Location = new System.Drawing.Point(238, 5);
            this.SrchBtn.Name = "SrchBtn";
            this.SrchBtn.Size = new System.Drawing.Size(38, 22);
            this.SrchBtn.StateCommon.Back.Color1 = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(255)))), ((int)(((byte)(255)))));
            this.SrchBtn.StateCommon.Back.Image = global::APM.Properties.Resources.search001;
            this.SrchBtn.StateCommon.Back.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.CenterMiddle;
            this.SrchBtn.StateCommon.Border.ColorStyle = ComponentFactory.Krypton.Toolkit.PaletteColorStyle.SolidAllLine;
            this.SrchBtn.StateCommon.Border.Draw = ComponentFactory.Krypton.Toolkit.InheritBool.True;
            this.SrchBtn.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)((((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Left) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.SrchBtn.StateCommon.Border.Rounding = 5;
            this.SrchBtn.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium", 12F);
            this.SrchBtn.TabIndex = 1151;
            this.SrchBtn.Values.Text = "";
            this.SrchBtn.Click += new System.EventHandler(this.SrchBtn_Click);
            // 
            // tbSearchBox
            // 
            this.tbSearchBox.BackColor = System.Drawing.Color.LightYellow;
            this.tbSearchBox.Font = new System.Drawing.Font("Franklin Gothic Medium", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tbSearchBox.Location = new System.Drawing.Point(8, 5);
            this.tbSearchBox.Name = "tbSearchBox";
            this.tbSearchBox.Size = new System.Drawing.Size(224, 22);
            this.tbSearchBox.TabIndex = 1152;
            this.tbSearchBox.TextChanged += new System.EventHandler(this.tbSearchBox_TextChanged);
            // 
            // cmsAdd
            // 
            this.cmsAdd.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.cmsAdd.ImageScalingSize = new System.Drawing.Size(20, 20);
            this.cmsAdd.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.tsmAdd});
            this.cmsAdd.Name = "cmsTool";
            this.cmsAdd.Size = new System.Drawing.Size(98, 30);
            // 
            // tsmAdd
            // 
            this.tsmAdd.Font = new System.Drawing.Font("Franklin Gothic Medium Cond", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.tsmAdd.ForeColor = System.Drawing.Color.DarkSlateGray;
            this.tsmAdd.Image = global::APM.Properties.Resources.right;
            this.tsmAdd.Name = "tsmAdd";
            this.tsmAdd.Size = new System.Drawing.Size(97, 26);
            this.tsmAdd.Text = "Add";
            this.tsmAdd.ToolTipText = "PPD Release";
            this.tsmAdd.Click += new System.EventHandler(this.tsmAdd_Click);
            // 
            // kryptonButton2
            // 
            this.kryptonButton2.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.kryptonButton2.Location = new System.Drawing.Point(282, 599);
            this.kryptonButton2.Name = "kryptonButton2";
            this.kryptonButton2.Size = new System.Drawing.Size(76, 88);
            this.kryptonButton2.StateCommon.Back.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.CenterMiddle;
            this.kryptonButton2.StateCommon.Border.Color1 = System.Drawing.Color.Silver;
            this.kryptonButton2.StateCommon.Border.Color2 = System.Drawing.Color.DimGray;
            this.kryptonButton2.StateCommon.Border.ColorAngle = 10F;
            this.kryptonButton2.StateCommon.Border.ColorStyle = ComponentFactory.Krypton.Toolkit.PaletteColorStyle.SolidAllLine;
            this.kryptonButton2.StateCommon.Border.Draw = ComponentFactory.Krypton.Toolkit.InheritBool.True;
            this.kryptonButton2.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.kryptonButton2.StateCommon.Border.Rounding = 10;
            this.kryptonButton2.StateCommon.Border.Width = 4;
            this.kryptonButton2.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium", 12F);
            this.kryptonButton2.TabIndex = 1155;
            this.toolTipBtn.SetToolTip(this.kryptonButton2, "ADD");
            this.kryptonButton2.Values.Image = global::APM.Properties.Resources.right;
            this.kryptonButton2.Values.Text = "";
            this.kryptonButton2.Click += new System.EventHandler(this.kryptonButton2_Click);
            // 
            // toolTipBtn
            // 
            this.toolTipBtn.AutomaticDelay = 200;
            this.toolTipBtn.AutoPopDelay = 750;
            this.toolTipBtn.InitialDelay = 200;
            this.toolTipBtn.ReshowDelay = 40;
            // 
            // pictureBox1
            // 
            this.pictureBox1.BackColor = System.Drawing.Color.Transparent;
            this.pictureBox1.BackgroundImage = global::APM.Properties.Resources.MatList;
            this.pictureBox1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Zoom;
            this.pictureBox1.Location = new System.Drawing.Point(5, 21);
            this.pictureBox1.Margin = new System.Windows.Forms.Padding(2, 3, 2, 3);
            this.pictureBox1.Name = "pictureBox1";
            this.pictureBox1.Size = new System.Drawing.Size(30, 32);
            this.pictureBox1.TabIndex = 1158;
            this.pictureBox1.TabStop = false;
            this.toolTipBtn.SetToolTip(this.pictureBox1, "Acero Engineering Module\r\nApplication Initial Release Date : 03-July-2024");
            // 
            // btnErpCheck
            // 
            this.btnErpCheck.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.btnErpCheck.Location = new System.Drawing.Point(713, 599);
            this.btnErpCheck.Name = "btnErpCheck";
            this.btnErpCheck.Size = new System.Drawing.Size(140, 88);
            this.btnErpCheck.StateCommon.Back.ImageStyle = ComponentFactory.Krypton.Toolkit.PaletteImageStyle.CenterLeft;
            this.btnErpCheck.StateCommon.Border.Color1 = System.Drawing.Color.Silver;
            this.btnErpCheck.StateCommon.Border.Color2 = System.Drawing.Color.Gold;
            this.btnErpCheck.StateCommon.Border.ColorAngle = 10F;
            this.btnErpCheck.StateCommon.Border.ColorStyle = ComponentFactory.Krypton.Toolkit.PaletteColorStyle.SolidAllLine;
            this.btnErpCheck.StateCommon.Border.Draw = ComponentFactory.Krypton.Toolkit.InheritBool.True;
            this.btnErpCheck.StateCommon.Border.DrawBorders = ((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders)(((ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Top | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Bottom) 
            | ComponentFactory.Krypton.Toolkit.PaletteDrawBorders.Right)));
            this.btnErpCheck.StateCommon.Border.Rounding = 10;
            this.btnErpCheck.StateCommon.Border.Width = 4;
            this.btnErpCheck.StateCommon.Content.ShortText.Font = new System.Drawing.Font("Franklin Gothic Medium", 12F);
            this.btnErpCheck.TabIndex = 1156;
            this.toolTipBtn.SetToolTip(this.btnErpCheck, "Verify ERP Codes, to generate Material list");
            this.btnErpCheck.Values.Image = global::APM.Properties.Resources._ok;
            this.btnErpCheck.Values.Text = "Verify\r\nERP Codes";
            this.btnErpCheck.Click += new System.EventHandler(this.btnErpCheck_Click);
            // 
            // panel1
            // 
            this.panel1.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left)));
            this.panel1.BackColor = System.Drawing.Color.LightSteelBlue;
            this.panel1.Controls.Add(this.tbSearchBox);
            this.panel1.Controls.Add(this.kryptonGroupBox1);
            this.panel1.Controls.Add(this.SrchBtn);
            this.panel1.Location = new System.Drawing.Point(0, 66);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(282, 626);
            this.panel1.TabIndex = 1157;
            // 
            // MaterialList
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1200, 716);
            this.Controls.Add(this.btnErpCheck);
            this.Controls.Add(this.kryptonButton2);
            this.Controls.Add(this.pictureBox1);
            this.Controls.Add(this.panel1);
            this.Controls.Add(this.statusStrip1);
            this.Controls.Add(this.kryptonGroupBox2);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "MaterialList";
            this.ShadowType = MetroFramework.Forms.MetroFormShadowType.AeroShadow;
            this.SizeGripStyle = System.Windows.Forms.SizeGripStyle.Hide;
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Style = MetroFramework.MetroColorStyle.Red;
            this.Text = "  Material List";
            this.Load += new System.EventHandler(this.MaterialList_Load);
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox2.Panel)).EndInit();
            this.kryptonGroupBox2.Panel.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox2)).EndInit();
            this.kryptonGroupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvSelectedPhaseData)).EndInit();
            this.statusStrip1.ResumeLayout(false);
            this.statusStrip1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox1.Panel)).EndInit();
            this.kryptonGroupBox1.Panel.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.kryptonGroupBox1)).EndInit();
            this.kryptonGroupBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.dgvPhaseData)).EndInit();
            this.cmsAdd.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox1)).EndInit();
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private ComponentFactory.Krypton.Toolkit.KryptonGroupBox kryptonGroupBox2;
        private System.Windows.Forms.StatusStrip statusStrip1;
        private System.Windows.Forms.ToolStripStatusLabel statusLabel;
        private System.Windows.Forms.ToolStripStatusLabel statusfolderloc;
        private ComponentFactory.Krypton.Toolkit.KryptonGroupBox kryptonGroupBox1;
        private ComponentFactory.Krypton.Toolkit.KryptonButton SrchBtn;
        private ComponentFactory.Krypton.Toolkit.KryptonDataGridView dgvSelectedPhaseData;
        private ComponentFactory.Krypton.Toolkit.KryptonDataGridView dgvPhaseData;
        private System.Windows.Forms.TextBox tbSearchBox;
        private System.Windows.Forms.ContextMenuStrip cmsAdd;
        private System.Windows.Forms.ToolStripMenuItem tsmAdd;
        private System.Windows.Forms.DataGridViewTextBoxColumn PhaseId;
        private System.Windows.Forms.DataGridViewTextBoxColumn PhaseRev;
        private System.Windows.Forms.DataGridViewTextBoxColumn JobId;
        private ComponentFactory.Krypton.Toolkit.KryptonButton kryptonButton2;
        private System.Windows.Forms.ToolTip toolTipBtn;
        private ComponentFactory.Krypton.Toolkit.KryptonButton btnErpCheck;
        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.PictureBox pictureBox1;
    }
}