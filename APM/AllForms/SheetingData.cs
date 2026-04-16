using AppCode;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM
{
    public partial class SheetingData : Form
    {
        public bool IsVerified = false;
        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;
        public string MainPhaseRevId = string.Empty;

        public static event PrmDelegates.ePrmCustomHandler ShtPassStringArray;

        public SheetingData()
        {
            InitializeComponent();
        }

        private void ShowTheTableData_Load(object sender, EventArgs e)
        {

        }

        public void AfterLoading()
        {
            Cart.AllPanelCodeData = DBClasses.DBReader.GetFullPanelCodeData(ThePhaseId, int.Parse(ThePhaseRev));
            Cart.AllDeckingPanelData = DBClasses.DBReader.GetFullDeckingData(ThePhaseId, int.Parse(ThePhaseRev));

            dgvSheetingCodes.DataSource = Cart.AllPanelCodeData;
            dgvSheetingCodes.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
            PanelCodeTableFormating();
            dgvSheetingCodes.Select();

            dgvDeskingPanelData.DataSource = Cart.AllDeckingPanelData;
            AssmTableFormating();


            //dgvSheetingTableData.Columns[1].DefaultCellStyle.BackColor = Color.FromArgb(255, 224, 192);
            //dgvSheetingTableData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
        }

        private void dgvSheetingTableData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvSheetingCodes.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvSheetingTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvSheetingTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.Black;
            e.Graphics.DrawString(strRowNumber, dgvSheetingCodes.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }
 
        private void PanelCodeTableFormating()
        {
            dgvSheetingCodes.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvSheetingCodes.Columns)
            {
                if (dc.Name == "panelmark")
                {
                    dc.Width = 60;
                    dc.HeaderText = "Panel Mark";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "paneltype")
                {
                    dc.Width = 40;
                    dc.HeaderText = "Panel Type";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.Visible = true;
                }
                else if (dc.Name == "unitweight")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Weight";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

        }

        private void AssmTableFormating()
        {
            dgvDeskingPanelData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvDeskingPanelData.Columns)
            {
                if (dc.Name == "ASSMPOS")
                {
                    dc.Width = 120;
                    dc.HeaderText = "Assm. Pos";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMREVNO")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Rev.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMQTY")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Qty.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMNAME")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Name";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMTOTWEIGHT")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Tot.Wt";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMSTATUS")
                {
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

        }

        private void dgvSheetingCodes_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            ShowSelectedSheetingData();
        }

        private void ShowSelectedSheetingData()
        {
            try
            {

                if (dgvSheetingCodes.SelectedRows.Count > 0)
                {
                    string ValPanelType = dgvSheetingCodes.SelectedRows[0].Cells["paneltype"].Value.ToString();

                    if (ValPanelType == "SANDWICH")
                    {
                        intBox.Visible = true;
                        puBox.Visible = true;

                        FillExtData();
                        FillIntData();
                        FillPUData();
                    }
                    else
                    {
                        intBox.Visible = false;
                        puBox.Visible = false;

                        FillExtData();
                    }                  

                }

            }
            catch (Exception exp)
            {
                MessageBox.Show("Error in ShowSelectedAssemblyRelatedPartData " + exp.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void FillExtData()
        {
            string Valextgrade = dgvSheetingCodes.SelectedRows[0].Cells["extgrade"].Value.ToString();
            string Valextmattype = dgvSheetingCodes.SelectedRows[0].Cells["extmattype"].Value.ToString();
            string Valextmatfinish = dgvSheetingCodes.SelectedRows[0].Cells["extmatfinish"].Value.ToString();
            string ValextTopColor = dgvSheetingCodes.SelectedRows[0].Cells["exttopcolor"].Value.ToString();
            string ValextBotColor = dgvSheetingCodes.SelectedRows[0].Cells["extbottcolor"].Value.ToString(); //extbottcolor
            string Valextprofile = dgvSheetingCodes.SelectedRows[0].Cells["extprofile"].Value.ToString();
            string Valextthk = dgvSheetingCodes.SelectedRows[0].Cells["extthk"].Value.ToString();
            string Valextwidth = Math.Round(decimal.Parse(dgvSheetingCodes.SelectedRows[0].Cells["extwidth"].Value.ToString()), 0).ToString();
            string Valextweight = dgvSheetingCodes.SelectedRows[0].Cells["extweight"].Value.ToString();

            extMaterial.Items.Clear();
            extMaterial.Items.Add(Valextmattype);
            extMaterial.Text = Valextmattype;

            extGrade.Items.Clear();
            extGrade.Items.Add(Valextgrade);
            extGrade.Text = Valextgrade;

            extProfile.Items.Clear();
            extProfile.Items.Add(Valextprofile);
            extProfile.Text = Valextprofile;

            extColorTop.Items.Clear();

            if (ValextTopColor != "")
            {
                extSplColorTop.Visible = false;
                extColorTop.Items.Add(ValextTopColor);
                extColorTop.Text = ValextTopColor;

                if (ValextBotColor != "")
                {
                    extSplColorBottom.Visible = false;
                    extColorBottom.Items.Clear();
                    extColorBottom.Items.Add(ValextBotColor);
                }
            }

            extFinish.Items.Clear();
            extFinish.Items.Add(Valextmatfinish);
            extFinish.Text = Valextmatfinish;


            extCoilWidth.Text = Valextwidth + "mm";

            extThk.Items.Clear();
            extThk.Items.Add(Valextthk);
            extThk.Text = Valextthk;

            extUnitWt.Text = Valextweight + " kg/m";
        }

        private void FillIntData()
        {
            string Valextgrade = dgvSheetingCodes.SelectedRows[0].Cells["intgrade"].Value.ToString();
            string Valextmattype = dgvSheetingCodes.SelectedRows[0].Cells["intmattype"].Value.ToString();
            string Valextmatfinish = dgvSheetingCodes.SelectedRows[0].Cells["intmatfinish"].Value.ToString();
            string ValextTopColor = dgvSheetingCodes.SelectedRows[0].Cells["inttopcolor"].Value.ToString();
            //string ValextBotColor = dgvSheetingCodes.SelectedRows[0].Cells["intbotcolor"].Value.ToString();
            string Valextprofile = dgvSheetingCodes.SelectedRows[0].Cells["intprofile"].Value.ToString();
            string Valextthk = dgvSheetingCodes.SelectedRows[0].Cells["intthk"].Value.ToString();
            string Valextwidth = Math.Round(decimal.Parse(dgvSheetingCodes.SelectedRows[0].Cells["intwidth"].Value.ToString()), 0).ToString();
            string Valextweight = dgvSheetingCodes.SelectedRows[0].Cells["intweight"].Value.ToString();

            intMaterial.Items.Clear();
            intMaterial.Items.Add(Valextmattype);
            intMaterial.Text = Valextmattype;

            intGrade.Items.Clear();
            intGrade.Items.Add(Valextgrade);
            intGrade.Text = Valextgrade;

            intProfile.Items.Clear();
            intProfile.Items.Add(Valextprofile);
            intProfile.Text = Valextprofile;

            intTopColor.Items.Clear();

            if (ValextTopColor != "")
            {
                intSplColor.Visible = false;
                intTopColor.Items.Add(ValextTopColor);
                intTopColor.Text = ValextTopColor;
            }

            intFinish.Items.Clear();
            intFinish.Items.Add(Valextmatfinish);
            intFinish.Text = Valextmatfinish;


            intCoilWidth.Text = Valextwidth + "mm";

            intThk.Items.Clear();
            intThk.Items.Add(Valextthk);
            intThk.Text = Valextthk;

            intUnitWt.Text = Valextweight + " kg/m";
        }

        private void FillPUData()
        {
            string ValPuThk = dgvSheetingCodes.SelectedRows[0].Cells["puthick"].Value.ToString();
            string ValPuDen = dgvSheetingCodes.SelectedRows[0].Cells["pudensity"].Value.ToString();
            string ValPuType = dgvSheetingCodes.SelectedRows[0].Cells["putype"].Value.ToString();
            string ValUnitWt = dgvSheetingCodes.SelectedRows[0].Cells["puweight"].Value.ToString();

            PUDensity.Items.Clear();
            PUDensity.Items.Add(ValPuDen);
            PUDensity.Text = ValPuDen;

            PUThk.Items.Clear();
            PUThk.Items.Add(ValPuThk);
            PUThk.Text = ValPuThk;

            PUType.Items.Clear();
            PUType.Items.Add(ValPuType);
            PUType.Text = ValPuType;

            PUUnitWt.Text = ValUnitWt + " kg/m";
        }

        private void dgvSheetingCodes_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvSheetingCodes.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvSheetingCodes.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void dgvDeskingPanelData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvDeskingPanelData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvDeskingPanelData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }
    }
}
