using AppCode;
using DBClasses;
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
    public partial class PaintFinish : Form
    {
        public static event PrmDelegates.ePrmCustomHandler PFPassStringArray;
        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;
        public string MainPhaseRevId = string.Empty;


        public PaintFinish()
        {
            InitializeComponent();
        }

        private void PaintFinish_Load(object sender, EventArgs e)
        {

        }

        public void AfterLoading()
        {
            cmbPriSurfTreat.Text = "";
            cmbSecSurfTreat.Text = "";

            Cart.AllPaintFinishData = DBClasses.DBReader.GetFullPaintData(ThePhaseId, int.Parse(ThePhaseRev));
            Cart.AllPaintFinishDataSec = DBClasses.DBReader.GetFullPaintData_Sec(ThePhaseId, int.Parse(ThePhaseRev));
            Cart.AllSurfaceTreatData_Pri = DBClasses.DBReader.GetFullSurfaceTreatment_Primary(ThePhaseId, int.Parse(ThePhaseRev));
            Cart.AllSurfaceTreatData_Sec = DBClasses.DBReader.GetFullSurfaceTreatment_Second(ThePhaseId, int.Parse(ThePhaseRev));


            if (AppCode.Cart.AllPaintFinishData.Rows.Count > 0)
            {
                DataView dataView = new DataView(AppCode.Cart.AllPaintFinishData);
                DataTable DisplayTable = dataView.ToTable(false, "PFCODE", "PHASEREVISION", "COAT", "DESCRIPTION", "MFR", "COLOR", "REMARKS", "STATUS");
                dgvPF.DataSource = DisplayTable;
                dgvPF.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
                PaintTableFormating();

                string Surf1 = AppCode.Cart.AllSurfaceTreatData_Pri.Rows[0]["SURFACETREATMENTTYPE"].ToString();
                cmbPriSurfTreat.Text = Surf1;
                cmbPriSurfTreat.Enabled = false;
            }

            if (AppCode.Cart.AllPaintFinishDataSec.Rows.Count > 0)
            {
                DataView dataView = new DataView(AppCode.Cart.AllPaintFinishDataSec);
                DataTable DisplayTable = dataView.ToTable(false, "PFCODE", "PHASEREVISION", "COAT", "DESCRIPTION", "MFR", "COLOR", "REMARKS", "STATUS");
                dgvGF.DataSource = DisplayTable;
                dgvGF.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
                PaintTableFormatingSec();

                string Surf2 = AppCode.Cart.AllSurfaceTreatData_Sec.Rows[0]["SURFACETREATMENTTYPE"].ToString();
                cmbSecSurfTreat.Text = Surf2;
                cmbSecSurfTreat.Enabled = false;
            }
        }

        private void dgvPF_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //                           [PHASEID]
            //                          ,[PHASEREVISION]
            //                          ,[PFCODE]
            //                          ,[COAT]
            //                          ,[DFT]
            //                          ,[DESCRIPTION]
            //                          ,CASE WHEN[MFR] IS NULL THEN '' ELSE[MFR] END as [MFR]
            //                          ,CASE WHEN[COLOR] IS NULL THEN '' ELSE[COLOR] END as [COLOR]
            //                          ,CASE WHEN[REMARKS] IS NULL THEN '' ELSE[REMARKS] END as [REMARKS]
            //                          ,[STATUS]
        }

        private void PaintTableFormating()
        {
            dgvPF.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvPF.Columns)
            {
                if (dc.Name == "PFCODE")
                {
                    dc.Width = 60;
                    dc.HeaderText = "PFCODE";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "PHASEREVISION")
                {
                    dc.Width = 40;
                    dc.HeaderText = "Rev";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "COAT")
                {
                    dc.Width = 40;
                    dc.HeaderText = "COAT";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "DFT")
                {
                    dc.Width = 40;
                    dc.HeaderText = "DFT";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "DESCRIPTION")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Description";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "MFR")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Make";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "COLOR")
                {
                    dc.HeaderText = "Color";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "REMARKS")
                {
                    dc.HeaderText = "Remarks";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "STATUS")
                {
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

        }
        private void PaintTableFormatingSec()
        {
            dgvGF.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvGF.Columns)
            {
                if (dc.Name == "PFCODE")
                {
                    dc.Width = 60;
                    dc.HeaderText = "PFCODE";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "PHASEREVISION")
                {
                    dc.Width = 40;
                    dc.HeaderText = "Rev";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "COAT")
                {
                    dc.Width = 40;
                    dc.HeaderText = "COAT";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "DFT")
                {
                    dc.Width = 40;
                    dc.HeaderText = "DFT";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "DESCRIPTION")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Description";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "MFR")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Make";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "COLOR")
                {
                    dc.HeaderText = "Color";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "REMARKS")
                {
                    dc.HeaderText = "Remarks";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "STATUS")
                {
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

        }

        private void dgvPF_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPF.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPF.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void dgvGF_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvGF.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvGF.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }
    }
}
