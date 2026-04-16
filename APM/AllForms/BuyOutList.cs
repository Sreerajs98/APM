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
    public partial class BuyOutList : Form
    {
        public bool IsVerified = false;

        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;
        public string MainPhaseRevId = string.Empty;

        public static event PrmDelegates.ePrmCustomHandler BOPassStringArray;

        public BuyOutList()
        {
            InitializeComponent();
        }

        private void ShowTheTableData_Load(object sender, EventArgs e)
        {
           
        }

        public void AfterLoading()
        {
            Cart.AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(ThePhaseId, int.Parse(ThePhaseRev));

            dgvBuyOutTableData.DataSource = Cart.AllBuyoutData;
            //dgvBuyOutTableData.Columns["BOPOS"].DefaultCellStyle.BackColor = Color.FromArgb(240, 220, 220);
            //dgvBuyOutTableData.Columns["BOREVNO"].DefaultCellStyle.BackColor = Color.FromArgb(243, 200, 200);

            dgvBuyOutTableData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvBuyOutTableData.Columns)
            {
                if (dc.Name == "BOPOS")
                {
                    dc.Width = 120;
                    dc.HeaderText = "BO. Pos";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOREVNO")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Rev.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOQTY")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Qty.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "BODESCRIPTION")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Description";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOITEMCODE")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "ItemCode";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOTOTALWT")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Tot.Wt";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOSTATUS")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }


            string sumQt = Cart.AllBuyoutData.Compute("Sum(BOQTY)", "").ToString();
            string sumWt = Cart.AllBuyoutData.Compute("Sum(BOTOTALWT)", "").ToString();
            lblPhaseQt.Text = sumQt;
            lblPhaseWt.Text = sumWt;
        }

        private void dgvBuyOutTableData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            if (int.Parse(ThePhaseRev) > 0 && dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOREVNO"].Value.ToString().Trim() == ThePhaseRev)
            {
                dgvBuyOutTableData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.Beige;

                if (dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Value.ToString() == "NEW")
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Blue;
                else if (dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Value.ToString() == "MODIFIED")
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Green;
                else
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Red;
            }

            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvBuyOutTableData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvBuyOutTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvBuyOutTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvBuyOutTableData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }

    }
}
