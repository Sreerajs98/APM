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

namespace APM.AllForms
{
    public partial class SearchTool :  MetroFramework.Forms.MetroForm
    {
        public bool IsSearchValid = false;

        public SearchTool()
        {
            InitializeComponent();
        }

        private void SearchTool_Load(object sender, EventArgs e)
        {
            tbDesc.Text = AppCode.Cart.SrcDescription;
            tbPref.Text = AppCode.Cart.SrcPrefix;
            tbProf.Text = AppCode.Cart.SrcProfile;
            tbMat.Text = AppCode.Cart.SrcMaterial;
            tbFin.Text = AppCode.Cart.SrcFinish;
            tbColor.Text = AppCode.Cart.SrcColor;
        }

        private void btnSearch_Click(object sender, EventArgs e)
        {
            FilterNow();
        }

        private void FilterNow()
        {
            AppCode.Cart.SrcDescription = tbDesc.Text;
            AppCode.Cart.SrcPrefix = tbPref.Text;
            AppCode.Cart.SrcProfile = tbProf.Text;
            AppCode.Cart.SrcMaterial = tbMat.Text;
            AppCode.Cart.SrcFinish = tbFin.Text;
            AppCode.Cart.SrcColor = tbColor.Text;

            DataTable PIMPhaseData = DBClasses.DBReader.GetAdvanceJobFilterPhaseData();

            DataView dv = new DataView(PIMPhaseData);
            dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, PHASEREVISION DESC";
            dgvPhaseData.DataSource = dv.ToTable();


            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                if (col.Name.ToUpper() == "PHASEID")
                {
                    col.DefaultCellStyle.BackColor = Color.Ivory;
                    col.HeaderText = "PhaseID";
                    col.Width = 125;
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                }

                else if (col.Name.ToUpper() == "PHASEREVISION")
                {
                    col.DefaultCellStyle.BackColor = Color.Ivory;
                    col.HeaderText = "Rev";
                    col.Width = 25;
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                }
                else if (col.Name.ToUpper() == "TABLENAME")
                {
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    //col.DefaultCellStyle.BackColor = Color.Ivory;
                    col.HeaderText = "Table Name";
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                }
                else
                {
                    col.Visible = false;
                }
                continue;
            }
        }

        private void SearchTool_FormClosed(object sender, FormClosedEventArgs e)
        {
            //
        }

        private void btnClear_Click(object sender, EventArgs e)
        {
            tbDesc.Text = "";
            tbPref.Text = "";
            tbProf.Text = "";
            tbMat.Text = "";
            tbFin.Text = "";
            tbColor.Text = "";

            dgvPhaseData.DataSource = null;
        }

        private void dgvPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {

            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void tbDesc_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                FilterNow();
            }
        }
    }
}
