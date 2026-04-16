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
    public partial class TouchUp : Form
    {
        public static event PrmDelegates.ePrmCustomHandler TUPassStringArray;
        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;
        public string MainPhaseRevId = string.Empty;

        public TouchUp()
        {
            InitializeComponent();
        }

        private void TouchUp_Load(object sender, EventArgs e)
        {

        }

        public void AfterLoading()
        {
            Cart.AllTUPaintData = DBClasses.DBReader.GetFullTUPaintData(ThePhaseId, int.Parse(ThePhaseRev));

            dgvTU.DataSource = AppCode.Cart.AllTUPaintData;
            dgvTU.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
            PaintTableFormating();

        }
        private void PaintTableFormating()
        {
            dgvTU.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvTU.Columns)
            {                                          
                if (dc.Name == "TUCODE")
                {
                    dc.Width = 60;
                    dc.HeaderText = "TUCODE";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "TUDESCRIPTION")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Description";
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
                else if (dc.Name == "TUQTY")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Qty";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ISCAN")
                {
                    dc.Width = 40;
                    dc.HeaderText = "IsCAN";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "TUUNITWT")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Unit Wt.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "TUTOTWT")
                {
                    dc.Width = 80;
                    dc.HeaderText = "Tot.WT.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "STATUS")
                {
                    dc.Width = 80;
                    dc.HeaderText = "STATUS";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

        }

    }
}
