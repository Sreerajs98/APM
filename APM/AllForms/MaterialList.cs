using AppCode;
using MyExcelClass;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using Timer = System.Windows.Forms.Timer;

namespace APM.AllForms
{
    public partial class MaterialList : MetroFramework.Forms.MetroForm
    {
        DataTable ThePhasaeIDs = new DataTable ();
        DataTable TheSelectedPhasaeIDs = new DataTable();


        string FileLocationPath = string.Empty;
        bool IsDataLoading = false;

        public MaterialList(Size NewSize, string TheDBInstance)
        {
            this.Size = NewSize;

            InitializeComponent();

            Cart.TheDBInstance = TheDBInstance;
            DBClasses.SqlServerDB.setInstance(Cart.TheDBInstance);
        }


        private void tbSearchBox_TextChanged(object sender, EventArgs e)
        {
            if (tbSearchBox.Text.Length >= 3 )
                LoadAllData(tbSearchBox.Text);
            else if (tbSearchBox.Text == "")
            {
                LoadAllData("");
            }
            else
            {
                DataView dv = new DataView(ThePhasaeIDs);
                dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                dgvPhaseData.DataSource = dv.ToTable();
            }

        }


        private void MaterialList_Load(object sender, EventArgs e)
        {
            LoadAllData("");
            statusLabel.Text = "Ready";
        }

        private void LoadAllData(string FilterText)
        {
            ThePhasaeIDs = DBClasses.DBReader.GetAllEngReleasedPhaseData_MAT(FilterText);

            IsDataLoading = true;

            string CollectedJobNumbers = string.Empty;

            for (int i = 0; i < ThePhasaeIDs.Rows.Count; i++)
            {
                string ThePhaseId = ThePhasaeIDs.Rows[i][2].ToString();

                if (CollectedJobNumbers == "")
                    CollectedJobNumbers = "'" + ThePhaseId + "'";
                else
                    CollectedJobNumbers = CollectedJobNumbers + ",'" + ThePhaseId + "'";
            }

            if (CollectedJobNumbers == "") CollectedJobNumbers = "''";

            DataTable PIMPhaseData = DBClasses.DBReader.GetJobDataFromPIM(CollectedJobNumbers);

            for (int i = 0; i < ThePhasaeIDs.Rows.Count; i++)
            {
                string ThePhaseId = ThePhasaeIDs.Rows[i][2].ToString();

                DataRow[] foundRows = PIMPhaseData.Select("PhaseCode Like '" + ThePhaseId + "'");

                if (foundRows.Length > 0)
                {
                    string PhaseDesc = foundRows[0]["PhaseDesc"].ToString();
                    string PhaseStatus = foundRows[0]["PhaseStatusCode"].ToString();
                    string FinanceStatus = foundRows[0]["FinStatusCode"].ToString();
                    string ProjName = foundRows[0]["ProjectName"].ToString();
                    string CustomerName = foundRows[0]["Customer"].ToString();
                    string PMDEngName = foundRows[0]["PMDEng"].ToString();

                    ThePhasaeIDs.Rows[i]["PhaseDesc"] = PhaseDesc;
                    ThePhasaeIDs.Rows[i]["PhaseStatus"] = PhaseStatus;
                    ThePhasaeIDs.Rows[i]["FinStatus"] = FinanceStatus + " [" + PhaseStatus + "]";
                    ThePhasaeIDs.Rows[i]["ProjName"] = ProjName;
                    ThePhasaeIDs.Rows[i]["Customer"] = CustomerName;
                    ThePhasaeIDs.Rows[i]["PMDEngName"] = PMDEngName;
                }
            }

            if (tbSearchBox.Text.Trim() != "")
            {
                DataView dv = new DataView(ThePhasaeIDs);
                dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();
            }
            else
            {
                DataView dv = new DataView(ThePhasaeIDs);
                dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();
            }

            IsDataLoading = false;


            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                if (col.Name.ToUpper() == "TASKID" || col.Name.ToUpper() == "TASKREVISION" || col.Name.ToUpper() == "FINSTATUS")
                {
                    if (col.Name.ToUpper() == "TASKREVISION")
                    {
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.HeaderText = "Rev";
                        col.Width = 25;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    }
                    else if (col.Name.ToUpper() == "FINSTATUS")
                    {
                        col.HeaderText = "AJM sts";
                        col.DefaultCellStyle.BackColor = Color.White;
                        col.Width = 60;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else
                    {
                        col.HeaderText = "Phase ID";
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    }
                    continue;
                }
                else
                {
                    col.Visible = false;
                }
            }

            //if (dgvPhaseData.Rows.Count > 0)
            //    dgvPhaseData.Select();
        }

        bool RepOk = false;

        private void kryptonButton1_Click(object sender, EventArgs e)
        {

            //this.TopMost = false;
            //SplashScreen NewSplash = new SplashScreen();
            //NewSplash.StartPosition = FormStartPosition.Manual;
            //NewSplash.Location = new Point(this.Location.X - 30, this.Location.Y + 145);
            //NewSplash.Opacity = 0;
            //NewSplash.timerLabel = "Report creation started";
            //NewSplash.Show();
            //Cart.FormShow(NewSplash);


            //try
            //{
            //    Cursor = Cursors.WaitCursor;

            //    //string[] splitJobId = PhaseId.Split(new char[] { '-' });
            //    //FileLocationPath = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "\\" + splitJobId[2] + "\\" + splitJobId[3] + "\\R" + PhaseRevID_Switched;      //+ "-" + splitJobId[0]

            //    //if (!Directory.Exists(FileLocationPath))
            //    //    Directory.CreateDirectory(FileLocationPath);

            //    string theErgFileWithVersionNo = "ERG_1.xls";
            //    File.Delete(Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo);
            //    File.Copy(Cart.BOMMasterFileName_Server + "\\" + theErgFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo, true);

            //    string Sr1 = Cart.BOMMasterFileName_Server;
            //    string Sr2 = Cart.theRoamingFolderPath;

            //    Cart.BOMMasterFileName = Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo;

            //    Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();

            //    if (ExcelRelated.WriteToExcel_ForMaterialList(Cart.XlApp, dgvSelectedPhaseData, out dgvUnProcessed))
            //        RepOk = true;
            //    else
            //        NewSplash.Hide();

            //    Cursor = Cursors.Default;

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show("Exception Occured " + ex.ToString());
            //    NewSplash.Hide();
            //}

        }



        private void statusfolderloc_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe", FileLocationPath);
        }

        private void SrchBtn_Click(object sender, EventArgs e)
        {
            LoadAllData(tbSearchBox.Text);
        }

        private void tbSearchBox_KeyDown(object sender, KeyEventArgs e)
        {
            LoadAllData(tbSearchBox.Text);
        }

        private void dgvPhaseData_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                DataGridView.HitTestInfo info = dgvPhaseData.HitTest(e.X, e.Y);

                if (info.RowIndex != -1)
                {
                    if (dgvPhaseData.Rows[info.RowIndex].Selected == true)
                        dgvPhaseData.ContextMenuStrip = cmsAdd;
                    else
                        dgvPhaseData.ContextMenuStrip = null;
                }
                else
                    dgvPhaseData.ContextMenuStrip = null;
            }
            else
                dgvPhaseData.ContextMenuStrip = null;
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

        private void kryptonButton2_Click(object sender, EventArgs e)
        {
            ADDtheSelectedPhaseIds();
        }

        private void tsmAdd_Click(object sender, EventArgs e)
        {
            ADDtheSelectedPhaseIds();
        }

        private void dgvPhaseData_CellMouseDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            ADDtheSelectedPhaseIds();
        }

        private void ADDtheSelectedPhaseIds()
        {
            if (dgvPhaseData.SelectedRows.Count > 0)
            {
                statusLabel.Text = "Adding";

                for (int i = 0; i < dgvPhaseData.SelectedRows.Count; i++)
                {
                    if (dgvPhaseData.SelectedRows[i].Cells["PMDEngName"].Value.ToString() != "Selected")
                    {
                        // Create a new row in dataGridView2 with the same values
                        int newRowIndex = dgvSelectedPhaseData.Rows.Add();

                        dgvSelectedPhaseData.Rows[newRowIndex].Cells["PhaseId"].Value = dgvPhaseData.SelectedRows[i].Cells["taskid"].Value;
                        dgvSelectedPhaseData.Rows[newRowIndex].Cells["PhaseRev"].Value = dgvPhaseData.SelectedRows[i].Cells["taskrevision"].Value;
                        dgvSelectedPhaseData.Rows[newRowIndex].Cells["JobId"].Value = dgvPhaseData.SelectedRows[i].Cells["JobIDKey"].Value;
                        dgvPhaseData.SelectedRows[i].Cells["PMDEngName"].Value = "Selected";
                    }
                }

                statusLabel.Text = "Done";
            }
        }

        private void dgvSelectedPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvSelectedPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvSelectedPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void btnErpCheck_Click(object sender, EventArgs e)
        {
            if (dgvSelectedPhaseData.RowCount <= 0)
            { return; }

            statusLabel.Text = "ERP Check..";

            ERPCheck eRPCheck = new ERPCheck();
            eRPCheck.dgvSelectedPhaseData = dgvSelectedPhaseData;
            eRPCheck.ShowDialog();

            statusLabel.Text = "ERP Done";
        }

        private void dgvSelectedPhaseData_UserDeletingRow(object sender, DataGridViewRowCancelEventArgs e)
        {
            DataTable dt = new DataTable();
            dt = (DataTable)dgvPhaseData.DataSource;

            string thephaseid = dgvSelectedPhaseData.Rows[e.Row.Index].Cells["PhaseId"].Value.ToString();
            string thephaserevid = dgvSelectedPhaseData.Rows[e.Row.Index].Cells["PhaseRev"].Value.ToString();

            DataRow[] foundRows = dt.Select("taskid Like '" + thephaseid + "' and taskrevision = " + thephaserevid);

            if (foundRows.Length > 0)
            {
                foundRows[0]["PMDEngName"] = "";
            }

            dt.AcceptChanges();
        }
    }
}
