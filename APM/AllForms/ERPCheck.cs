using AppCode;
using CADImport.Export.SimpleCADtoDXF;
using ComponentFactory.Krypton.Toolkit;
using ICSharpCode.SharpZipLib.Zip;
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
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;

namespace APM.AllForms
{
    public partial class ERPCheck : MetroFramework.Forms.MetroForm
    {
        public KryptonDataGridView dgvSelectedPhaseData = new KryptonDataGridView();        
        bool IsDataLoading = false;
        DataTable TheMainTable  = new DataTable();
        public static event PrmDelegates.ePrmCustomHandler PassStringArray;


        public ERPCheck()
        {
            InitializeComponent();
        }


        private void tbSearchBox_TextChanged(object sender, EventArgs e)
        {
            DataView view = new DataView(TheMainTable);

            // Sort by RMITEMCODE
            view.Sort = "RMITEMCODE, PARTASSMPHASEID, DISPLAYASPARTPROFILE ASC";
            view.RowFilter = "RMITEMCODE Like '%" + tbSearchBox.Text.Trim() + "%' OR PARTASSMPHASEID Like '%" +
                tbSearchBox.Text.Trim() + "%' OR DISPLAYASPARTPROFILE Like '%" +
                tbSearchBox.Text.Trim() + "%' OR PARTREMARKS Like '%" +
                tbSearchBox.Text.Trim() + "%'" ;



            // Use ToTable to project selected columns
            DataTable filteredTable = view.ToTable(true, "RMITEMCODE", "PARTASSMPHASEID", "DISPLAYASPARTPROFILE", "PARTMATERIAL", "PARTREMARKS", "TOTALWEIGHT_SUM");

            // Bind to DataGridView
            view = new DataView(filteredTable);

            // Sort by RMITEMCODE
            view.Sort = "PARTREMARKS, RMITEMCODE, PARTASSMPHASEID, DISPLAYASPARTPROFILE ASC ";

            // Bind to DataGridView
            dgvPhaseData.DataSource = view;



            decimal totalSum = 0;
            foreach (DataRow dr in filteredTable.Rows)
            {
                totalSum += Convert.ToDecimal(dr["TOTALWEIGHT_SUM"].ToString());
            }

            tbWeight.Text = totalSum.ToString("F2");
        }


        private void MaterialList_Load(object sender, EventArgs e)
        {
            LoadAllData("");
            statusLabel.Text = "All Selected jobs loaded";
        }

        private void LoadAllData(string FilterText)
        {
            IsDataLoading = true;

            Cart.AllAssemblyData = new DataTable();
            Cart.AllAssemblyPartData = new DataTable();
            Cart.AllBuyoutData = new DataTable();
            Cart.AllPanelCodeData = new DataTable();


            for (int i = 0; i < dgvSelectedPhaseData.Rows.Count; i++)
            {
                string thePhaseId = dgvSelectedPhaseData.Rows[i].Cells["PhaseId"].Value.ToString();
                string thePhaseRevId = dgvSelectedPhaseData.Rows[i].Cells["PhaseRev"].Value.ToString();

                Cart.AllAssemblyData.Merge(DBClasses.DBReader.GetFullAssmData(thePhaseId, int.Parse(thePhaseRevId)));
                Cart.AllAssemblyPartData.Merge(DBClasses.DBReader.GetFullPartData_ForMaterial(thePhaseId, int.Parse(thePhaseRevId)));
                Cart.AllBuyoutData.Merge(DBClasses.DBReader.GetFullBuyoutData(thePhaseId, int.Parse(thePhaseRevId)));
                Cart.AllPanelCodeData.Merge(DBClasses.DBReader.GetFullPanelCodeData(thePhaseId, int.Parse(thePhaseRevId)));
            }


            //DataView view = new DataView(TheMainTable);

            //// Sort by RMITEMCODE
            //view.Sort = "RMITEMCODE, PARTASSMPHASEID, DISPLAYASPARTPROFILE ASC";

            //// Use ToTable to project selected columns
            //DataTable filteredTable = view.ToTable(true, "RMITEMCODE", "PARTASSMPHASEID", "DISPLAYASPARTPROFILE", "PARTMATERIAL");

            //// Bind to DataGridView
            //dgvPhaseData.DataSource = filteredTable;


            // Use LINQ to group by specified columns and calculate the sum of PARTMATERIAL based on the formula
            var groupedData = Cart.AllAssemblyPartData.AsEnumerable()
                .GroupBy(row => new
                {
                    RMITEMCODE = row["RMITEMCODE"],
                    PARTASSMPHASEID = row["PARTASSMPHASEID"],
                    DISPLAYASPARTPROFILE = row["DISPLAYASPARTPROFILE"],
                    PARTMATERIAL = row["PARTMATERIAL"],
                    PARTREMARKS = row["PARTREMARKS"]

                })
                .Select(g => new
                {
                    RMITEMCODE = g.Key.RMITEMCODE,
                    PARTASSMPHASEID = g.Key.PARTASSMPHASEID,
                    DISPLAYASPARTPROFILE = g.Key.DISPLAYASPARTPROFILE,
                    PARTMATERIAL = g.Key.PARTMATERIAL,
                    PARTREMARKS = g.Key.PARTREMARKS,
                    TOTALWEIGHT_SUM = g.Sum(r =>
                    {
                        decimal partQty = Convert.ToDecimal(r["PARTQTY"]);
                        decimal partTotQty = Convert.ToDecimal(r["PARTTOTQTY"]);
                        decimal parttotweight = Convert.ToDecimal(r["PARTTOTWEIGHT"]);
                        return (partQty != 0) ? (parttotweight / partQty) * partTotQty : 0;
                    })
                })
                .ToList();

            // Convert the result to a DataTable
            DataTable resultTable = new DataTable();
            resultTable.Columns.Add("RMITEMCODE", typeof(string));
            resultTable.Columns.Add("PARTASSMPHASEID", typeof(string));
            resultTable.Columns.Add("DISPLAYASPARTPROFILE", typeof(string));
            resultTable.Columns.Add("PARTMATERIAL", typeof(string));
            resultTable.Columns.Add("PARTREMARKS", typeof(string));
            resultTable.Columns.Add("TOTALWEIGHT_SUM", typeof(decimal));

            decimal totalSum = 0;

            foreach (var item in groupedData)
            {
                resultTable.Rows.Add(item.RMITEMCODE, item.PARTASSMPHASEID, item.DISPLAYASPARTPROFILE, item.PARTMATERIAL, item.PARTREMARKS, item.TOTALWEIGHT_SUM);
                totalSum += Convert.ToDecimal(item.TOTALWEIGHT_SUM);
            }
            foreach (DataRow dr in Cart.AllBuyoutData.Rows)
            {
                resultTable.Rows.Add(dr["BOITEMCODE"].ToString(), dr["BOPHASEID"].ToString(), dr["BOPOS"].ToString(), dr["GRADE"].ToString(), "BO", dr["BOTOTALWT"].ToString());
                totalSum += Convert.ToDecimal(dr["BOTOTALWT"].ToString());
            }

            tbWeight.Text = totalSum.ToString("F2");

            DataView view = new DataView(resultTable);

            // Sort by RMITEMCODE
            view.Sort = "PARTREMARKS, RMITEMCODE, PARTASSMPHASEID, DISPLAYASPARTPROFILE ASC ";

            // Bind to DataGridView
            dgvPhaseData.DataSource = view;

            TheMainTable = resultTable;

            if (TheMainTable.Rows.Count > 15000)
            {
                errorProvider1.SetError(kryptonButton1, "Exceeded the line limit of 15000, Remove 1 or 2 jobs");
                kryptonButton1.Enabled = false;
            }

            IsDataLoading = false;


            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                if (col.Name.ToUpper() == "PARTASSMPHASEID" || col.Name.ToUpper() == "DISPLAYASPARTPROFILE" || col.Name.ToUpper() == "PARTMATERIAL" ||
                    col.Name.ToUpper() == "RMITEMCODE" || col.Name.ToUpper() == "PARTREMARKS" || col.Name.ToUpper() == "TOTALWEIGHT_SUM")
                {
                    if (col.Name.ToUpper() == "PARTASSMPHASEID")
                    {
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.HeaderText = "PHASEID";
                        col.Width = 135;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else if (col.Name.ToUpper() == "DISPLAYASPARTPROFILE")
                    {
                        col.HeaderText = "PROFILE";
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.Width = 120;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else if (col.Name.ToUpper() == "PARTMATERIAL")
                    {
                        col.HeaderText = "MATERIAL";
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        //col.Width = 120;
                        col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else if (col.Name.ToUpper() == "RMITEMCODE")
                    {
                        col.HeaderText = "ERP CODE";
                        col.DefaultCellStyle.BackColor = Color.LightCyan;
                        col.DefaultCellStyle.ForeColor = Color.Brown;
                        col.Width = 190;
                        //col.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else if (col.Name.ToUpper() == "PARTREMARKS")
                    {
                        col.HeaderText = "REMARK";
                        col.Width = 60;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    }
                    else
                    {
                        col.HeaderText = "WEIGHT";
                        col.Width = 120;
                        //col.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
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
            if (TheMainTable.Rows.Count == 0)
            {
                statusLabel.Text = "Error: Missing data";
                KryptonMessageBox.Show(this, "Error: No data to process, please check", "Missing data", MessageBoxButtons.OK);
                return; // Found an empty or null value
            }

            foreach (DataRow row in TheMainTable.Rows)
            {
                if (row["RMITEMCODE"] == DBNull.Value || string.IsNullOrWhiteSpace(row["RMITEMCODE"].ToString()))
                {
                    statusLabel.Text = "Error: ERP Code is missing";
                    KryptonMessageBox.Show(this, "Error: ERP Code is missing for few items, please check", "ERP Code is missing", MessageBoxButtons.OK);
                    return; // Found an empty or null value
                }
            }

            this.TopMost = false;
            SplashScreen NewSplash = new SplashScreen();
            NewSplash.StartPosition = FormStartPosition.Manual;
            NewSplash.Location = new Point(kryptonButton1.Location.X - 100 , kryptonButton1.Location.Y + 300);
            NewSplash.Opacity = 0;
            NewSplash.timerLabel = "Report creation started";
            NewSplash.Show();
            Cart.FormShow(NewSplash);

            statusfolderloc.Visible = false;
            statusLabel.Text = "Please wait..";

            try
            {
                Cursor = Cursors.WaitCursor;

                //load again - in case if the ERP CODE was updated..
                Cart.AllAssemblyData = new DataTable();
                Cart.AllAssemblyPartData = new DataTable();
                Cart.AllBuyoutData = new DataTable();
                Cart.AllPanelCodeData = new DataTable();

                for (int i = 0; i < dgvSelectedPhaseData.Rows.Count; i++)
                {
                    string thePhaseId = dgvSelectedPhaseData.Rows[i].Cells["PhaseId"].Value.ToString();
                    string thePhaseRevId = dgvSelectedPhaseData.Rows[i].Cells["PhaseRev"].Value.ToString();

                    Cart.AllAssemblyData.Merge(DBClasses.DBReader.GetFullAssmData(thePhaseId, int.Parse(thePhaseRevId)));
                    Cart.AllAssemblyPartData.Merge(DBClasses.DBReader.GetFullPartData_ForMaterial(thePhaseId, int.Parse(thePhaseRevId)));
                    Cart.AllBuyoutData.Merge(DBClasses.DBReader.GetFullBuyoutData(thePhaseId, int.Parse(thePhaseRevId)));
                    Cart.AllPanelCodeData.Merge(DBClasses.DBReader.GetFullPanelCodeData(thePhaseId, int.Parse(thePhaseRevId)));
                }


                string FileSaveTime = DateTime.Now.ToString("yyyyMMdd HHmmss");
                string TheFileName = Cart.MatLocalFolder + "\\" + FileSaveTime + " - MatList.xlsx";

                if (!Directory.Exists(Cart.MatLocalFolder))
                    Directory.CreateDirectory(Cart.MatLocalFolder);

                string theErgFileWithVersionNo = "ERG_1.xls";
                File.Delete(Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo);
                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theErgFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo, true);

                string Sr1 = Cart.BOMMasterFileName_Server;
                string Sr2 = Cart.theRoamingFolderPath;

                Cart.BOMMasterFileName = Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo;

                Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();

                if (ExcelRelated.WriteToExcel_ForMaterialList(Cart.XlApp, TheFileName))
                {
                    RepOk = true;
                    statusLabel.Text = "All file(s) saved and ready to use";
                    statusfolderloc.Tag = Cart.MatLocalFolder;
                    statusfolderloc.Visible = true;


                    // IF ALL DOCUMENTS DOWNLOADED AND IT WAS WAITING FOR REPORT TO FINISH _ THEN THIS CHECK REQUIRED
                    if (RepOk) //AssmOK && PartOK && NCflOK && TekOK && 
                    {
                        if (PassStringArray != null)
                        {
                            PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                            newArg.SelectedString = "DONE";
                            newArg.StatusString = Cart.MatLocalFolder;
                            PassStringArray(null, newArg);
                            Application.DoEvents();
                        }
                    }
                }

                Cursor = Cursors.Default;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Exception Occured " + ex.ToString());
                NewSplash.Hide();
            }
        }


        private void statusfolderloc_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe", statusfolderloc.Tag.ToString());
        }

        private void SrchBtn_Click(object sender, EventArgs e)
        {
            //LoadAllData(tbSearchBox.Text);
        }

        private void dgvPhaseData_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                DataGridView.HitTestInfo info = dgvPhaseData.HitTest(e.X, e.Y);

                if (info.RowIndex != -1)
                {
                    if (dgvPhaseData.Rows[info.RowIndex].Selected == true)
                    {
                        dgvPhaseData.ContextMenuStrip = cmsAdd;
                        tstbERPNew.Text = dgvPhaseData.Rows[info.RowIndex].Cells["RMITEMCODE"].Value.ToString();
                    }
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

            if (dgvPhaseData.Rows[e.RowIndex].Cells["PARTREMARKS"].Value.ToString() == "BO")
            {
                dgvPhaseData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.LightBlue;
                //dgvPhaseData.Rows[e.RowIndex].DefaultCellStyle.ForeColor = Color.Brown;
            }

            while (strRowNumber.Length < dgvPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void dgvDetailData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvDetailData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvDetailData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void dgvPhaseData_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                DataGridViewRow selectedRow = dgvPhaseData.Rows[e.RowIndex];

                string phaseId = selectedRow.Cells["PARTASSMPHASEID"].Value.ToString();
                string profile = selectedRow.Cells["DISPLAYASPARTPROFILE"].Value.ToString();
                string material = selectedRow.Cells["PARTMATERIAL"].Value.ToString();
                string itemCode = selectedRow.Cells["RMITEMCODE"].Value.ToString();
                string theRmFilter = $" AND RMITEMCODE like '{itemCode}'";

                if (itemCode == "") theRmFilter = "";

                // Filter original data for details
                string filter = $"PARTASSMPHASEID like '{phaseId}' AND DISPLAYASPARTPROFILE like '{profile}' AND PARTMATERIAL like '{material}' " + theRmFilter;

                DataRow[] matchedRows = Cart.AllAssemblyPartData.Select(filter);

                if (matchedRows.Length > 0)
                {
                    DataTable detailTable = matchedRows.CopyToDataTable();

                    // Use LINQ to group by specified columns and calculate the sum of PARTMATERIAL based on the formula
                    var groupedData = detailTable.AsEnumerable()
                        .GroupBy(row => new
                        {
                            RMITEMCODE = row["RMITEMCODE"],
                            PARTNAME = row["PARTNAME"],
                            PARTASSMPOS = row["PARTASSMPOS"],
                            PARTPOS = row["PARTPOS"],
                            PARTPROFILE = row["PARTPROFILE"],
                            PARTLENGTH = row["PARTLENGTH"],
                            PARTMATERIAL = row["PARTMATERIAL"]

                        })
                        .Select(g => new
                        {
                            RMITEMCODE = g.Key.RMITEMCODE,
                            PARTNAME = g.Key.PARTNAME,
                            PARTASSMPOS = g.Key.PARTASSMPOS,
                            PARTPOS = g.Key.PARTPOS,
                            PARTPROFILE = g.Key.PARTPROFILE,
                            PARTLENGTH = g.Key.PARTLENGTH,
                            PARTMATERIAL = g.Key.PARTMATERIAL,
                            TOTALWEIGHT_SUM = g.Sum(r =>
                            {
                                decimal partQty = Convert.ToDecimal(r["PARTQTY"]);
                                decimal partTotQty = Convert.ToDecimal(r["PARTTOTQTY"]);
                                decimal parttotweight = Convert.ToDecimal(r["PARTTOTWEIGHT"]);
                                return (partQty != 0) ? (parttotweight / partQty) * partTotQty : 0;
                            })
                        })
                        .ToList();

                    // Convert the result to a DataTable
                    DataTable resultTable = new DataTable();
                    resultTable.Columns.Add("RMITEMCODE", typeof(string));
                    resultTable.Columns.Add("PARTNAME", typeof(string));
                    resultTable.Columns.Add("PARTASSMPOS", typeof(string));
                    resultTable.Columns.Add("PARTPOS", typeof(string));
                    resultTable.Columns.Add("PARTPROFILE", typeof(string));
                    resultTable.Columns.Add("PARTLENGTH", typeof(string));
                    resultTable.Columns.Add("PARTMATERIAL", typeof(string));
                    resultTable.Columns.Add("TOTALWEIGHT_SUM", typeof(decimal));

                    decimal totalSum = 0;

                    foreach (var item in groupedData)
                    {
                        resultTable.Rows.Add(item.RMITEMCODE, item.PARTNAME, item.PARTASSMPOS, item.PARTPOS, item.PARTPROFILE, item.PARTLENGTH, item.PARTMATERIAL, item.TOTALWEIGHT_SUM);
                        totalSum += Convert.ToDecimal(item.TOTALWEIGHT_SUM);
                    }
                    tbSubWeight.Text = totalSum.ToString("F2");

                    // Sort
                    DataView view = new DataView(resultTable);                    
                    view.Sort = "RMITEMCODE, PARTNAME, PARTASSMPOS, PARTPOS ASC";

                    dgvDetailData.DataSource = view;
                    dgvDetailData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                    dgvDetailData.Columns["PARTNAME"].Width = 160;
                    dgvDetailData.Columns["PARTASSMPOS"].Width = 70;
                    dgvDetailData.Columns["PARTPOS"].Width = 70;
                    dgvDetailData.Columns["PARTLENGTH"].Width = 70;
                    dgvDetailData.Columns["TOTALWEIGHT_SUM"].Width = 70;
                    dgvDetailData.Columns["TOTALWEIGHT_SUM"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    dgvDetailData.Columns["RMITEMCODE"].Width = 190;
                    dgvDetailData.Columns["RMITEMCODE"].DefaultCellStyle.BackColor = Color.LightCyan;


                }
                else
                {
                    theRmFilter = $" AND BOITEMCODE like '{itemCode}'";

                    if (itemCode == "") theRmFilter = "";

                    filter = $"BOPHASEID like '{phaseId}' AND BOPOS like '{profile}'" + theRmFilter;
                    matchedRows = Cart.AllBuyoutData.Select(filter);

                    if (matchedRows.Length > 0)
                    {
                        DataTable detailTable = matchedRows.CopyToDataTable();
                        DataView view = new DataView(detailTable);
                        DataTable filteredTable = view.ToTable(false, "BOITEMCODE", "BOPOS", "GRADE", "BOTOTALWT");


                        decimal totalSum = 0;

                        foreach (DataRow dr in filteredTable.Rows)
                        {
                            totalSum += Convert.ToDecimal(dr["BOTOTALWT"].ToString());
                        }

                        tbSubWeight.Text = totalSum.ToString("F2");

                        dgvDetailData.DataSource = filteredTable;
                        dgvDetailData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
                        dgvDetailData.Columns["BOPOS"].Width = 160;
                        dgvDetailData.Columns["GRADE"].Width = 70;
                        dgvDetailData.Columns["BOTOTALWT"].Width = 70;
                        dgvDetailData.Columns["BOTOTALWT"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                        dgvDetailData.Columns["BOITEMCODE"].Width = 190;
                        dgvDetailData.Columns["BOITEMCODE"].DefaultCellStyle.BackColor = Color.LightCyan;
                    }
                    else
                    {
                        MessageBox.Show("Exception Occured");
                    }
                }
            }
        }

        private void tsmSave_Click(object sender, EventArgs e)
        {
            bool isSuccess = false;

            string[] sqlQueries = new string[0];

            DataTable detailTable = new DataTable();

            DataGridViewRow selectedRow = dgvPhaseData.SelectedRows[0];

            DialogResult drlt = MessageBox.Show("The new ERP CODE entered is \n\n" + tstbERPNew.Text.ToString(),
                                                   "Save!", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
            if (drlt == DialogResult.No)
                return;


            string phaseId = selectedRow.Cells["PARTASSMPHASEID"].Value.ToString();
            //string phaseRev = selectedRow.Cells["PARTREVNO"].Value.ToString();
            string profile = selectedRow.Cells["DISPLAYASPARTPROFILE"].Value.ToString();
            string material = selectedRow.Cells["PARTMATERIAL"].Value.ToString();
            string itemCode = selectedRow.Cells["RMITEMCODE"].Value.ToString();
            string theRmFilter = $" AND RMITEMCODE like '{itemCode}'";
            string theNewERPCod = tstbERPNew.Text.ToString();

            if (itemCode == "") theRmFilter = "";

            string filter = $"PARTASSMPHASEID like '{phaseId}' AND DISPLAYASPARTPROFILE like '{profile}' AND PARTMATERIAL like '{material}' " + theRmFilter;

            DataRow[] matchedRows = Cart.AllAssemblyPartData.Select(filter);

            if (matchedRows.Length > 0)
            {
                detailTable = matchedRows.CopyToDataTable();
            }
            else
            {
                theRmFilter = $" AND BOITEMCODE like '{itemCode}'";

                if (itemCode == "") theRmFilter = "";

                filter = $"BOPHASEID like '{phaseId}' AND BOPOS like '{profile}'" + theRmFilter;
                matchedRows = Cart.AllBuyoutData.Select(filter);

                if (matchedRows.Length > 0)
                {
                    detailTable = matchedRows.CopyToDataTable();
                }
            }


            foreach (DataRow dr in detailTable.Rows)
            {
                phaseId = dr["PARTASSMPHASEID"].ToString();
                string phaseRev = dr["PARTREVNO"].ToString();
                string assmpos = dr["PARTASSMPOS"].ToString();
                string partpos = dr["PARTPOS"].ToString();


                object[] AllPhaseDetails = new object[8];

                string CurrentDateAndTime = DBClasses.DBReader.GetSqlDateTime("dd-MMM-yyyy HH:mm:ss");

                AllPhaseDetails[0] = phaseId;
                AllPhaseDetails[1] = phaseRev;
                AllPhaseDetails[2] = assmpos;
                AllPhaseDetails[3] = partpos;
                AllPhaseDetails[4] = itemCode;         
                AllPhaseDetails[5] = theNewERPCod;
                AllPhaseDetails[6] = Cart.CurrentUserIni;                              
                AllPhaseDetails[7] = CurrentDateAndTime;


                if (DBClasses.DBInsert.Insert_ERPCodeUpdate(ref sqlQueries, AllPhaseDetails))
                {
                    if (DBClasses.DBUpdate.Update_ERPCode(ref sqlQueries, theNewERPCod, phaseId, phaseRev, assmpos, partpos))
                    {
                        isSuccess = true;
                    }
                }                
            }

            if (isSuccess)
            {
                if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
                {
                    LoadAllData("");
                    statusLabel.Text = "ERP CODE Updated";
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                    statusLabel.Text = "ERROR: ERP CODE Updated";
                }
            }
        }

        private void tstbERPNew_KeyPress(object sender, KeyPressEventArgs e)
        {
            //// Check if the pressed key is the spacebar
            //if (e.KeyChar == ' ')
            //{
            //    // Suppress the key press (i.e., prevent the space from being entered)
            //    e.Handled = true;
            //}
        }
    }
}
