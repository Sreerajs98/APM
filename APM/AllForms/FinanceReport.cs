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

namespace APM.AllForms
{
    public partial class FinanceReport : MetroFramework.Forms.MetroForm
    {
        public string PhaseId = string.Empty;
        public string SelBldgNumber = string.Empty;

        string FileLocationPath = string.Empty;

        DataTable TheBuildgingIDs = new DataTable ();
        DataTable TempBuildgingIDs = new DataTable();

        public static event PrmDelegates.ePrmCustomHandler PassStringArray;

        public FinanceReport()
        {
            InitializeComponent();
        }

        private void FinanceReport_Load(object sender, EventArgs e)
        {
            if (PhaseId == "") return;

            string[] splitJobId = PhaseId.Split(new char[] { '-' });
            string BlsgId = splitJobId[0] + "-" + splitJobId[1] + "-" + splitJobId[2];

            SelBldgNumber = splitJobId[1] + "-" + splitJobId[2];
            lblPhaseID.Text = BlsgId;

            TheBuildgingIDs = DBClasses.DBReader.GetTheAllPPDReleasedBuildingData_ForFinance(BlsgId);
            TempBuildgingIDs = DBClasses.DBReader.GetJobFromMainScheduler_ForFinance(BlsgId);

            kryptonGroup1.Enabled = false;

            if (TempBuildgingIDs.Rows.Count > 0)
            {
                foreach (DataRow drowP in TempBuildgingIDs.Rows)
                {
                    string tempPhaseId = drowP["PHASEID"].ToString();
                    string tempPhaseRev = drowP["TASKREVISION"].ToString();

                    DataRow[] foundRows = TheBuildgingIDs.Select("PHASEID Like '" + tempPhaseId + "' and TASKREVISION = " + tempPhaseRev);

                    if (foundRows.Length > 0)
                    {
                        //skip
                    }
                    else
                    {
                        DataTable getbuyout = DBClasses.DBReader.GetFullBuyoutData(tempPhaseId, int.Parse(tempPhaseRev));

                        if (getbuyout.Rows.Count > 0)
                        {
                            TheBuildgingIDs.Rows.Add(drowP.ItemArray);
                            kryptonGroup1.Enabled = true;
                        }
                    }
                }
            }

            //else
            //{
            //    TheBuildgingIDs = DBClasses.DBReader.GetTheAllPPDReleasedBuyoutData_ForFinance(PhaseId);
            //}

            //DataTable getbuyout = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(ThePhaseRevNum);

            //DataTable TheBuildgingIDs = DBClasses.DBReader.GetTheAllPPDReleasedBuildingData_ForFinance();
            //lbJobNumbers.DataSource = TheBuildgingIDs;
            //lbJobNumbers.DisplayMember = "BLDGID";


            if (TheBuildgingIDs.Rows.Count > 0)
            {
                lblPhaseData.DataSource = TheBuildgingIDs;
                lblPhaseData.DisplayMember = "NPHASEID";
                statusLabel.Text = "Ready";
            }
            else
            {
                kryptonButton1.Enabled = false;
                statusLabel.Text = "! Production status not updated";
            }

        }

        private void lbJobNumbers_SelectedIndexChanged(object sender, EventArgs e)
        {
            //statusfolderloc.Visible = false;

            //DataRowView dr = (DataRowView)lbJobNumbers.SelectedItem;
            //string SelBldgNumber = dr[1].ToString();

            //if (SelBldgNumber != "")
            //{
            //    //TheBuildgingIDs = DBClasses.DBReader.GetTheAllPPDReleasedPhaseData_ForFinance(SelBldgNumber);
            //    lblPhaseData.DataSource = TheBuildgingIDs;
            //    lblPhaseData.DisplayMember = "PHASEID";
            //}
        }

        private void tbSearchBox_TextChanged(object sender, EventArgs e)
        {

        }

        private void kryptonButton1_Click(object sender, EventArgs e)
        {

            DialogResult Dr = MetroFramework.MetroMessageBox.Show(this, "\nBuilding ID: " + SelBldgNumber + "\nDo you want to create 'BOM Template' for the selected ID..?", 
                              "Oracle BOM Template", MessageBoxButtons.YesNo, MessageBoxIcon.Question, 180);


            if (Dr == DialogResult.No)
                return;

            try
            {
                Cursor = Cursors.WaitCursor;

                this.TopMost = false;
                SplashScreen NewSplash = new SplashScreen();
                NewSplash.StartPosition = FormStartPosition.Manual;
                NewSplash.Location = new Point(this.Location.X - 15, this.Location.Y + 145);
                NewSplash.Opacity = 0;
                NewSplash.timerLabel = "BOM UPLOADING TEMPLATE creation started";
                NewSplash.Show();
                Cart.FormShow(NewSplash);


                statusLabel.Text = "Preparing all data for the selected building..";
                Application.DoEvents();

                Cart.All_FIN_AssemblyData = new DataTable();
                Cart.All_FIN_AssemblyPartData = new DataTable();
                Cart.All_FIN_BuyoutData = new DataTable();
                Cart.All_FIN_PanelTrimData = new DataTable();

                Cart.Full_ReleasedBomData = new DataTable();

                foreach (DataRow drowP in TheBuildgingIDs.Rows)
                {
                    string phaseIdProdCom = drowP["PHASEID"].ToString();
                    string ThePhaseRevNum = drowP["TASKREVISION"].ToString();
                    string TheStatus = drowP["STATUS"].ToString();

                    if (TheStatus != "BO")
                    {
                        Cart.All_FIN_AssemblyData.Merge(DBClasses.DBReader.GetFullAssmData(phaseIdProdCom, int.Parse(ThePhaseRevNum)));
                        // changed to get the panel grade info - lenson comment [GetFullPartData_ForMaterial]
                        Cart.All_FIN_AssemblyPartData.Merge(DBClasses.DBReader.GetFullPartData_ForMaterial(phaseIdProdCom, int.Parse(ThePhaseRevNum))); 
                        Cart.All_FIN_PanelTrimData.Merge(DBClasses.DBReader.GetFullPanelCodeData(phaseIdProdCom, int.Parse(ThePhaseRevNum)));
                        Cart.Full_ReleasedBomData.Merge(DBClasses.DBReader.GetFullReleasedAssmData(phaseIdProdCom));
                    }

                    Cart.All_FIN_BuyoutData.Merge(DBClasses.DBReader.GetFullBuyoutData(phaseIdProdCom, int.Parse(ThePhaseRevNum)));
                }


                if (Cart.TheDBInstance == "DEV")
                    Cart.FinReportFolder_Server = @"D:\Office\Finance Report Template";


                //string BOMUploadingTemplate_BO = "BOM UPLOADING TEMPLATE-BO.xlsm";
                string OraUploadingTemplate_BO = "ORACLE TEMPLATE-BO.xlsm";
                string OraUploadingTemplate_RM = "ORACLE TEMPLATE-RM.xlsm";
                string OraUploadingTemplate_FG = "ORACLE TEMPLATE-FG CODE CREATIONS.xlsm";
                string OraUploadingTemplate_SCRAP = "ORACLE TEMPLATE-SCRAP.xlsm";
                string OraUploadingTemplate_Receipt = "ORACLE TEMPLATE FG RECEIPT Before Direct OH.xlsm";

                bool IsSuccess = false;

                if (SelBldgNumber != "")
                {
                    FileLocationPath = Cart.FinReportFolder + "\\" + SelBldgNumber;

                    if (!Directory.Exists(FileLocationPath))
                        Directory.CreateDirectory(FileLocationPath);

                    string BOMUploadingTemplate = "BOM UPLOADING TEMPLATE.xlsm";

                    File.Copy(Cart.FinReportFolder_Server + "\\" + BOMUploadingTemplate, FileLocationPath + "\\" + SelBldgNumber + "-" + BOMUploadingTemplate, true);
                    //File.Copy(Cart.FinReportFolder_Server + "\\" + BOMUploadingTemplate_BO, FileLocationPath + "\\" + SelBldgNumber + "-" + BOMUploadingTemplate_BO, true);
                    File.Copy(Cart.FinReportFolder_Server + "\\" + OraUploadingTemplate_BO, FileLocationPath + "\\" + SelBldgNumber + "-" + OraUploadingTemplate_BO, true);
                    File.Copy(Cart.FinReportFolder_Server + "\\" + OraUploadingTemplate_RM, FileLocationPath + "\\" + SelBldgNumber + "-" + OraUploadingTemplate_RM, true);
                    File.Copy(Cart.FinReportFolder_Server + "\\" + OraUploadingTemplate_FG, FileLocationPath + "\\" + SelBldgNumber + "-" + OraUploadingTemplate_FG, true);
                    File.Copy(Cart.FinReportFolder_Server + "\\" + OraUploadingTemplate_SCRAP, FileLocationPath + "\\" + SelBldgNumber + "-" + OraUploadingTemplate_SCRAP, true);
                    File.Copy(Cart.FinReportFolder_Server + "\\" + OraUploadingTemplate_Receipt, FileLocationPath + "\\" + SelBldgNumber + "-" + OraUploadingTemplate_Receipt, true);

                    Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();

                    Thread.Sleep(500);

                    statusLabel.Text = "Loading the data to template file..";

                    if (ExcelRelated.WriteToFinReportExcel(Cart.XlApp, FileLocationPath + "\\" + SelBldgNumber + "-" + BOMUploadingTemplate))
                    {
                        kryptonButton1.Enabled = false;
                        statusLabel.Text = "All file(s) saved and ready to use";
                        statusfolderloc.Visible = true;
                        IsSuccess = true;

                        if (PassStringArray != null)
                        {
                            PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                            newArg.SelectedString = "DONE";
                            newArg.StatusString = FileLocationPath;
                            PassStringArray(null, newArg);
                            Application.DoEvents();
                        }
                    }
                    else
                    {
                        IsSuccess = false;
                        statusfolderloc.Visible = false;
                    }

                }

                Cursor = Cursors.Default;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Exception Occured " + ex.ToString());
            }
        }

        private void statusfolderloc_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe", FileLocationPath);
        }

        private void lblPhaseData_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Delete)
                {
                    if (lblPhaseData.SelectedItem != null)
                    {
                        // Cast the selected item to a DataRowView
                        DataRowView selectedRowView = (DataRowView)lblPhaseData.SelectedItem;

                        // Get the actual DataRow
                        DataRow row = selectedRowView.Row;

                        // Remove it from the DataTable
                        row.Delete();

                        TheBuildgingIDs.AcceptChanges();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Exception Occured " + ex.ToString());
            }

}
    }
}
