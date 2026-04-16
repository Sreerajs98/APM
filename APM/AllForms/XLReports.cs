using AppCode;
using ComponentFactory.Krypton.Toolkit;
using DBClasses;
using MyExcelClass;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.ComponentModel.Design;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
//using ClosedXML.Excel;

namespace APM
{
    public partial class XLReports : MetroFramework.Forms.MetroForm
    {
        public DataTable DT1 = new DataTable();
        public string PhaseId = "";
        public string PhaseRevId = "";
        public string PhaseRevID_Switched = "";
        public int PPC_PhaseRev = 0;

        public string CustomerName = "";
        public bool IsPPD = false;
        public bool IsENG= false;
        public bool IsPPC = false;
        public bool IsSysLoading = false;

        public static event PrmDelegates.ePrmCustomHandler PassStringArray;

        string TheServerFolder = null;
        public string TheLocalFolder = null;

        #region FORM MOVE

        public const int WM_NCLBUTTONDOWN = 0xA1;
        public const int HT_CAPTION = 0x2;

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern int SendMessage(IntPtr hWnd, int Msg, int wParam, int lParam);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern bool ReleaseCapture();

        private void Common_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, HT_CAPTION, 0);
            }
        }

        #endregion


        public XLReports()
        {
            InitializeComponent();
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                Cart.XlApp.Quit();
                ReleaseObject(Cart.XlApp);                
            }
            catch
            { }

            this.Close();

        }

        private void IniEdit_Load(object sender, EventArgs e)
        {
            string[] splitJobId = PhaseId.Split(new char[] { '-' });
            TheLocalFolder = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "\\" + splitJobId[2] + "\\" + splitJobId[3] + "\\R" + PhaseRevID_Switched;      //+ "-" + splitJobId[0]

            if (!Directory.Exists(TheLocalFolder))
                Directory.CreateDirectory(TheLocalFolder);


            IsSysLoading = true;

            CheckBox_CurrentRev.Visible = false;

            if (IsPPD && IsPPC)
                CheckBox_CurrentRev.Checked = true;
            else
                CheckBox_CurrentRev.Checked = false;


            IsSysLoading = false;

            if (IsPPD && int.Parse(PhaseRevID_Switched) > 0)
            {
                CheckBox_CurrentRev.Visible = true;
                LoadCurrentRevBasedData();
            }
            else
            {
                if (!IsPPD && !IsENG)
                    CheckBox_CurrentRev.Visible = true;

                LoadCurrentRevBasedData();
            }

            CheckBox_All.Checked = true;
            checkBox1_CheckedChanged(this, new EventArgs());
        }

        private void CheckBox_CurrentRev_CheckedChanged(object sender, EventArgs e)
        {
            CheckBox_All.Checked = false;

            if (!IsSysLoading)
                LoadCurrentRevBasedData();
        }


        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (!checkBox1.Checked)
            {
                //DataRow[] foundRows = Cart.AllPhaseData.Select("PhaseID Like '" + PhaseId + "' AND phaserevision = " + int.Parse(PhaseRevId.ToString()));

                DataTable PhData = DBClasses.DBReader.GetTheSelectedPhaseData(PhaseId, PhaseRevID_Switched);
                DataTable UserTaskData = DBClasses.DBReader.GetTheSelectedUserTaskData(PhaseId, PhaseRevID_Switched);

                if (PhData.Rows.Count > 0)
                {
                    Cart.SelectedPhaseData = PhData.Rows[0].ItemArray;
                    Cart.SelectedPhaseData[23] = CustomerName; //customer name

                    if (UserTaskData.Rows.Count > 0)
                        Cart.SelectedPhaseUserData = UserTaskData.Rows[0].ItemArray;

                    Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllPanelCodeData = DBClasses.DBReader.GetFullPanelCodeData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllDeckingPanelData = DBClasses.DBReader.GetFullDeckingData(PhaseId, int.Parse(PhaseRevID_Switched));

                    Cart.AllPaintFinishData = DBClasses.DBReader.GetFullPaintData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllPaintFinishDataSec = DBClasses.DBReader.GetFullPaintData_Sec(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllSurfaceTreatData_Pri = DBClasses.DBReader.GetFullSurfaceTreatment_Primary(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllSurfaceTreatData_Sec = DBClasses.DBReader.GetFullSurfaceTreatment_Second(PhaseId, int.Parse(PhaseRevID_Switched));
                }
            }
            else
            {
                //DataRow[] foundRows = Cart.AllPhaseData.Select("PhaseID Like '" + PhaseId + "' AND phaserevision = " + int.Parse(PhaseRevID_Switched.ToString()));

                DataTable PhData = DBClasses.DBReader.GetTheSelectedPhaseData(PhaseId, PhaseRevID_Switched);
                DataTable UserTaskData = DBClasses.DBReader.GetTheSelectedUserTaskData(PhaseId, PhaseRevID_Switched);

                if (PhData.Rows.Count > 0)
                {
                    Cart.SelectedPhaseData = PhData.Rows[0].ItemArray;

                    string[] splitJobId = Cart.SelectedPhaseData[2].ToString().Split(new char[] { '-' });

                    Cart.SelectedPhaseData[0] = splitJobId[1];
                    Cart.SelectedPhaseData[1] = splitJobId[1] + "-" + splitJobId[2];
                    Cart.SelectedPhaseData[2] = splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[3];
                    Cart.SelectedPhaseData[23] = ""; //customer name


                    if (UserTaskData.Rows.Count > 0)
                        Cart.SelectedPhaseUserData = UserTaskData.Rows[0].ItemArray;


                    Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllPanelCodeData = DBClasses.DBReader.GetFullPanelCodeData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllDeckingPanelData = DBClasses.DBReader.GetFullDeckingData(PhaseId, int.Parse(PhaseRevID_Switched));

                    Cart.AllPaintFinishData = DBClasses.DBReader.GetFullPaintData(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllPaintFinishDataSec = DBClasses.DBReader.GetFullPaintData_Sec(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllSurfaceTreatData_Pri = DBClasses.DBReader.GetFullSurfaceTreatment_Primary(PhaseId, int.Parse(PhaseRevID_Switched));
                    Cart.AllSurfaceTreatData_Sec = DBClasses.DBReader.GetFullSurfaceTreatment_Second(PhaseId, int.Parse(PhaseRevID_Switched));
                }
            }
        }

        private void CheckBox_All_CheckedChanged(object sender, EventArgs e)
        {
            if (clbReportTypes.Items.Count > 0)
            {
                for (int i = 0; i < clbReportTypes.Items.Count; i++)
                {
                    clbReportTypes.SetItemCheckState(i, CheckBox_All.CheckState);

                    //if (PhaseRevId != PhaseRevID_Switched)
                    //{
                    //    if ((clbReportTypes.Items[i].ToString() == "Assembly Drawings")
                    //     || (clbReportTypes.Items[i].ToString() == "Parts Drawings")
                    //     || (clbReportTypes.Items[i].ToString() == "NC Files"))
                    //    {
                    //        clbReportTypes.SetItemCheckState(i, CheckBox_All.CheckState);
                    //    }
                    //    else
                    //    {
                    //        //nothing
                    //    }
                    //}
                    //else
                    //{
                    //    if (clbReportTypes.Items[i].ToString() == "Tekla Model" && clbReportTypes.GetItemCheckState(i) == CheckState.Unchecked)
                    //    {
                    //        //clbReportTypes.SetItemCheckState(i, CheckBox_All.CheckState);
                    //    }
                    //    else
                    //        clbReportTypes.SetItemCheckState(i, CheckBox_All.CheckState);
                    //}
                }

                clbReportTypes.SelectedIndex = 0;
            }

        }

        bool AssmOK = false;
        bool PartOK = false;
        bool NCflOK = false;
        bool TekOK = false;
        bool RepOk = false;


        private void Create_Click(object sender, EventArgs e)
        {
            if (clbReportTypes.SelectedItems.Count <= 0)
            {
                MessageBox.Show("Please select a template", "Selection Missing", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult Dr = MessageBox.Show("Are you sure you want to create the selected report / file types?", "Reports and Drawings", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (Dr == DialogResult.No)
                return;


            this.TopMost = false;
            SplashScreen NewSplash = new SplashScreen();
            NewSplash.StartPosition = FormStartPosition.Manual;
            NewSplash.Location = new Point (this.Location.X, this.Location.Y + 130);
            NewSplash.Opacity = 0;
            NewSplash.timerLabel = "Report creation started";
            NewSplash.Show();
            Cart.FormShow(NewSplash);


            try
            {
                Cursor = Cursors.WaitCursor;

                string theErgFileWithVersionNo = "ERG_1.xls";
                string theErrgFileWithVersionNo = "ERRG_1.xls";                 
                string theTUPFileWithVersionNo = "TUP_1.xls";
                string theSKIDFileWithVersionNo = "SKID_1.xls";

                File.Delete(Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo);
                File.Delete(Cart.theRoamingFolderPath + "\\" + theErrgFileWithVersionNo);
                File.Delete(Cart.theRoamingFolderPath + "\\" + theTUPFileWithVersionNo);
                File.Delete(Cart.theRoamingFolderPath + "\\" + theSKIDFileWithVersionNo);

                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theErgFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo, true);
                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theErrgFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theErrgFileWithVersionNo, true);
                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theTUPFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theTUPFileWithVersionNo, true);
                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theSKIDFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theSKIDFileWithVersionNo, true);


                string Sr1 = Cart.BOMMasterFileName_Server;
                string Sr2 = Cart.theRoamingFolderPath;


                Cart.BOMMasterFileName = Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo;
                Cart.BOMMasterRRFileName = Cart.theRoamingFolderPath + "\\" + theErrgFileWithVersionNo;
                Cart.BOMMasterTUPFileName = Cart.theRoamingFolderPath + "\\" + theTUPFileWithVersionNo;
                Cart.BOMMasterSKIDFileName = Cart.theRoamingFolderPath + "\\" + theSKIDFileWithVersionNo;

                
                while (!File.Exists(Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo)
                    && !File.Exists(Cart.theRoamingFolderPath + "\\" + theErrgFileWithVersionNo)
                    && !File.Exists(Cart.theRoamingFolderPath + "\\" + theTUPFileWithVersionNo)
                    && !File.Exists(Cart.theRoamingFolderPath + "\\" + theSKIDFileWithVersionNo))
                {
                    //wait//
                    Thread.Sleep(100);
                }


                //MAIN REPORTS
                if (commonExcelApp(clbReportTypes, TheLocalFolder, PhaseId, PhaseRevID_Switched, CheckBox_CurrentRev.Checked))
                    RepOk = true;
                else
                    NewSplash.Hide();


                // IF ALL DOCUMENTS DOWNLOADED AND IT WAS WAITING FOR REPORT TO FINISH _ THEN THIS CHECK REQUIRED
                if (RepOk) //AssmOK && PartOK && NCflOK && TekOK && 
                {
                    statusfolderloc.Visible = true; 

                    if (PassStringArray != null)
                    {
                        PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                        newArg.SelectedString = "DONE";
                        newArg.StatusString = TheLocalFolder;
                        PassStringArray(null, newArg);
                        Application.DoEvents();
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
        private bool commonExcelApp(CheckedListBox kclb, string TheJobFolderName, string PhaseId, string PhaseRevId, bool IsCurrentRev)
        {
            bool success = true;

            Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();
            //Microsoft.Office.Interop.Excel.Workbook exWB = Cart.XlApp.ActiveWorkbook;

            try
            {
                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "Excel started";
                    newArg.SelectedInt = kclb.CheckedItems.Count;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }


                //if the items list contain some reports and TUP is selected then run this.
                if (clbReportTypes.Items.Count > 1)
                {
                    if (clbReportTypes.GetItemCheckState(clbReportTypes.Items.Count - 1) == CheckState.Checked &&
                            clbReportTypes.Items[clbReportTypes.Items.Count - 1].ToString() == "TouchUp Paint")
                    {
                        if (ExcelRelated.WriteToExcelTUP(Cart.XlApp, clbReportTypes.Items[clbReportTypes.Items.Count - 1].ToString(), TheJobFolderName, PhaseId, PhaseRevId))
                            success = true;
                        else
                            success = false;
                    }
                }
                 
                //if TUP only there and it is selected
                if (clbReportTypes.GetItemCheckState(0) == CheckState.Checked &&
                    clbReportTypes.Items[0].ToString() == "TouchUp Paint")
                {
                    if (ExcelRelated.WriteToExcelTUP(Cart.XlApp, clbReportTypes.Items[0].ToString(), TheJobFolderName, PhaseId, PhaseRevId))
                        success = true;
                    else
                        success = false;
                }
                //if SKID only there and it is selected
                else if (clbReportTypes.GetItemCheckState(0) == CheckState.Checked && 
                         clbReportTypes.Items[0].ToString() == "Skid BOM")
                {
                    if (ExcelRelated.WriteToExcelSKID(Cart.XlApp, clbReportTypes.Items[0].ToString(), TheJobFolderName, PhaseId, PhaseRevId))
                        success = true;
                    else
                        success = false;
                }
                //all other case - the main list of reports.
                else 
                {
                    if (ExcelRelated.WriteToExcel(Cart.XlApp, kclb, TheJobFolderName, PhaseId, PhaseRevId, IsCurrentRev))
                        success = true;
                    else
                        success = false;

                }

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "Done";
                    newArg.SelectedInt = kclb.CheckedItems.Count;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }

                Cart.XlApp.Workbooks.Close();
                Cart.XlApp.Quit();
                ReleaseObject(Cart.XlApp);

            }

            catch
            {
                Cart.XlApp.Workbooks.Close();
                Cart.XlApp.Quit();
                ReleaseObject(Cart.XlApp);
            }

            return success;

        }
        public static bool IsProcessOpen(string name)
        {
            //here we're going to get a list of all running processes on
            //the computer
            foreach (Process clsProcess in Process.GetProcesses())
            {
                //now we're going to see if any of the running processes
                if (clsProcess.ProcessName.Contains(name))
                {
                    //if the process is found to be running then we
                    //return a true
                    return true;
                }
            }
            //otherwise we return a false
            return false;
        }
        public static bool CloseProcessOpened(string name)
        {
            bool result = false;
            //here we're going to get a list of all running processes on
            //the computer
            foreach (Process clsProcess in Process.GetProcesses())
            {
                //now we're going to see if any of the running processes
                if (clsProcess.ProcessName.Contains(name))
                {
                    //if the process is found to be running then we will remove it and
                    //return a true value
                    clsProcess.Kill();
                    result = true;
                }
            }
            //otherwise we return a false
            return result;
        }
        public static void ReleaseObject(object obj)
        {
            try
            {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(obj);
                obj = null;
            }
            catch (Exception ex)
            {
                obj = null;
                MessageBox.Show("Exception Occured while releasing object " + ex.ToString());
            }
            finally
            {
                GC.Collect();
            }
        }



        // <<ASSEMBLY DRAWING DOWNLOAD>>
        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {
            string theAssmFolder = TheServerFolder + "\\Assembly Drawings";
            string theAssmLocFolder = TheLocalFolder + "\\Assembly Drawings";

            if (!Directory.Exists(theAssmLocFolder))
                Directory.CreateDirectory(theAssmLocFolder);

            var AllFiles = Directory.GetFiles(theAssmFolder, "*.*", SearchOption.TopDirectoryOnly)
                                         .Where(s => s.ToUpper().EndsWith(".DWG") || s.ToUpper().EndsWith(".PDF"));

            foreach (string s in AllFiles)
            {
                FileInfo fi = new FileInfo(s);
                string fileName = fi.Name;
                string dirName = fi.DirectoryName;

                string theFilePath = dirName + "\\" + fileName;
                File.Copy(theFilePath, theAssmLocFolder + "\\" + fileName, true);
            }
        }
        // <<PARTS DRAWING DOWNLOAD>>
        private void backgroundWorker2_DoWork(object sender, DoWorkEventArgs e)
        {
            string thePartFolder = TheServerFolder + "\\Parts Drawings";
            string thePartLocFolder = TheLocalFolder + "\\Parts Drawings";

            if (!Directory.Exists(thePartLocFolder))
                Directory.CreateDirectory(thePartLocFolder);


            var AllFiles = Directory.GetFiles(thePartFolder, "*.*", SearchOption.TopDirectoryOnly)
                                         .Where(s => s.ToUpper().EndsWith(".DWG") || s.ToUpper().EndsWith(".PDF"));

            foreach (string s in AllFiles)
            {
                FileInfo fi = new FileInfo(s);
                string fileName = fi.Name;
                string dirName = fi.DirectoryName;

                string theFilePath = dirName + "\\" + fileName;
                File.Copy(theFilePath, thePartLocFolder + "\\" + fileName, true);
            }
        }
        // <<NC FILES DOWNLOAD>>
        private void backgroundWorker3_DoWork(object sender, DoWorkEventArgs e)
        {
            string theNCFolder = TheServerFolder + "\\NC Files";
            string theNCLocFolder = TheLocalFolder + "\\NC Files";

            if (!Directory.Exists(theNCLocFolder))
                Directory.CreateDirectory(theNCLocFolder);

            var AllFiles = Directory.GetFiles(theNCFolder, "*.*", SearchOption.TopDirectoryOnly)
                                         .Where(s => s.ToUpper().EndsWith(".ZIP") || s.ToUpper().EndsWith(".RAR"));

            foreach (string s in AllFiles)
            {
                FileInfo fi = new FileInfo(s);
                string fileName = fi.Name;
                string dirName = fi.DirectoryName;

                string theFilePath = dirName + "\\" + fileName;
                File.Copy(theFilePath, theNCLocFolder + "\\" + fileName, true);
            }
        }
        // <<TEKLA MODEL DOWNLOAD>>
        private void backgroundWorker4_DoWork(object sender, DoWorkEventArgs e)
        {
            string theTekFolder = TheServerFolder + "\\Tekla Model";
            string theTekLocFolder = TheLocalFolder + "\\Tekla Model";

            if (!Directory.Exists(theTekLocFolder))
                Directory.CreateDirectory(theTekLocFolder);

            var AllFiles = Directory.GetFiles(theTekFolder, "*.*", SearchOption.TopDirectoryOnly)
                                         .Where(s => s.ToUpper().EndsWith(".ZIP") || s.ToUpper().EndsWith(".RAR"));

            foreach (string s in AllFiles)
            {
                FileInfo fi = new FileInfo(s);
                string fileName = fi.Name;
                string dirName = fi.DirectoryName;

                string theFilePath = dirName + "\\" + fileName;
                File.Copy(theFilePath, theTekLocFolder + "\\" + fileName, true);
            }
        }

        //
        private void backgroundWorker1_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            AssmOK = true;

            if (AssmOK && PartOK && NCflOK && TekOK && RepOk)
            {
                //string[] splitJobId = PhaseId.Split(new char[] { '-' });
                //string TheJobFolderName = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[3] + "-R" + PhaseRevId;

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "DONE";
                    newArg.StatusString = TheLocalFolder;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }
            }
        }
        private void backgroundWorker2_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            PartOK = true;

            if (AssmOK && PartOK && NCflOK && TekOK && RepOk)
            {
                //string[] splitJobId = PhaseId.Split(new char[] { '-' });
                //string TheJobFolderName = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[3] + "-R" + PhaseRevId;

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "DONE";
                    newArg.StatusString = TheLocalFolder;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }
            }
        }
        private void backgroundWorker3_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            NCflOK = true;

            if (AssmOK && PartOK && NCflOK && TekOK && RepOk)
            {
                //string[] splitJobId = PhaseId.Split(new char[] { '-' });
                //string TheJobFolderName = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[3] + "-R" + PhaseRevId;

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "DONE";
                    newArg.StatusString = TheLocalFolder;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }
            }
        }
        private void backgroundWorker4_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            TekOK = true;

            if (AssmOK && PartOK && NCflOK && TekOK && RepOk)
            {
                //string[] splitJobId = PhaseId.Split(new char[] { '-' });
                //string TheJobFolderName = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[3] + "-R" + PhaseRevId;

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "DONE";
                    newArg.StatusString = TheLocalFolder;
                    PassStringArray(null, newArg);
                    Application.DoEvents();
                }
            }
        }


        private void timer1_Tick(object sender, EventArgs e)
        {
            if (lblPhaseRevID.Text == "")
                lblPhaseRevID.Text = PhaseRevID_Switched;
            else
                lblPhaseRevID.Text = "";
        }

        private void lblPhaseRevID_MouseMove(object sender, MouseEventArgs e)
        {
            timer1.Stop();
            lblPhaseRevID.Text = PhaseRevID_Switched;
        }

        private void lblPhaseRevID_MouseLeave(object sender, EventArgs e)
        {
            if (PhaseRevId != PhaseRevID_Switched)
                timer1.Start();
        }

  
        private void LoadCurrentRevBasedData()
        {
            PPC_PhaseRev = 0;

            if (CheckBox_CurrentRev.Checked)
            {
                if (int.Parse(PhaseRevID_Switched) > 0) // IsPPD &&
                {
                    PPC_PhaseRev = DBReader.Get_PPC_MaxPhaseRev_2(PhaseId, int.Parse(PhaseRevID_Switched));

                    if (PPC_PhaseRev >= int.Parse(PhaseRevID_Switched))
                        PPC_PhaseRev = -1;
                }
            }

            string[] splitJobId = PhaseId.Split(new char[] { '-' });

            lblPhaseID.Text = PhaseId;
            lblPhaseRevID.Text = PhaseRevID_Switched;

            toolTipBtn.SetToolTip(lblPhaseRevID, "");
            if (PhaseRevId != PhaseRevID_Switched)
            {
                toolTipBtn.SetToolTip(lblPhaseRevID, "User switched the revision number");
                timer1.Start();
            }

            clbReportTypes.Items.Clear();

            string[] splitPhaseId = PhaseId.Split(new char[] { '-' });
            string PhNumber = splitPhaseId[splitPhaseId.Length - 1].ToString().Trim();

            //TheServerFolder = Cart.theFasBaseFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + "\\" + splitJobId[3] + "\\R" + PhaseRevID_Switched;  //+ "-" + splitJobId[0]
            //TheLocalFolder = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + "\\" + splitJobId[3] + "\\R" + PhaseRevID_Switched;      //+ "-" + splitJobId[0]

            //string theIFCJobName = splitPhaseId[1] + "-" + splitPhaseId[2] + "-" + splitPhaseId[0] + ".ifc";

            //string AssmFolder = TheServerFolder + "\\Assembly Drawings";
            //string PartFolder = TheServerFolder + "\\Parts Drawings";
            //string NCFolder = TheServerFolder + "\\NC Files";
            //string TeklaModel = TheServerFolder + "\\Tekla Model";

            string ThePhaseManagerCode = Cart.GetTheBOMNumber(PhNumber);
            checkBox1.Checked = false;

            if (ThePhaseManagerCode == "301")
            {
                checkBox1.Checked = true; //remove customer info

                if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                {
                    clbReportTypes.Items.Add("SBO_List");
                }
            }
            else if (ThePhaseManagerCode == "601" || ThePhaseManagerCode == "751")
            {
                if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    clbReportTypes.Items.Add("Skid BOM");
            }
            else if (ThePhaseManagerCode == "191")
            {
                if (DBReader.CheckForTUPaintData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    clbReportTypes.Items.Add("TouchUp Paint");
            }
            else
            {
                if (ThePhaseManagerCode == "101" || ThePhaseManagerCode == "151") //steel
                {
                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Main_Assembly_List_1");

                        if (DBReader.CheckForAssmData_ML2(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Main_Assembly_List_2");

                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                        clbReportTypes.Items.Add("Material_List");
                        clbReportTypes.Items.Add("Secondary_Parts_List");
                    }

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                    if (DBReader.CheckForDeckingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Decking_Panel_List");

                    if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");
                    else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");


                }
                else if (ThePhaseManagerCode == "801") //FULL DOOR
                {
                    if (PhNumber == "801" || PhNumber == "871")
                    {
                        if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        {
                            clbReportTypes.Items.Add("Main_Assembly_List_1");
                            clbReportTypes.Items.Add("Assembly_Part_List");
                            clbReportTypes.Items.Add("Shipping_List");
                            clbReportTypes.Items.Add("Material_List");
                            clbReportTypes.Items.Add("Secondary_Parts_List");
                        }

                        if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("BuyOut_List");

                        if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Paint_And_Finish_Details");
                        else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Paint_And_Finish_Details");

                    }
                    else if (PhNumber == "802")
                    {
                        if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        {
                            clbReportTypes.Items.Add("Main_Assembly_List_1");
                            clbReportTypes.Items.Add("Assembly_Part_List");
                            clbReportTypes.Items.Add("Shipping_List");
                            clbReportTypes.Items.Add("Material_List");
                            clbReportTypes.Items.Add("Secondary_Parts_List");
                        }

                        if (DBReader.CheckForCFData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Cold_Formed_List");

                        if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("BuyOut_List");

                        if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Paint_And_Finish_Details");
                        else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Paint_And_Finish_Details");

                    }
                    else if (PhNumber == "803" || PhNumber == "841" || PhNumber == "851")
                    {
                        if (ThePhaseManagerCode == "841" || ThePhaseManagerCode == "851")
                            checkBox1.Checked = true; //remove customer info

                        if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        {
                            clbReportTypes.Items.Add("Assembly_Part_List");
                            clbReportTypes.Items.Add("Shipping_List");
                            clbReportTypes.Items.Add("Material_List");
                        }

                        if (DBReader.CheckForSheetingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Sheeting_Panel_List");

                        if (DBReader.CheckForTrimData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Trim_List");

                        if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("BuyOut_List");

                    }
                }
                else if (ThePhaseManagerCode == "171")
                {
                    checkBox1.Checked = true; //remove customer info

                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                    }

                    if (DBReader.CheckForDeckingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Decking_Panel_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                }
                else if (ThePhaseManagerCode == "501" || ThePhaseManagerCode == "901")
                {
                    if (DBReader.CheckForTUPaintData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("TouchUp Paint");

                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Main_Assembly_List_1");

                        if (DBReader.CheckForAssmData_ML2(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                            clbReportTypes.Items.Add("Main_Assembly_List_2");

                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                        clbReportTypes.Items.Add("Material_List");
                        clbReportTypes.Items.Add("Secondary_Parts_List");
                    }

                    if (DBReader.CheckForSheetingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Sheeting_Panel_List");

                    if (DBReader.CheckForTrimData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Trim_List");

                    if (DBReader.CheckForCFData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Cold_Formed_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                    if (DBReader.CheckForDeckingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Decking_Panel_List");

                    if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");
                    else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");

                }
                else if (ThePhaseManagerCode == "131")
                {
                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Main_Assembly_List_1");
                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                        clbReportTypes.Items.Add("Material_List");
                        clbReportTypes.Items.Add("Secondary_Parts_List");
                    }

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                    if (DBReader.CheckForCFData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Cold_Formed_List");

                    if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");
                    else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");

                }
                else if (ThePhaseManagerCode == "001")
                {
                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Main_Assembly_List_1");
                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                        clbReportTypes.Items.Add("Material_List");
                    }

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                    if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");
                    else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Paint_And_Finish_Details");

                }
                else if (ThePhaseManagerCode == "201" || ThePhaseManagerCode == "241" || ThePhaseManagerCode == "251" || ThePhaseManagerCode == "291")
                {
                    if (ThePhaseManagerCode == "241" || ThePhaseManagerCode == "251" || ThePhaseManagerCode == "291")
                        checkBox1.Checked = true; //remove customer info


                    if (DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Assembly_Part_List");
                        clbReportTypes.Items.Add("Shipping_List");
                        clbReportTypes.Items.Add("Material_List");
                    }

                    if (DBReader.CheckForSheetingData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Sheeting_Panel_List");

                    if (DBReader.CheckForTrimData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Trim_List");

                    if (DBReader.CheckForCFData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("Cold_Formed_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                }

                //<< LOUVER >>
                if (DBReader.CheckForLouverData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                {
                    clbReportTypes.Items.Clear();
                    clbReportTypes.Items.Add("Louver_BOM");
                    clbReportTypes.Items.Add("Assembly_Part_List");
                    clbReportTypes.Items.Add("Shipping_List");
                    clbReportTypes.Items.Add("Material_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");
                }

                //<< 300RV >>
                if (DBReader.CheckFor300RVData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                {
                    clbReportTypes.Items.Clear();
                    clbReportTypes.Items.Add("300RV_BOM");
                    clbReportTypes.Items.Add("Assembly_Part_List");
                    clbReportTypes.Items.Add("Shipping_List");
                    clbReportTypes.Items.Add("Material_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");

                }

                //<< 600RV >>
                if (DBReader.CheckFor600RVData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                {
                    clbReportTypes.Items.Clear();
                    clbReportTypes.Items.Add("600RV_BOM");
                    clbReportTypes.Items.Add("Assembly_Part_List");
                    clbReportTypes.Items.Add("Shipping_List");
                    clbReportTypes.Items.Add("Material_List");

                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                        clbReportTypes.Items.Add("BuyOut_List");
                }

                if (int.Parse(PhaseRevID_Switched) > 0)
                {
                    if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked) ||
                        DBReader.CheckForAssmData(PhaseId, PhaseRevID_Switched, PPC_PhaseRev, CheckBox_CurrentRev.Checked))
                    {
                        clbReportTypes.Items.Add("Revision_Report");
                    }
                }

                //if (clbReportTypes.Items.Count > 0)
                //    clbReportTypes.Items.Add("Grouped_Assembly_List");

                clbReportTypes.Sorted = true;

            }

            //if (Directory.Exists(AssmFolder))
            //    clbReportTypes.Items.Add("Assembly Drawings");

            //if (Directory.Exists(PartFolder))
            //    clbReportTypes.Items.Add("Parts Drawings");

            //if (Directory.Exists(NCFolder))
            //    clbReportTypes.Items.Add("NC Files");

            //if (Directory.Exists(TeklaModel))
            //    clbReportTypes.Items.Add("Tekla Model");


            //clbReportTypes.Sorted = true;

            if (clbReportTypes.Items.Count > 0)
            { btnCreate.Enabled = true; label3.Visible = false; }
            else
            { btnCreate.Enabled = false; label3.Visible = true; }

        }

        private void statusfolderloc_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe", TheLocalFolder);
        }

        private void btnHrIdentifier_Click(object sender, EventArgs e)
        {
            Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();

            bool success = false;

            try
            {
                this.TopMost = false;
                SplashScreen NewSplash = new SplashScreen();
                NewSplash.StartPosition = FormStartPosition.Manual;
                NewSplash.Location = new Point(this.Location.X - 15, this.Location.Y + 130);
                NewSplash.Opacity = 0;
                NewSplash.timerLabel = "HR Identifier report creation started";
                NewSplash.Show();
                Cart.FormShow(NewSplash);


                string[] splitJobId = PhaseId.Split(new char[] { '-' });
                TheLocalFolder = Cart.BOMLocalFolder + "\\" + splitJobId[1] + "\\" + splitJobId[2] + "\\" + splitJobId[3] + "\\R" + PhaseRevID_Switched;      //+ "-" + splitJobId[0]


                if (!Directory.Exists(TheLocalFolder))
                    Directory.CreateDirectory(TheLocalFolder);


                string theErgFileWithVersionNo = "ERG_1.xls";
                File.Copy(Cart.BOMMasterFileName_Server + "\\" + theErgFileWithVersionNo, Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo, true);


                Cart.BOMMasterFileName = Cart.theRoamingFolderPath + "\\" + theErgFileWithVersionNo;


                if (ExcelRelated.WriteToExcelGroupedAssm(Cart.XlApp, PhaseId, PhaseRevID_Switched))
                {
                    statusfolderloc.Visible = true;

                    if (PassStringArray != null)
                    {
                        PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                        newArg.SelectedString = "DONE";
                        newArg.StatusString = TheLocalFolder;
                        PassStringArray(null, newArg);
                        Application.DoEvents();
                    }
                }
                

                Cart.XlApp.Workbooks.Close();
                Cart.XlApp.Quit();
                ReleaseObject(Cart.XlApp);

            }

            catch (Exception ex) 
            {
                KryptonMessageBox.Show("Error:" + ex.Message);
                Cart.XlApp.Workbooks.Close();
                Cart.XlApp.Quit();
                ReleaseObject(Cart.XlApp);
            }
        }
    }
}
