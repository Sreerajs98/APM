using AppCode;
using ComponentFactory.Krypton.Toolkit;
using DBClasses;
using APM.AllForms;
using MyExcelClass;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics.Contracts;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Windows.Forms;
using System.ComponentModel;
using System.Security.Cryptography;
using System.Net.NetworkInformation;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Runtime.ConstrainedExecution;
using static System.ComponentModel.Design.ObjectSelectorEditor;

namespace APM
{
    public partial class TheContainer : MetroFramework.Forms.MetroForm
    {
        public bool IsEngineeringAccess = false;
        public bool IsPPDAccess = false;

        public bool IsReleasedPhase = false;
        public Point ThisLocation = new Point(0, 0);

        SplashScreen NewSplash = new SplashScreen();
        bool IsDataLoading = false;

        AssemblyPartList mAssmform = new AssemblyPartList();
        BuyOutList mBOform = new BuyOutList();
        PaintFinish mPfform = new PaintFinish();
        TouchUp mTUform = new TouchUp();
        SheetingData mShtform = new SheetingData();
        FASViewer mFasform = new FASViewer();

        public bool IsButtonReleaseEnabled = false;
        public bool PrevPPDReleased = true;

        #region FORM MOVE

        public const int WM_NCLBUTTONDOWN = 0xA1;
        public const int HT_CAPTION = 0x2;

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern int SendMessage(IntPtr hWnd, int Msg, int wParam, int lParam);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern bool ReleaseCapture();

        private void pictureBox1_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, HT_CAPTION, 0);
            }
        }

        #endregion

        private string userIni = "";
        [Description("User Initial")]
        public string UserIni
        {
            get { return userIni; }
            set { userIni = value; }
        }


        private string userLogin = "";
        [Description("User Login")]
        public string UserLogin
        {
            get { return userLogin; }
            set { userLogin = value; }
        }


        private int userID = 0;
        [Description("User ID")]
        public int UserID
        {
            get { return userID; }
            set { userID = value; }
        }


        private string userFullName = "";
        [Description("User Full Name")]
        public string UserFullName
        {
            get { return userFullName; }
            set { userFullName = value; }
        }


        private int deptID = 0;
        [Description("Dept ID")]
        public int DeptID
        {
            get { return deptID; }
            set { deptID = value; }
        }

        public TheContainer(Size NewSize, string TheDBInstance)
        {
            this.Opacity = 0;
            Application.DoEvents();
            this.Size = NewSize;


            NewSplash.StartPosition = FormStartPosition.CenterScreen;
            NewSplash.Opacity = 0;
            NewSplash.timerLabel = "Welcome";
            NewSplash.Show();
            Cart.FormShow(NewSplash);


            InitializeComponent();

            Cart.TheDBInstance = TheDBInstance;
            DBClasses.SqlServerDB.setInstance(Cart.TheDBInstance);
            if (TheDBInstance == "DEV") splitContainer1.Panel2.BackColor = Color.DarkGray;

            Cart.AllShopBONames.Add("NUT");
            Cart.AllShopBONames.Add("HS WASHER");
            Cart.AllShopBONames.Add("WASHER");

            backgroundWorker1.RunWorkerAsync();

            MainForm.MainPassStringArray += new PrmDelegates.ePrmCustomHandler(MainForm_MainPassStringArray);

        }

        private void TheContainer_Load(object sender, EventArgs e)
        {
            if (ThisLocation == new Point(0, 0))
                ThisLocation = this.Location;


            //step-1 UNCOMMENT PPD
            //IsEngineeringAccess = false;
            //IsPPDAccess = true;


            //step-1 UNCOMMENT  ENGINEERING
            //IsEngineeringAccess = true;
            //IsPPDAccess = false;


            //step-1 UNCOMMENT FOR OTHERS
            //IsEngineeringAccess = false;
            //IsPPDAccess = false;


            NewSplash.timerLabel = "Welcome to BOM Viewer";
            Application.DoEvents();

            toolStrip1.Visible = false;
            toolStrip2.Visible = false;
            pictureBox7.Visible = false;
            pnlContainer.Height = pnlContainer.Height + 24;
            dgvPhaseData.Height = dgvPhaseData.Height + 24;


            btnFinReport.Visible = false;

            if (IsPPDAccess)
            {
                NewSplash.timerLabel = "Welcome to BOM Viewer";
                cb_PPDComp.Text = "PPD processed jobs";
            }
            else if (IsEngineeringAccess)
            {
                btnGlobalSearch.Visible = IsEngineeringAccess;
                btnChecker.Visible = IsEngineeringAccess;
                splitContainer1.Panel1Collapsed = IsEngineeringAccess;

                NewSplash.timerLabel = "Welcome to BOM Viewer";
                cb_PPDComp.Text = "Engineering released jobs";
            }

            //step-2
            string userLogin = UserLogin;

            //step-3
            //UserLogin = "paul.anto";        //"CN=Paul Anto,OU=Kochi,OU=India,OU=Domain Users,DC=acero,DC=ae"
            //UserLogin = "sharon.pk";        //"CN=Rajesh K,OU=Kannur,OU=India,OU=Domain Users,DC=acero,DC=ae"
            //UserLogin = "abhilash.kumar";   //"CN=Abhilashkumar Pankajakshan,OU=Engineering,OU=UAE,OU=Domain Users,DC=acero,DC=ae"
            //UserLogin = "aravind.r";        //"CN=Aravind Raveendran,OU=PMD,OU=UAE,OU=Domain Users,DC=acero,DC=ae"
            //UserLogin = "yasser.thabet";    //"CN=Engy Adel,OU=Egypt,OU=Domain Users,DC=acero,DC=ae"
            //UserLogin = "salma.nasser";
            //UserLogin = "aravind.r";
            UserLogin = "akhil.raj";
            //UserLogin = "nandheesh.n";
            //UserLogin = "wilson.tv";
            //UserLogin = "shailendra.a";
            //UserLogin = "abhirami.pm";
            //UserLogin = "lenson.y";
            //UserLogin = "shiju";
            //UserLogin = "jithin.nelson";
            //UserLogin = "sajeevan.venugopalan";

            if (UserLogin == "vaisakh.sr" || UserLogin == "akhil.raj" || UserLogin.ToLower().Trim() == "manivannan.r" || UserLogin == "abhirami.pm" ||
                UserLogin == "shiju" || UserLogin == "nandheesh.n" || UserLogin == "iyyappan.nataraj")
            { IsButtonReleaseEnabled = true; }


            AppCode.Cart.EmployeeData = DBClasses.DBReader.GetEmployeeDetails(UserLogin);
            Cart.CurrentUserLocation = AppCode.Cart.EmployeeData.Rows[0]["Location"].ToString().ToUpper().Trim();


            if (AppCode.Cart.EmployeeData.Rows.Count > 0) statusString.Visible = false;


            //internal
            //----------------------------------UNCOMMENT-----------------------------------------//
            //step-4
            //if (AppCode.Cart.EmployeeData.Rows.Count > 0)
            //{
            //    int EmpId = int.Parse(AppCode.Cart.EmployeeData.Rows[0]["EmpId"].ToString().Trim());
            //    Cart.CurrentUserEmpId = EmpId;
            //    Cart.CurrentUserFullName = AppCode.Cart.EmployeeData.Rows[0]["FirstName"].ToString().Trim() + " " + AppCode.Cart.EmployeeData.Rows[0]["LastName"].ToString().Trim();
            //    Cart.CurrentUserIni = AppCode.Cart.EmployeeData.Rows[0]["EmpInitial"].ToString().Trim();
            //    Cart.DepartmentID = int.Parse(AppCode.Cart.EmployeeData.Rows[0][5].ToString().Trim());
            //    tsUsername.Text = "User: " + Cart.CurrentUserFullName + " DEV";
            //    pnlContainer.Controls.Clear();
            //    Application.DoEvents();
            //}
            //----------------------------------------------------------------------------------//


            //----------------------------------COMMENT-----------------------------------------//
            //external
            //step-5
            //Cart.CurrentUserEmpId = UserID;
            //Cart.CurrentUserFullName = UserFullName;
            //Cart.CurrentUserIni = UserIni;
            //Cart.DepartmentID = deptID;
            //------------------------------------------------------------------------------------//            

            if (Cart.DepartmentID == 1209) kryptonButton1.Enabled = false;

            LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, "");

            Cart.FormHide(NewSplash);
            NewSplash.Hide();

            this.Opacity = 100;
            Application.DoEvents();
        }

        void MainForm_MainPassStringArray(object sender, PrmDelegates.ePrmCustomEventArg e)
        {
            try
            {
                if (e.SelectedString != null)
                {
                    if (e.SelectedString == "MainBack")
                    {
                        //LoadTheShtListForm();
                    }
                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            //
            ClearPhaseDataFromForm();
            pnlContainer.Controls.Clear();
            Application.DoEvents();
            LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, tbSearchBox.Text);
        }

        private void SrchBtn_Click(object sender, EventArgs e)
        {
            //
            ClearPhaseDataFromForm();
            pnlContainer.Controls.Clear();
            Application.DoEvents();
            LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, tbSearchBox.Text);
        }

        private void LoadTheMainForm(bool Released, bool IsEngineering, string ThejobScrch)
        {
            //------------------------------------------------------------------------------
            if (IsEngineering && !Released)
                Cart.AllPhaseData = DBClasses.DBReader.GetTheAllEngProcessingPhaseData(ThejobScrch);
            else if (IsEngineering && Released)
                Cart.AllPhaseData = DBClasses.DBReader.GetTheAllEngReleasedPhaseData(ThejobScrch);
            else if (!IsEngineering && !Released)
                Cart.AllPhaseData = DBClasses.DBReader.GetTheAllPPDProcessingPhaseData(ThejobScrch);
            else
                Cart.AllPhaseData = DBClasses.DBReader.GetTheAllPPDReleasedPhaseData(ThejobScrch);


            string CollectedJobNumbers = string.Empty;


            for (int i = 0; i < Cart.AllPhaseData.Rows.Count; i++)
            {
                string ThePhaseId = Cart.AllPhaseData.Rows[i][2].ToString();

                if (CollectedJobNumbers == "") 
                    CollectedJobNumbers = "'" + ThePhaseId + "'";
                else 
                    CollectedJobNumbers = CollectedJobNumbers + ",'" + ThePhaseId + "'";
            }

            if (CollectedJobNumbers == "") CollectedJobNumbers = "''";

            DataTable PIMPhaseData = DBClasses.DBReader.GetJobDataFromPIM(CollectedJobNumbers);

            for (int i = 0; i < Cart.AllPhaseData.Rows.Count; i++)
            {
                string ThePhaseId = Cart.AllPhaseData.Rows[i][2].ToString();

                DataRow[] foundRows = PIMPhaseData.Select("PhaseCode Like '" + ThePhaseId + "'");

                if (foundRows.Length > 0)
                {
                    string PhaseDesc = foundRows[0]["PhaseDesc"].ToString();
                    string PhaseStatus = foundRows[0]["PhaseStatusCode"].ToString();
                    string FinanceStatus = foundRows[0]["FinStatusCode"].ToString();
                    string ProjName = foundRows[0]["ProjectName"].ToString();
                    string CustomerName = foundRows[0]["Customer"].ToString();
                    string PMDEngName = foundRows[0]["PMDEng"].ToString();
                    string FICDate = foundRows[0]["ActionDate"].ToString();

                    Cart.AllPhaseData.Rows[i]["PhaseDesc"] = PhaseDesc;
                    Cart.AllPhaseData.Rows[i]["PhaseStatus"] = PhaseStatus;
                    Cart.AllPhaseData.Rows[i]["FinStatus"] = FinanceStatus + " [" + PhaseStatus + "]";
                    Cart.AllPhaseData.Rows[i]["ProjName"] = ProjName;
                    Cart.AllPhaseData.Rows[i]["Customer"] = CustomerName;
                    Cart.AllPhaseData.Rows[i]["PMDEngName"] = PMDEngName;
                    Cart.AllPhaseData.Rows[i]["FICDate"] = FICDate;
                }                
            }

            IsDataLoading = true;

            if (tbSearchBox.Text.Trim() != "")
            {
                DataView dv = new DataView(Cart.AllPhaseData);
                dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();
            }
            else
            {
                DataView dv = new DataView(Cart.AllPhaseData);
                dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();
            }

            IsDataLoading = false;

            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                if (col.Name.ToUpper() == "TASKID" || col.Name.ToUpper() == "TASKREVISION" || col.Name.ToUpper() == "FINSTATUS" || col.Name.ToUpper() == "FICDATE")
                {
                    if (col.Name.ToUpper() == "TASKREVISION")
                    {
                        col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.HeaderText = "Rev";
                        col.Width = 25;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    }
                    else if (col.Name.ToUpper() == "FINSTATUS")
                    {
                        col.HeaderText = "AJM sts";
                        //col.DefaultCellStyle.ForeColor = Color.SlateGray;
                        col.Width = 60;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                        //col.DefaultCellStyle.Font = new Font("Arial", 8, FontStyle.Regular);
                    }
                    else if (col.Name.ToUpper() == "FICDATE")
                    {
                        col.HeaderText = "FICDate";
                        //col.DefaultCellStyle.ForeColor = Color.SlateGray;
                        col.Width = 125;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                        //col.DefaultCellStyle.Font = new Font("Arial", 8, FontStyle.Regular);
                    }
                    else
                    {
                        col.HeaderText = "Phase ID";
                        col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.Width = 115;
                        //col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                        //col.DefaultCellStyle.Font = new Font("Arial", 8, FontStyle.Regular);
                    }
                    continue;
                }
                else
                {
                    col.Visible = false;
                }
            }
            
            dgvPhaseData.ClearSelection();


            //if (dgvPhaseData.Rows.Count > 0)
            //    dgvPhaseData.Select();
            //pnlContainer.Focus();
        }

        private static object[] AddIdenticalBldgData(int i, object[] AllData, string ThePhaseId)
        {
            string TheIdenticalBldgs = AllData[17].ToString();
            string[] SplitPhIDsCode = TheIdenticalBldgs.Split(new char[] { ',' });

            if (SplitPhIDsCode[0].ToString() != "")
            {
                AllData = Cart.AllPhaseData.Rows[i].ItemArray;

                string[] SplitPhIDs = ThePhaseId.Split(new char[] { '-' });

                foreach (string building in SplitPhIDsCode)
                {
                    string theBldg = building.Trim();

                    if (theBldg.Length == 1)
                        theBldg = "0" + theBldg.Trim();

                    string theNewBldgID = SplitPhIDs[0] + "-" + SplitPhIDs[1] + "-" + theBldg;
                    string theNewPhasId = SplitPhIDs[0] + "-" + SplitPhIDs[1] + "-" + theBldg + "-" + SplitPhIDs[3];
                    string thephKey = theBldg + "-" + SplitPhIDs[3];

                    AllData[1] = theNewBldgID;
                    AllData[2] = theNewPhasId;
                    AllData[4] = thephKey;
                    AllData[17] = SplitPhIDs[2];

                    Cart.AllPhaseData.Rows.Add(AllData);
                }
            }

            return AllData;
        }

        private void setPhaseRevData(int MaxRev)
        {
            DataTable dt = new DataTable();
            dt.Columns.Add("Rev");

            //lblPhaseRev.DataSource = null;

            object[] objects = new object[MaxRev];

            if (MaxRev > 0)
            {
                for (int i = 0; i <= MaxRev; i++)
                {
                    dt.Rows.Add(i);
                }
            }
            else
            {
                dt.Rows.Add(MaxRev);
            }

            DataView dv = dt.DefaultView;
            dv.Sort = "Rev DESC";

            lblPhaseRev.DataSource = dv.ToTable();
            lblPhaseRev.DisplayMember = "Rev";

        }

        private void ShowSeletedJobInfo()
        {
            if (IsDataLoading) return;

            ShowBlank();

            if (dgvPhaseData.SelectedRows.Count <= 0) return;

            try
            {

                string PhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string PhaseRevNo = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();
                string IdenticalBldg = dgvPhaseData.SelectedRows[0].Cells["identicalbldgs"].Value.ToString();

                IsDataLoading = true;
                lblPhaseID.Text = PhaseId;
                setPhaseRevData(int.Parse(PhaseRevNo));
                lblPhaseRev.Text = PhaseRevNo;
                IsDataLoading = false;

                //Show the preview file types based on the selected phaseid and revision.
                SetTheTypeOfPreviewFileType(PhaseId, PhaseRevNo);

                lblPhase.Text = dgvPhaseData.SelectedRows[0].Cells["PhaseDesc"].Value.ToString();
                lblProj.Text = dgvPhaseData.SelectedRows[0].Cells["ProjName"].Value.ToString();
                lblCustomer.Text = dgvPhaseData.SelectedRows[0].Cells["Customer"].Value.ToString();
                lblSplNote.Text = dgvPhaseData.SelectedRows[0].Cells["specialnotesforshop"].Value.ToString();
                lblReviNote.Text = dgvPhaseData.SelectedRows[0].Cells["taskrevisionnotes"].Value.ToString();
                tbPhaseTotWeight.Text = TheBOMTotalWeight(PhaseId, PhaseRevNo);

                //lblIdentical
                if (IdenticalBldg != "")
                {
                    lblIdentical.Visible = true;

                    if (IdenticalBldg != "-")
                        lblIdentical.Tag = IdenticalBldg;
                    else
                        lblIdentical.Tag = "";

                }
                else
                {
                    lblIdentical.Visible = false;
                    lblIdentical.Tag = "";
                }


                DataTable dt = DBClasses.DBReader.GetTheEmpDetails(dgvPhaseData.SelectedRows[0].Cells["PMDEngName"].Value.ToString());
                if (dt.Rows.Count > 0)
                    tbPMDEng.Text = dt.Rows[0]["FirstName"].ToString().Trim() + " (" + dgvPhaseData.SelectedRows[0].Cells["PMDEngName"].Value.ToString() + ")";


                DataTable UserTaskData = DBClasses.DBReader.GetTheSelectedUserTaskData(PhaseId, PhaseRevNo);
                if (UserTaskData.Rows.Count > 0)
                {
                    DataTable dtu = DBClasses.DBReader.GetTheEmpDetails(UserTaskData.Rows[0][9].ToString());
                    if (dtu.Rows.Count > 0)
                        tbDet.Text = dtu.Rows[0]["FirstName"].ToString().Trim() + " (" + UserTaskData.Rows[0][9].ToString() + ")" + " | " + UserTaskData.Rows[0][15].ToString() + " | " + UserTaskData.Rows[0][18].ToString();
                }

                //foreach (DataRow row in UserTaskData.Rows)
                //{
                //    object[] AllData = row.ItemArray;
                //    tbDet.Text = AllData[9].ToString() + " | " + AllData[15].ToString() + " | " + AllData[18].ToString();
                //    break;
                //}

                tbengRel.Text = "";
                tbPPDRel.Text = "";

                IsReleasedPhase = false;

                if (dgvPhaseData.SelectedRows[0].Cells["EngReleased_On"].Value.ToString() != "")
                {
                    DataTable dtd = DBClasses.DBReader.GetTheEmpDetails(dgvPhaseData.SelectedRows[0].Cells["EngReleased_by"].Value.ToString());

                    IsReleasedPhase = true;
                    tbengRel.Text = dtd.Rows[0]["FirstName"].ToString().Trim() + " (" + dgvPhaseData.SelectedRows[0].Cells["EngReleased_by"].Value.ToString() + ")" + " | " + DateTime.Parse(dgvPhaseData.SelectedRows[0].Cells["EngReleased_On"].Value.ToString()).ToString("dd-MMM-yy, H:mm");
                }
                else
                {
                    tbengRel.Text = "In Progress";
                }


                if (dgvPhaseData.SelectedRows[0].Cells["PPDReleased_On"].Value.ToString() != "")
                {
                    tbPPDRel.Text = dgvPhaseData.SelectedRows[0].Cells["PPDReleased_by"].Value.ToString() + " | " + DateTime.Parse(dgvPhaseData.SelectedRows[0].Cells["PPDReleased_On"].Value.ToString()).ToString("dd-MMM-yy, H:mm");
                    tbPPDRel.StateCommon.Content.Color1 = Color.Red;                  
                }
                else
                {
                    tbPPDRel.Text = "In Progress";
                    tbPPDRel.StateCommon.Content.Color1 = Color.ForestGreen;
                }

                tbPPDFICDate.Text = dgvPhaseData.SelectedRows[0].Cells["FICDate"].Value.ToString();
            }
            catch (Exception rp)
            {
                MessageBox.Show(rp.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void dgvPhaseData_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            ShowSeletedJobInfo();
        }

        private void SetTheTypeOfPreviewFileType(string PhaseId, string PhaseRevNo)
        {
            string[] splitPhaseId = PhaseId.Split(new char[] { '-' });
            string PhNumber = splitPhaseId[splitPhaseId.Length - 1].ToString().Trim();
            string ThePhaseManagerCode = Cart.GetTheBOMNumber(PhNumber);

            lbBomTypes.ClearSelected();
            lbBomTypes.Items.Clear();

            int PPC_PhaseRev = 0;

            //int TheAssmTot = DBReader.GetAssemblyTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int TheBuytTot = DBReader.GetBuyoutTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int TheTUPTot = DBReader.GetTUPTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int ThePaintMainTot = DBReader.GetPaintMainTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int ThePaintSubTot = DBReader.GetPaintSubTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int TheSurfMainTot = DBReader.GetPaintSurfMainTotalCount(PhaseId, int.Parse(PhaseRevNo));
            //int TheSurfSubTot = DBReader.GetPaintSurfSubTotalCount(PhaseId, int.Parse(PhaseRevNo));

            //int TotalQty = TheAssmTot + TheBuytTot + TheTUPTot + ThePaintMainTot + ThePaintSubTot + TheSurfMainTot + TheSurfSubTot;

            //lblBomT.Text = TotalQty.ToString();
            //toolTipTot.SetToolTip(lblBomT, "BOM: Rev" + PhaseRevNo + " Changes\n-----------------\nAssm: " + TheAssmTot.ToString()  
            //                            + "\nBO: " + TheBuytTot.ToString()
            //                            + "\nTUP: " + TheTUPTot.ToString()
            //                            + "\nPaint: " + ThePaintMainTot.ToString() 
            //                            + "\nPaint_sec: " + ThePaintSubTot.ToString() 
            //                            + "\nSurf: " + TheSurfMainTot.ToString()
            //                            + "\nSurf_sec: " + TheSurfSubTot.ToString());

            //string jobNum = splitPhaseId(0);
            //int DocAssmDwgTot = DBReader.GetPaintFASTotalCount()


            if (IsPPDAccess && int.Parse(PhaseRevNo) > 0)
            {
                PPC_PhaseRev = DBReader.Get_PPC_MaxPhaseRev(PhaseId, int.Parse(PhaseRevNo));

                if (PPC_PhaseRev >= int.Parse(PhaseRevNo))
                    PPC_PhaseRev = -1;

                if (PPC_PhaseRev == -1)
                    PrevPPDReleased = false;
                else
                    PrevPPDReleased = true;

            }

            if (ThePhaseManagerCode == "301")
            {
                //THIS HAS TO ENABLED - NOW REVISION REPORT IS NOT THERE FOR BUYOUT ITEMS
                //if (int.Parse(PhaseRevNo) > 0)
                //    lbBomTypes.Items.Add("0.Revision Report");

                if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("1.SBO List");
            }
            else if (ThePhaseManagerCode == "601" || ThePhaseManagerCode == "701")
            {
                if (DBReader.CheckForAssmData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("0.Skid BOM");
            }
            else if (ThePhaseManagerCode == "191")
            {
                if (DBReader.CheckForTUPaintData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("0.TouchUp Paint");
            }
            else
            {
                if (ThePhaseManagerCode == "501" || ThePhaseManagerCode == "901")
                {
                    if (DBReader.CheckForTUPaintData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                        lbBomTypes.Items.Add("0.TouchUp Paint");
                }

                if (int.Parse(PhaseRevNo) > 0)
                    lbBomTypes.Items.Add("0.Revision Report");

                if (DBReader.CheckForAssmData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                {
                    lbBomTypes.Items.Add("1.Assembly Shipping List"); 
                    lbBomTypes.Items.Add("2.Assembly Part List"); //
                }

                if (DBReader.CheckForBuyoutData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("3.Buyout List");


                if (DBReader.CheckForDeckingData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("4.Sheeting/Decking/Trim List");
                else if (DBReader.CheckForSheetingData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("4.Sheeting/Decking/Trim List");
                else if (DBReader.CheckForTrimData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("4.Sheeting/Decking/Trim List");


                if (DBReader.CheckForPaintFinishData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("5.Paint Finish List");
                else if (DBReader.CheckForPaintFinishData_Sec(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("5.Paint Finish List");


                if (DBReader.CheckForLouverData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))     //confirmed with Arunjunai that in same phase (one) >> louver/300rv/600rv will not come.
                    lbBomTypes.Items.Add("6.Louver BOM");
                else if (DBReader.CheckFor300RVData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("6.300 RV BOM");
                else if (DBReader.CheckFor600RVData(PhaseId, PhaseRevNo, PPC_PhaseRev, IsPPDAccess))
                    lbBomTypes.Items.Add("6.600 RV BOM");
                //else
                //lbBomTypes.Items.Add("2.Assembly Part List");


                string[] splitJobId = PhaseId.Split(new char[] { '-' });
                string theIFCJobName = splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + ".ifc";

                //string theJobFolder = Cart.theFasBaseFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + "\\" + splitJobId[3] + "\\R" + PhaseRevNo;
                //string AssmFolder = theJobFolder + "\\Assembly Drawings";
                //string PartFolder = theJobFolder + "\\Parts Drawings";
                string IFCFIleLoc = Cart.theIFCBaseFolder + "\\" + theIFCJobName;

                //if (Directory.Exists(AssmFolder))
                //    lbBomTypes.Items.Add("7.Assembly Drawings");

                //if (Directory.Exists(PartFolder))
                //    lbBomTypes.Items.Add("8.Part Drawings");

                if (Cart.TheDBInstance != "DEV")
                {
                    if (IsPPDAccess && File.Exists(IFCFIleLoc)) lbBomTypes.Items.Add("8.IFC Model");
                }


                lbBomTypes.Sorted = true;
            }
        }
        private void ClearPhaseDataFromForm()
        {
            ShowBlank();

            IsDataLoading = true;

            lblPhaseID.Text = "";
            lblPhaseRev.DataSource = null;
            lblPhaseRev.SelectedIndex = -1;

            lbBomTypes.ClearSelected();
            lbBomTypes.Items.Clear();

            lblPhase.Text = "";
            lblProj.Text = "";
            lblCustomer.Text = "";

            tbengRel.Text = "";
            tbPPDRel.Text = "";
            tbDet.Text = "";

            IsDataLoading = false;

        }
        private string TheBOMTotalWeight(string PhaseId, string PhaseRevId)
        {
            string TheResult = string.Empty;

            DataTable TheBomWtValues = DBClasses.DBReader.BOMWeightForSelectedPhase(PhaseId, int.Parse(PhaseRevId));

            double TheBomRowWtSum = 0;
            foreach (DataRow row in TheBomWtValues.Rows)
            {
                double TheBomRowWt = double.Parse(row["TOTWT"].ToString()); // / 1000
                TheBomRowWtSum = TheBomRowWtSum + TheBomRowWt;
            }

            TheResult = Math.Round(TheBomRowWtSum, 2).ToString();

            return TheResult;
        }

        private void ShowBlank()
        {
            foreach (Control ctrl in pnlContainer.Controls)
            {
                ctrl.Hide();
            }
        }
        private void ShowSheetingBOM()
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                if (!Cart.isSheetingListAvailable("SheetingData", pnlContainer, ref mShtform))
                {
                    mShtform.ThePhaseId = thePhaseId;
                    mShtform.ThePhaseRev = thePhaseRevId;
                    mShtform.MainPhaseRevId = MainPhaseRevId;

                    mShtform.TopLevel = false;
                    mShtform.FormBorderStyle = FormBorderStyle.None;
                    mShtform.Dock = DockStyle.Fill;
                    mShtform.Show();
                    mShtform.AfterLoading();
                    pnlContainer.Controls.Add(mShtform);
                }
                else
                {
                    mShtform.ThePhaseId = thePhaseId;
                    mShtform.ThePhaseRev = thePhaseRevId;
                    mShtform.MainPhaseRevId = MainPhaseRevId;

                    mShtform.AfterLoading();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowPaintBOM()
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                if (!Cart.isPaintListAvailable("PaintFinish", pnlContainer, ref mPfform))
                {
                    mPfform.ThePhaseId = thePhaseId;
                    mPfform.ThePhaseRev = thePhaseRevId;
                    mPfform.MainPhaseRevId = MainPhaseRevId;

                    mPfform.TopLevel = false;
                    mPfform.FormBorderStyle = FormBorderStyle.None;
                    mPfform.Dock = DockStyle.Fill;
                    mPfform.Show();
                    mPfform.AfterLoading();
                    pnlContainer.Controls.Add(mPfform);
                }
                else
                {
                    mPfform.ThePhaseId = thePhaseId;
                    mPfform.ThePhaseRev = thePhaseRevId;
                    mPfform.MainPhaseRevId = MainPhaseRevId;

                    mPfform.AfterLoading();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowFASFiles(string filetype)
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                if (!Cart.isFASFormAvailable("FASViewer", pnlContainer, ref mFasform))
                {
                    mFasform.ThePhaseId = lblPhaseID.Text;
                    mFasform.ThePhaseRev = lblPhaseRev.Text;

                    mFasform.TopLevel = false;
                    mFasform.FormBorderStyle = FormBorderStyle.None;
                    mFasform.Dock = DockStyle.Fill;
                    mFasform.Show();
                    mFasform.TheFileType = filetype;
                    mFasform.AfterLoading();
                    pnlContainer.Controls.Add(mFasform);
                }
                else //
                {

                    mFasform.ThePhaseId = lblPhaseID.Text;
                    mFasform.ThePhaseRev = lblPhaseRev.Text;

                    mFasform.TheFileType = filetype;
                    mFasform.AfterLoading();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowBuyOutBOM()
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                if (!Cart.isBuyoutListAvailable("BuyOutList", pnlContainer, ref mBOform))
                {
                    mBOform.ThePhaseId = thePhaseId;
                    mBOform.ThePhaseRev = thePhaseRevId;
                    mBOform.MainPhaseRevId = MainPhaseRevId;

                    mBOform.TopLevel = false;
                    mBOform.FormBorderStyle = FormBorderStyle.None;
                    mBOform.Dock = DockStyle.Fill;
                    mBOform.Show();
                    mBOform.AfterLoading();
                    pnlContainer.Controls.Add(mBOform);
                }
                else
                {
                    mBOform.ThePhaseId = thePhaseId;
                    mBOform.ThePhaseRev = thePhaseRevId;
                    mBOform.MainPhaseRevId = MainPhaseRevId;

                    mBOform.AfterLoading();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowAssemblyBOM(string BOMType)
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(thePhaseId, int.Parse(thePhaseRevId));
                Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(thePhaseId, int.Parse(thePhaseRevId));

                if (!Cart.isAssemblyPartListAvailable("AssemblyPartList", pnlContainer, ref mAssmform))
                {
                    mAssmform.ThePhaseId = thePhaseId;
                    mAssmform.ThePhaseRev = thePhaseRevId;
                    mAssmform.MainPhaseRevId = MainPhaseRevId;

                    mAssmform.IsEngineeringAccess = IsEngineeringAccess;
                    mAssmform.IsReleasedPhase = IsReleasedPhase;

                    mAssmform.TopLevel = false;
                    mAssmform.FormBorderStyle = FormBorderStyle.None;
                    mAssmform.Dock = DockStyle.Fill;
                    mAssmform.Show();
                    mAssmform.AfterLoading(BOMType);
                    pnlContainer.Controls.Add(mAssmform);
                }
                else
                {
                    mAssmform.ThePhaseId = thePhaseId;
                    mAssmform.ThePhaseRev = thePhaseRevId;
                    mAssmform.MainPhaseRevId = MainPhaseRevId;

                    mAssmform.AfterLoading(BOMType);
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowAssemblyBOM_Rev(string BOMType)
        {
            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();


                int PPC_PhaseRev = 0;
                string theReleaseAssmRevFilter = " ";
                string theReleasePartRevFilter = " ";
                string theReleaseBORevFilter = " ";


                if (int.Parse(thePhaseRevId) > 0)
                {
                    PPC_PhaseRev = DBReader.Get_PPC_MaxPhaseRev(thePhaseId, int.Parse(thePhaseRevId));

                    if (PPC_PhaseRev >= int.Parse(thePhaseRevId))
                        PPC_PhaseRev = 0;

                    if (PPC_PhaseRev <= int.Parse(thePhaseRevId) && int.Parse(thePhaseRevId) != 0 && PPC_PhaseRev != -1)
                    {
                        theReleaseAssmRevFilter = " and ASSMREVNO <= " + thePhaseRevId + " and ASSMREVNO > " + PPC_PhaseRev;
                        theReleasePartRevFilter = " and PARTREVNO <= " + thePhaseRevId + " and PARTREVNO > " + PPC_PhaseRev;
                        theReleaseBORevFilter = " and BOREVNO <= " + thePhaseRevId + " and BOREVNO > " + PPC_PhaseRev;
                    }
                    else if (PPC_PhaseRev <= int.Parse(thePhaseRevId) && int.Parse(thePhaseRevId) != 0 && PPC_PhaseRev == -1)
                    {
                        theReleaseAssmRevFilter = " and ASSMREVNO <= " + thePhaseRevId + " and ASSMREVNO > 0";
                        theReleasePartRevFilter = " and PARTREVNO <= " + thePhaseRevId + " and PARTREVNO > 0";
                        theReleaseBORevFilter = " and BOREVNO <= " + thePhaseRevId + " and BOREVNO > 0";
                    }
                }
                else
                {
                    theReleaseAssmRevFilter = " and ASSMREVNO = " + thePhaseRevId;
                    theReleasePartRevFilter = " and PARTREVNO = " + thePhaseRevId;
                    theReleaseBORevFilter = " and BOREVNO = " + thePhaseRevId;
                }

                Cart.AllAssemblyData = DBClasses.DBReader.nGetFullAssmData_Rev(thePhaseId, int.Parse(thePhaseRevId), theReleaseAssmRevFilter);
                Cart.AllAssemblyPartData = DBClasses.DBReader.nGetFullPartData_Rev(thePhaseId, int.Parse(thePhaseRevId), theReleasePartRevFilter);
                Cart.AllBuyoutData = DBClasses.DBReader.nGetFullBuyoutData_Rev(thePhaseId, int.Parse(thePhaseRevId), theReleaseBORevFilter);

                if (!Cart.isAssemblyPartListAvailable("AssemblyPartList", pnlContainer, ref mAssmform))
                {
                    mAssmform.ThePhaseId = thePhaseId;
                    mAssmform.ThePhaseRev = thePhaseRevId;
                    mAssmform.MainPhaseRevId = MainPhaseRevId;

                    mAssmform.IsEngineeringAccess = IsEngineeringAccess;
                    mAssmform.IsReleasedPhase = IsReleasedPhase;

                    mAssmform.TopLevel = false;
                    mAssmform.FormBorderStyle = FormBorderStyle.None;
                    mAssmform.Dock = DockStyle.Fill;
                    mAssmform.Show();
                    mAssmform.AfterLoading(BOMType);
                    pnlContainer.Controls.Add(mAssmform);
                }
                else
                {
                    mAssmform.ThePhaseId = thePhaseId;
                    mAssmform.ThePhaseRev = thePhaseRevId;
                    mAssmform.MainPhaseRevId = MainPhaseRevId;

                    mAssmform.AfterLoading(BOMType);
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowTUPaintBOM()
        {

            try
            {
                string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                string thePhaseRevId = lblPhaseRev.Text;
                string MainPhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

                if (!Cart.isTUPaintAvailable("TouchUp", pnlContainer, ref mTUform))
                {
                    mTUform.ThePhaseId = thePhaseId;
                    mTUform.ThePhaseRev = thePhaseRevId;
                    mTUform.MainPhaseRevId = MainPhaseRevId;

                    mTUform.TopLevel = false;
                    mTUform.FormBorderStyle = FormBorderStyle.None;
                    mTUform.Dock = DockStyle.Fill;
                    mTUform.Show();
                    mTUform.AfterLoading();
                    pnlContainer.Controls.Add(mTUform);
                }
                else
                {
                    mTUform.ThePhaseId = thePhaseId;
                    mTUform.ThePhaseRev = thePhaseRevId;
                    mTUform.MainPhaseRevId = MainPhaseRevId;

                    mTUform.AfterLoading();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void PreviewTypeSelection()
        {
            try
            {
                if (lbBomTypes.SelectedItems.Count == 1)
                {
                    //if (!File.Exists(Cart.AreddoLocalPath + "\\AceroA.png"))
                    //    Cart.RoboFileCopy("\"" + Cart.AreddoServerPath + "\"", "\"" + Cart.AreddoLocalPath + "\"", "AceroA.png");

                    if (lbBomTypes.SelectedItem.ToString() == "0.Revision Report")
                        ShowAssemblyBOM_Rev(lbBomTypes.SelectedItem.ToString());

                    else if (lbBomTypes.SelectedItem.ToString() == "3.Buyout List" || lbBomTypes.SelectedItem.ToString() == "1.SBO List")
                        ShowBuyOutBOM();

                    else if (lbBomTypes.SelectedItem.ToString() == "4.Sheeting/Decking/Trim List")
                        ShowSheetingBOM();

                    else if (lbBomTypes.SelectedItem.ToString() == "5.Paint Finish List")
                        ShowPaintBOM();

                    else if (lbBomTypes.SelectedItem.ToString() == "0.TouchUp Paint")
                        ShowTUPaintBOM();

                    else if (lbBomTypes.SelectedItem.ToString() == "8.IFC Model")
                        ShowFASFiles(lbBomTypes.SelectedItem.ToString());

                    //else if (lbBomTypes.SelectedItem.ToString() == "7.Assembly Drawings" || lbBomTypes.SelectedItem.ToString() == "8.Part Drawings" ||
                    //         lbBomTypes.SelectedItem.ToString() == "9.IFC Model")
                    //    ShowFASFiles(lbBomTypes.SelectedItem.ToString());

                    else
                        ShowAssemblyBOM(lbBomTypes.SelectedItem.ToString());
                }
                else
                {
                    ShowBlank();
                }
            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void lbBomTypes_SelectedIndexChanged(object sender, EventArgs e)
        {
            PreviewTypeSelection();
        }

        private void tbSearchBox_TextChanged(object sender, EventArgs e)
        {
            IsDataLoading = true;

            if (tbSearchBox.Text == "")
                LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, "");
            else if (tbSearchBox.Text.Length < 3)
            {
                DataView dv = new DataView(Cart.AllPhaseData);
                dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                //dv.Sort = "PHASEIDKEY DESC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();

                ClearPhaseDataFromForm();
            }
            else
            {
                LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, tbSearchBox.Text);
            }

            IsDataLoading = false;
        }
        private void dgvPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            if (dgvPhaseData.Rows[e.RowIndex].Cells["identicalbldgs"].Value.ToString() == "-")
                dgvPhaseData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.LemonChiffon;

            else if (dgvPhaseData.Rows[e.RowIndex].Cells["identicalbldgs"].Value.ToString() != "")
                dgvPhaseData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.PaleGoldenrod;

            //if (dgvPhaseData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvPhaseData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }
        private void lblPhaseRev_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (IsDataLoading) return;

            SetTheTypeOfPreviewFileType(lblPhaseID.Text, lblPhaseRev.Text);

            PreviewTypeSelection();

            string PhaseRevNo = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

            if (PhaseRevNo == lblPhaseRev.Text)
            {
                lblPhaseID.ForeColor = Color.Firebrick;
                tbPhaseTotWeight.StateCommon.Content.Color1 = Color.Brown;
            }
            else
            {
                lblPhaseID.ForeColor = Color.Gray;
                tbPhaseTotWeight.StateCommon.Content.Color1 = Color.Gray;
            }


            tbPhaseTotWeight.Text = TheBOMTotalWeight(lblPhaseID.Text, lblPhaseRev.Text);

            FAS.TheContainer FasSys = new FAS.TheContainer(pnlContainer.Size, Cart.TheDBInstance);

            if (Cart.isFASAvailable("TheContainer", pnlContainer, ref FasSys))
                FasSys.ShowTheCurrentTaskDataInTree(lblPhaseID.Text, lblPhaseRev.Text);

        }
        private void kryptonButton1_Click(object sender, EventArgs e)
        {
            if (lblPhaseID.Text == "" || lblPhaseID.Text == "phase") return;

            PreviewTypeSelection();

            KryptonButton btn = (KryptonButton)sender;

            int xVal = ThisLocation.X + btn.Location.X + btn.Width + 15;
            int yVal = ThisLocation.Y + btn.Location.Y - 140;

            this.Enabled = false;
            XLReports XlRp = new XLReports();
            XlRp.TopMost = true;
            XlRp.IsPPD = IsPPDAccess;
            XlRp.IsENG = IsEngineeringAccess;
            XlRp.PhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
            XlRp.PhaseRevId = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();
            XlRp.PhaseRevID_Switched = lblPhaseRev.Text;
            XlRp.CustomerName = dgvPhaseData.SelectedRows[0].Cells["Customer"].Value.ToString();
            XlRp.Location = new System.Drawing.Point(xVal, yVal);   //- (SmEd.Width / 2)+ (SmEd.Height)
            

            if (cb_PPDComp.Checked )
                XlRp.IsPPC = false;
            else
                XlRp.IsPPC = PrevPPDReleased;


            XlRp.ShowDialog();
            this.Enabled = true;
        }
        private void backgroundWorker1_DoWork(object sender, System.ComponentModel.DoWorkEventArgs e)
        {
            Cart.XlApp = new Microsoft.Office.Interop.Excel.Application();
        }
        private void TheContainer_FormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                Cart.XlApp.Quit();
                Cart.ReleaseObject(Cart.XlApp);
            }
            catch
            { }
        }
        private void dgvPhaseData_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                DataGridView.HitTestInfo info = dgvPhaseData.HitTest(e.X, e.Y);

                if (info.RowIndex != -1)
                {
                    dgvPhaseData.Rows[info.RowIndex].Selected = true;

                    //string IdenticalBldg = dgvPhaseData.SelectedRows[0].Cells["identicalbldgs"].Value.ToString();

                    if (!IsButtonReleaseEnabled )
                        dgvPhaseData.ContextMenuStrip = null;
                    else if (IsPPDAccess && !cb_PPDComp.Checked) //&& IdenticalBldg != "-"
                        dgvPhaseData.ContextMenuStrip = cmsReleasePPD;
                    else
                        dgvPhaseData.ContextMenuStrip = null;
                }
                else
                {
                    dgvPhaseData.ContextMenuStrip = null;
                }
            }
            else
            {
                dgvPhaseData.ContextMenuStrip = null;
            }

            //
            ShowSeletedJobInfo();
        }
        private void cb_PPDComp_CheckedChanged(object sender, EventArgs e)
        {
            ClearPhaseDataFromForm();
            pnlContainer.Controls.Clear();
            Application.DoEvents();

            if (IsPPDAccess) btnFinReport.Visible = cb_PPDComp.Checked;

            LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, tbSearchBox.Text);

        }
        private void tsmEngRelease_Click(object sender, EventArgs e)
        {
            //if (dgvPhaseData.SelectedRows.Count > 0)
            //{
            //    string PhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
            //    int PhaseRevNo = int.Parse(dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString());

            //    DialogResult dr = MessageBox.Show("Do you want to release the selected phase\n\n" + PhaseId + "-" + PhaseRevNo,
            //                           "RELEASE to PPD!", MessageBoxButtons.YesNo, MessageBoxIcon.Information);

            //    if (dr == DialogResult.Yes)
            //    {
            //        if (ReleaseTheSelectedPhaseData(PhaseId, PhaseRevNo, "EDC"))
            //        {
            //            cb_PPDComp_CheckedChanged(new object(), new EventArgs());
            //            EmailNotification(PhaseId, PhaseRevNo, "EDC");
            //        }
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Invalid selection !", "Invalid selection !", MessageBoxButtons.OK, MessageBoxIcon.Error);
            //}
        }
        private void tsmRelease_Click(object sender, EventArgs e)
        {
            if (dgvPhaseData.SelectedRows.Count > 0)
            {
                string PhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
                int PhaseRevNo = int.Parse(dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString());
                string BomWt = tbPhaseTotWeight.Text;
                string TheProj = lblProj.Text;
                string ThePhDesc = lblPhase.Text;
                string TheStatus = dgvPhaseData.SelectedRows[0].Cells["FinStatus"].Value.ToString();

                string IdenticalBldg = dgvPhaseData.SelectedRows[0].Cells["identicalbldgs"].Value.ToString();

                //string TheNoteForIdentical = "";
                //if (IdenticalBldg != "-" && IdenticalBldg != "")
                //    TheNoteForIdentical = " and its identical building(s) : " + IdenticalBldg;

                ReleaseMsg sN = new ReleaseMsg();
                sN.ThePhaseId = PhaseId;
                sN.ThePhaseRev = PhaseRevNo.ToString();
                sN.ThePhaseStatus = TheStatus;
                sN.ThePhaseWeight = BomWt;
                sN.ThePhaseIdenticals = IdenticalBldg;
                sN.TheReleaseRevNote = lblReviNote.Text;
                sN.ShowDialog();

                if (sN.isRelease)
                {
                    if (ReleaseTheSelectedPhaseData(PhaseId, PhaseRevNo, "PPC", IdenticalBldg))
                    {
                        if (sN.isMail)
                        {
                            EmailNotification(PhaseId, PhaseRevNo, "PPC", BomWt, TheProj, ThePhDesc, IdenticalBldg, sN.TheReleaseRevNote);
                        }

                        cb_PPDComp_CheckedChanged(new object(), new EventArgs());
                    }
                }
            }
            else
            {
                MessageBox.Show("Invalid selection !", "Invalid selection !", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool UploadToSHP_DB(string PhID, int PhRevID)
        {
            bool isSuccess = false;
            SplashScreen newSplash = new SplashScreen();
            newSplash.StartPosition = FormStartPosition.CenterScreen;
            newSplash.Show();

            try
            {
                newSplash.timerLabel = "Data sync is in process.., Please Wait";
                Application.DoEvents();

                string[] queries = new string[0];
                string[] oraqueries = new string[0];
                string[] delqueries = new string[0];

                newSplash.timerLabel = "Data sync is in process.., Apply Category info";
                newSplash.Hide();
                Application.DoEvents();

                //===============================================================
                // first delete existing same revision data (from all the tables)
                //===============================================================

                //done - need to check
                if (DBUpdate.DELETE_SAMEREV_FROM_SHP_DB(ref queries, PhID, PhRevID))
                {
                    newSplash.timerLabel = "Data sync is in process.., Uploading..";
                    Application.DoEvents();

                    //============================================
                    // upload the final data to the [SHP_DB]
                    //============================================
                    
                    //working here - need to check
                    //get the current revision data in a datatable.
                    //make a query to duplicate it for new db - pending...
                    //DataTable TempAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevID_Switched));
                    //DataTable TempAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevID_Switched));
                    //DataTable TempBuyoutData = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(PhaseRevID_Switched));
                    //DataTable TempPaintFinishData = DBClasses.DBReader.GetFullPaintData(PhaseId, int.Parse(PhaseRevID_Switched));

                    //DBUpdate.NewAssmTable(ref queries, mCart.assmOracleTable);
                    //DBUpdate.NewPartOraTable(ref queries, mCart.partOracleTable);
                    //DBUpdate.NewBuyOutOraTable(ref queries, ref oraqueries, mCart.buytOracleTable);
                    //DBUpdate.NewTouchUpPaintOraTable(ref queries, mCart.touchUpOracleTable);


                    #region GetIdenticalInfo
                    //--
                    #endregion

                    try
                    {
                        if (DBClasses.SqlServerDB.ExecuteTheQuery4(queries))
                        {
                            newSplash.timerLabel = "DONE";
                            Application.DoEvents();
                            System.Threading.Thread.Sleep(100);
                            isSuccess = true;
                        }
                        else
                        {
                            newSplash.timerLabel = "# ERROR # in Data sync.., PLEASE CHECK";
                            Application.DoEvents();
                            System.Threading.Thread.Sleep(100);
                            isSuccess = false;
                        }

                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.Message);
                    }
                }
                else
                {
                    newSplash.timerLabel = "# ERROR # in Delete_SameRev.., PLEASE CHECK";
                    Application.DoEvents();
                    System.Threading.Thread.Sleep(500);
                    isSuccess = false;
                }


                newSplash.Close();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                isSuccess = false;
                newSplash.Close();
            }

            return isSuccess;
        }

        private bool ReleaseTheSelectedPhaseData(string ThePhaseId, int ThePhaseRev, string DeptStatus, string TheIdenticalData)
        {
            bool isSuccess = false;

            string[] sqlQueries = new string[0];

            DataTable dtAllLowerRevisionData = DBClasses.DBReader.GetAllPhaseDataLowerRev_InEngg(ThePhaseId, ThePhaseRev);

            for (int i = 0; i < dtAllLowerRevisionData.Rows.Count; i++)
            {
                object value = dtAllLowerRevisionData.Rows[i][3];
                bool isReleased = value != DBNull.Value && Convert.ToBoolean(value);
                int tempPhaseRev = int.Parse(dtAllLowerRevisionData.Rows[i][2].ToString());

                if (!isReleased)
                {
                    //first this phase data has to be released.
                    PrepareReleaseQueries(ThePhaseId, tempPhaseRev, DeptStatus, ref isSuccess, ref sqlQueries);
                }
            }

            //For the Current Selected PhaseRevision
            PrepareReleaseQueries(ThePhaseId, ThePhaseRev, DeptStatus, ref isSuccess, ref sqlQueries);


            //now check in shipping table for all the lower revision job data, if not then copy all.
            DataTable dtAllLowerRevisionData_inShp = DBClasses.DBReader.GetAllPhaseDataLowerRev_InShip(ThePhaseId, ThePhaseRev);


            for (int i = 0; i < dtAllLowerRevisionData.Rows.Count; i++)
            {
                object value = dtAllLowerRevisionData.Rows[i][3];
                bool isReleased = value != DBNull.Value && Convert.ToBoolean(value);

                string tempPhaseId = dtAllLowerRevisionData.Rows[i][0].ToString();
                int tempPhaseRev = int.Parse(dtAllLowerRevisionData.Rows[i][2].ToString());


                DataRow[] foundRows = dtAllLowerRevisionData_inShp.Select("taskid Like '" + tempPhaseId + "' and taskrevision = " + tempPhaseRev); //

                if (foundRows.Length == 0)
                {
                    //not released all phase data has to be copied first.
                    DBClasses.DBInsert.Insert_PhaseData_Shp(ref sqlQueries, tempPhaseId, tempPhaseRev);
                    DBClasses.DBInsert.Insert_Assembly_Shp(ref sqlQueries, tempPhaseId, tempPhaseRev);
                    DBClasses.DBInsert.Insert_Parts_Shp(ref sqlQueries, tempPhaseId, tempPhaseRev);
                    DBClasses.DBInsert.Insert_Buyouts_Shp(ref sqlQueries, tempPhaseId, tempPhaseRev);
                    DBClasses.DBInsert.Insert_TUP_Shp(ref sqlQueries, tempPhaseId, tempPhaseRev);
                }
            }

            //For the Current Selected PhaseRevision
            DBClasses.DBInsert.Insert_PhaseData_Shp(ref sqlQueries, ThePhaseId, ThePhaseRev);
            DBClasses.DBInsert.Insert_Assembly_Shp(ref sqlQueries, ThePhaseId, ThePhaseRev);
            DBClasses.DBInsert.Insert_Parts_Shp(ref sqlQueries, ThePhaseId, ThePhaseRev);
            DBClasses.DBInsert.Insert_Buyouts_Shp(ref sqlQueries, ThePhaseId, ThePhaseRev);
            DBClasses.DBInsert.Insert_TUP_Shp(ref sqlQueries, ThePhaseId, ThePhaseRev);


            //removed - for identical also PPD will release the job's as per finance status approval.
            //
            //if (TheIdenticalData.Trim() != "")
            //{
            //    string[] SplitPhIDsCode = TheIdenticalData.Split(new char[] { ',' });

            //    if (SplitPhIDsCode[0] != "")
            //    {
            //        string[] SplitPhIDs = ThePhaseId.Split(new char[] { '-' });
            //        int PhNum = int.Parse(SplitPhIDs[3]);
            //        string PhStr = Cart.GetTheBOMNumber(PhNum.ToString());

            //        foreach (string building in SplitPhIDsCode)
            //        {
            //            string theBldg = building.Trim();
            //            if (theBldg.Length == 1) theBldg = "0" + theBldg.Trim();
            //            string TheNewPhaseID = SplitPhIDs[0] + "-" + SplitPhIDs[1] + "-" + theBldg + "-" + SplitPhIDs[3];

            //            if (DBClasses.DBUpdate.Update_PhaseRelease(ref sqlQueries, Cart.CurrentUserIni, TheNewPhaseID, ThePhaseRev, DeptStatus))
            //            {
            //                if (DBClasses.DBUpdate.Update_PartDataRelease(ref sqlQueries, Cart.CurrentUserIni, TheNewPhaseID, ThePhaseRev, DeptStatus))
            //                {
            //                    if (DBClasses.DBUpdate.Update_AssemblyDataRelease(ref sqlQueries, Cart.CurrentUserIni, TheNewPhaseID, ThePhaseRev, DeptStatus))
            //                    {
            //                        if (DBClasses.DBUpdate.Update_BuyoutDataRelease(ref sqlQueries, Cart.CurrentUserIni, TheNewPhaseID, ThePhaseRev, DeptStatus))
            //                        {
            //                            isSuccess = true;
            //                        }
            //                    }
            //                }
            //            }
            //        }
            //    }
            //}

            if (isSuccess)
            {
                if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
                {
                    if (DBClasses.SqlServerDB.ExecuteStoredProcedure4("Sp_SynchProductionRelease", ThePhaseId))
                    {
                        isSuccess = true;
                    }
                }
                else
                {
                    isSuccess = false;
                }
            }


            return isSuccess;
        }

        private static void PrepareReleaseQueries(string ThePhaseId, int ThePhaseRev, string DeptStatus, ref bool isSuccess, ref string[] sqlQueries)
        {
            if (DBClasses.DBUpdate.Update_PhaseRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev, DeptStatus))
            {
                if (DBClasses.DBUpdate.Update_PartDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev, DeptStatus))
                {
                    if (DBClasses.DBUpdate.Update_AssemblyDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev, DeptStatus))
                    {
                        if (DBClasses.DBUpdate.Update_BuyoutDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev, DeptStatus))
                        {
                            isSuccess = true;
                        }
                    }
                }
            }
        }

        private void EmailNotification(string ThePhaseId, int ThePhaseRev, string DeptStatus, string theBOMWt, string projName, string phaseDesc, string IdenticalBldg, string theEmailnote)
        {
            try
            {
                string[] SplitPhIDsCode = ThePhaseId.Split(new char[] { '-' });
                string ThePMDEngineer = "";
                string ThePMDUserEmail = "";

                string TheIdenticalHeader = "";
                string TheIdenticalNote = "";

                if (IdenticalBldg != "-" && IdenticalBldg != "")
                {
                    TheIdenticalNote = "<br>Identical Building Nos:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + IdenticalBldg;
                    TheIdenticalHeader = " (Identical)";
                }

                DataTable ACode = DBClasses.DBReader.GetJobAreaCodeAndJobCode(SplitPhIDsCode[1].ToString().Remove(0, 1));

                if (ACode.Rows.Count > 0)
                {
                    ThePMDEngineer = ACode.Rows[0]["EmpDetails"].ToString();

                    DataTable Dt003 = DBReader.GetTheEmpDetails(ThePMDEngineer);

                    if (Dt003.Rows.Count > 0)
                    {
                        ThePMDUserEmail = Dt003.Rows[0]["EmailId"].ToString().Trim();
                    }
                }

                string CurrentDateAndTime = DBClasses.DBReader.GetSqlDateTime("dd-MMM-yyyy HH:mm:ss");
                double ThPhaseWt = double.Parse(theBOMWt) / 1000;

                if (DeptStatus == "PPC")
                {
                    //string ThPrjDesc = lblProj.Text;
                    //string ThPhaseDesc = lblPhase.Text;

                    Cart.GetEmailIDsToSendEmail("PPD to PRD Release", ref APM.emailSender.toMailids, ref APM.emailSender.ccMailids);

                    APM.emailSender.mailSubject = "APM : " + ThePhaseId + TheIdenticalHeader + ", R" + ThePhaseRev.ToString() + " [RELEASED TO PRODUCTION]";
                    //APM.emailSender.toMailids = "vaisakh.sr@acero.ae;pramod.maharajan@acero.ae";
                    APM.emailSender.ccMailids = APM.emailSender.ccMailids + ";" + ThePMDUserEmail;
                    APM.emailSender.MailHeader = "APM Alert";
                    APM.emailSender.MailRecipient = "Dear All";
                    APM.emailSender.MailBody = "Please be informed that the following phase has been RELEASED TO PRODUCTION." +
                                        "<br><br>Phase Id:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + ThePhaseId +
                                        TheIdenticalNote +
                                        "<br>Revision:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + ThePhaseRev.ToString() +
                                        "<br>Project description:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + projName +
                                        "<br><br><br>Phase description:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + phaseDesc +
                                        "<br>Weight issued (MT):&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + ThPhaseWt.ToString() +
                                        "<br>Released to Production on:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + CurrentDateAndTime + ", " + Convert.ToDateTime(CurrentDateAndTime).DayOfWeek +
                                        "<br><br>_______________________________________________________________________________ <br>Note: <br><span style=\"color:red;\">" +
                                        theEmailnote +
                                        "</span><br>_______________________________________________________________________________";

                }
 
                APM.emailSender.sendbyOutlook();

                MessageBox.Show("Mail send Successfully" + " BOM Weight: " + ThPhaseWt + " T", "Mailing..!!", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch
            {
                MessageBox.Show("Error: eMail not send", "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void TheContainer_SizeChanged(object sender, EventArgs e)
        {
            ThisLocation = this.Location;
        }
        private void btnFinReport_Click(object sender, EventArgs e)
        {
            if (dgvPhaseData.SelectedRows.Count <= 0) return;

            FinanceReport Fr = new FinanceReport();
            Fr.PhaseId = lblPhaseID.Text;
            Fr.ShowDialog();
        }

        private void btnDocuments_Click(object sender, EventArgs e)
        {
            if (lblPhaseID.Text == "" || lblPhaseID.Text == "phase") return;

            lbBomTypes.ClearSelected();
            string PhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
            string PhaseRevNo = dgvPhaseData.SelectedRows[0].Cells["TASKREVISION"].Value.ToString();

            FAS.TheContainer FasSys = new FAS.TheContainer(pnlContainer.Size, Cart.TheDBInstance);

            if (!Cart.isFASAvailable("TheContainer", pnlContainer, ref FasSys))
            {
                pnlContainer.Controls.Clear();
                FasSys.UserLogin = UserLogin;
                FasSys.UserIni = Cart.CurrentUserIni;
                FasSys.UserID = Cart.CurrentUserEmpId;
                FasSys.UserFullName = Cart.CurrentUserFullName;

                if (Cart.DepartmentID == 1202 || Cart.DepartmentID == 9999 || Cart.DepartmentID == 1204) //internal - ENGINEERING MANAGERS // 
                {
                    FasSys.IsUploader = false;
                    FasSys.IsViewer = false;
                }
                else //external - OTHER DEPT USERS
                {
                    FasSys.IsUploader = false;
                    FasSys.IsViewer = true;  //only active files
                }

                FasSys.IsPPDViewer = true;

                FasSys.Dock = DockStyle.Fill;
                FasSys.TopLevel = false;
                FasSys.FormBorderStyle = FormBorderStyle.None;
                FasSys.ControlBox = false;
                FasSys.Show();

                FasSys.ShowTheCurrentTaskDataInTree(PhaseId, PhaseRevNo);

                pnlContainer.Controls.Add(FasSys);
                FasSys.Dock = DockStyle.Fill;
                Application.DoEvents();

            }
            else
            {
                FasSys.ShowTheCurrentTaskDataInTree(PhaseId, PhaseRevNo);
            }
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            if (lblIdentical.Text == "Identical Building: " + lblIdentical.Tag)
                lblIdentical.Text = "";
            else
                lblIdentical.Text = "Identical Building: " + lblIdentical.Tag;
        }

        private void lblIdentical_VisibleChanged(object sender, EventArgs e)
        {
            if (lblIdentical.Visible) timer1.Start();
            else timer1.Stop();
        }

        private void tbSearchBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                LoadTheMainForm(cb_PPDComp.Checked, IsEngineeringAccess, tbSearchBox.Text);
            }
        }

        private void btnMatReport_Click(object sender, EventArgs e)
        {
            MaterialList Mt = new MaterialList(this.Size, Cart.TheDBInstance);
            Mt.ShowDialog();
        }

        private void kryptonButton2_Click(object sender, EventArgs e)
        {
            if (Cart.CurrentUserIni == "") Cart.CurrentUserIni = UserLogin;

            //if (dgvPhaseData.SelectedRows.Count <= 0) return;
            if (cbNcrDept.SelectedItem == null)
            {
                MessageBox.Show("Please select NCR department (PPD / QC / ENG).", "NCR System", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string selectedDept = cbNcrDept.SelectedItem.ToString();
            NCRSys ncrr = new NCRSys(this.Size, Cart.TheDBInstance);

            ncrr.IsPPD = false;
            ncrr.IsQc = false;
            ncrr.IsEng = false;
            switch (selectedDept)
            {
                case "PPD":
                    ncrr.IsPPD = true;
                    break;

                case "QC":
                    ncrr.IsQc = true;
                    break;

                case "ENG":
                    ncrr.IsEng = true;
                    break;
            }
            //ncrr.PhaseId = lblPhaseID.Text;
            ncrr.ShowDialog();
        }
        private void btnGlobalSearch_Click(object sender, EventArgs e)
        {
            KryptonButton btn = (KryptonButton)sender;

            int xVal = ThisLocation.X + btn.Location.X + btn.Width + 275;
            int yVal = ThisLocation.Y + btn.Location.Y + 50;

            SearchTool sct = new SearchTool();
            sct.Location = new Point(xVal, yVal);
            sct.Show();

        }

        private void btnChecker_Click(object sender, EventArgs e)
        {
            if (lblPhaseID.Text == "" || lblPhaseID.Text == "phase") return;

            string thePhaseId = dgvPhaseData.SelectedRows[0].Cells["TASKID"].Value.ToString();
            string thePhaseRevId = lblPhaseRev.Text;

            KryptonButton btn = (KryptonButton)sender;

            int xVal = ThisLocation.X + btn.Location.X - 410;
            int yVal = ThisLocation.Y + btn.Location.Y + 60;

            DwgCheck dwgf = new DwgCheck();
            dwgf.thePhaseId = thePhaseId;
            dwgf.thePhaseRevId = thePhaseRevId;
            dwgf.Location = new Point(xVal, yVal);
            dwgf.ShowDialog();
        }
    }
}
