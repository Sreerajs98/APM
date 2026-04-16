using APM;
using APM.AllForms;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection.Emit;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace AppCode
{
    internal class Cart
    {
        public static string SrcDescription = "";
        public static string SrcPrefix = "";
        public static string SrcProfile = "";
        public static string SrcMaterial = "";
        public static string SrcFinish = "";
        public static string SrcColor = "";

        public static string TheDBInstance = "DEV";
        public static string TheNCRUploadPath = "\\\\abssrvarc\\ARCHIVE\\FAS_Bridge\\NCR System";
        public static string TheNCRDownloadPath = @"C:\InHouseApps\NCR_Downloads";

        //public static string TheEngUploadPath = "\\\\abssrvarc\\ARCHIVE\\FAS_Bridge";
        public static string TheEngUploadPath = "\\\\abssrvarc\\ARCHIVE\\FAS_Bridge\\NCR System\\Eng_Return_Files";

        //public static string TheBaseFasPath = "\\\\abssrvarc\\ARCHIVE\\FAS"; 
        public static string TheBaseFasPath = "\\\\abssrvarc\\ARCHIVE\\FAS\\NCR System\\Eng_Return_Files";


        public static Microsoft.Office.Interop.Excel.Application XlApp;
        public static List<string> AllShopBONames = new List<string>();
        public static string ThePimEstWt = "0";
        public static DataTable EmployeeData = new DataTable();

        public static int CurrentUserEmpId = 0;
        public static string CurrentUserFullName = "";
        public static string CurrentUserIni = "";
        public static string CurrentUserLocation = "";
        public static int DepartmentID = 0;

        public static DataTable XlFiles = new DataTable ();
        public static List<string> AllBOMName = new List<string>();
        public static string MySplkey = "b14ca5898a4e4133bbce2eg##BOM##@@";

        public static string IsTheDeveloper = "sreeraj.nair";

        public static string FinReportFolder = @"C:\InHouseApps\Finance Report";
        public static string FinReportFolder_Server = @"Y:\PDApplications_SetupFiles\Finance Report Templates\AEM";
        //public static string FinReportFolder_Server = @"D:\Office\Finance Report Template";

        public static string BOMLocalFolder = @"C:\InHouseApps\EngRel_Downloads";
        public static string MatLocalFolder = @"C:\InHouseApps\MatList_Downloads";

        public static string BOMMasterFileName = "";
        public static string BOMMasterRRFileName = "";
        public static string BOMMasterTUPFileName = "";
        public static string BOMMasterSKIDFileName = "";

        public static string theRoamingFolderPath = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData) + "\\Oreca_Apps";

        public static string AreddoLocalPath = @"C:\InHouseApps\Areddo";
        public static string AreddoServerPath = @"\\abssrvfs01\InHouseApps\Useful Tools\Areddo_portable";

        //public static string theFasBaseFolder = "C:\\InHouseApps\\Server";
        //public static string theIFCBaseFolder = "C:\\InHouseApps\\Server\\IFC";
        //public static string BOMMasterFileName_Server = @"C:\InHouseApps\BOM";
        public static string theFasBaseFolder = "\\\\abssrvfs01\\Eng_PM_PPD_Share\\eEngineering FASystem";
        public static string theIFCBaseFolder = "\\\\abssrvfs01\\Archive\\IFC";
        public static string BOMMasterFileName_Server = @"\\abssrvfs01\InHouseApps\PDApplications_SetupFiles\BOM Viewer"; 

        public static DataTable AllPhaseData = new DataTable();
        public static object[] SelectedPhaseData = new object[0];
        public static object[] SelectedPhaseUserData = new object[0];

        public static DataTable All_FIN_AssemblyData = new DataTable();
        public static DataTable All_FIN_AssemblyPartData = new DataTable();
        public static DataTable All_FIN_BuyoutData = new DataTable();
        public static DataTable All_FIN_PanelTrimData = new DataTable();
        public static DataTable Full_ReleasedBomData = new DataTable();


        public static DataTable AllAssemblyPartData = new DataTable();
        public static DataTable AllAssemblyData = new DataTable();
        public static DataTable AllAssemblyOverAll = new DataTable();

        public static DataTable AllBuyoutData = new DataTable();
        public static DataTable AllPanelCodeData = new DataTable();
        public static DataTable AllDeckingPanelData = new DataTable();

        public static DataTable AllPaintFinishData = new DataTable();
        public static DataTable AllPaintFinishDataSec = new DataTable();

        public static DataTable AllSurfaceTreatData_Pri = new DataTable();
        public static DataTable AllSurfaceTreatData_Sec = new DataTable();

        public static DataTable AllSlidingDoorData = new DataTable();
        public static DataTable AllTUPaintData = new DataTable();


        public static void GetEngineerNcrReleaseRecipientsByRegion(string region, string requestedDept, ref string toIDs, ref string ccIDs)
        {
            toIDs = "";
            ccIDs = "";

            if (string.IsNullOrWhiteSpace(region))
                return;

            string emailType = "";
            if (requestedDept == "QC")
                emailType = "ENG to QC NCR Release";
            else if (requestedDept == "PPD")
                emailType = "ENG to PPD NCR Release";
            else
                return;

            DataTable mailDt = DBClasses.DBReader.EmailIdForEngReleaseByRegion("1008", emailType, region);
            if (mailDt == null || mailDt.Rows.Count == 0)
                return;

            var comparer = StringComparer.OrdinalIgnoreCase;
            var toList = new List<string>();
            var ccList = new List<string>();

            foreach (DataRow row in mailDt.Rows)
            {
                string email = Convert.ToString(row["EmpEmailID"]).Trim();
                if (string.IsNullOrEmpty(email))
                    continue;

                bool isTo = false;
                bool isCc = false;


                if (mailDt.Columns["EmailTO"].DataType == typeof(bool))
                    isTo = row["EmailTO"] != DBNull.Value && (bool)row["EmailTO"];
                else
                    isTo = row["EmailTO"] != DBNull.Value && Convert.ToInt32(row["EmailTO"]) == 1;


                if (mailDt.Columns["EmailCC"].DataType == typeof(bool))
                    isCc = row["EmailCC"] != DBNull.Value && (bool)row["EmailCC"];
                else
                    isCc = row["EmailCC"] != DBNull.Value && Convert.ToInt32(row["EmailCC"]) == 1;

                if (isTo)
                {
                    if (!toList.Contains(email, comparer))
                        toList.Add(email);
                }

                if (isCc)
                {
                    if (!ccList.Contains(email, comparer) && !toList.Contains(email, comparer))
                        ccList.Add(email);
                }
            }

            toIDs = string.Join(";", toList);
            ccIDs = string.Join(";", ccList);
        }

        public static void GetNcrRequestEmailIDs(bool isQc, bool isPpd, ref string toIDs, ref string ccIDs)
        {
            // 1. Decide EmailType based on department
            string emailType = string.Empty;

            if (isQc)
                emailType = "QC to ENG NCR Req";
            else if (isPpd)
                emailType = "PPD to ENG NCR Req";
            else
                return;


            DataTable collectedEmailIDs = DBClasses.DBReader.EmailIdForRelease("1008", emailType);

            string tempTO = "";
            string tempCC = "";

            if (collectedEmailIDs.Rows.Count > 0)
            {
                foreach (DataRow drv in collectedEmailIDs.Rows)
                {
                    string empEmailID = drv["EmpEmailID"].ToString().Trim();
                    if (string.IsNullOrEmpty(empEmailID))
                        continue;

                    bool toEmailID = Convert.ToBoolean(drv["EmailTO"]);
                    bool ccEmailID = Convert.ToBoolean(drv["EmailCC"]);

                    if (toEmailID)
                    {
                        if (tempTO == "")
                            tempTO = empEmailID;
                        else
                            tempTO = tempTO + ";" + empEmailID;
                    }
                    else if (ccEmailID)
                    {
                        if (tempCC == "")
                            tempCC = empEmailID;
                        else
                            tempCC = tempCC + ";" + empEmailID;
                    }
                }
            }

            toIDs = tempTO;
            ccIDs = tempCC;
        }

        public static void GetEmailIDsToSendEmail(string EmailType, ref string toIDs, ref string ccIds)
        {
            DataTable CollectedEmailIDs = DBClasses.DBReader.EmailIdForRelease("1022", EmailType);

            string TempTO = "";
            string TempCC = "";

            if (CollectedEmailIDs.Rows.Count > 0)
            {
                foreach (DataRow drv in CollectedEmailIDs.Rows)
                {
                    object[] theVal = drv.ItemArray;
                    string EmpEmailID = drv["EmpEmailID"].ToString().Trim();
                    bool toEmailID = (bool)drv["EmailTO"];
                    bool ccEmailID = (bool)drv["EmailCC"];


                    if (toEmailID)
                    {
                        if (TempTO == "")
                            TempTO = EmpEmailID;
                        else
                            TempTO = TempTO + ";" + EmpEmailID;
                    }
                    else if (ccEmailID)
                    {
                        if (TempCC == "")
                            TempCC = EmpEmailID;
                        else
                            TempCC = TempCC + ";" + EmpEmailID;
                    }
                }

                toIDs = TempTO;
                ccIds = TempCC;
            }

        }

        public static void LoadAllBOMName()
        {
            AllBOMName.Clear();

            //string GetTheFileName = Prm_EncryptionDecryption.Prm_Pass.DecryptString(MySplkey, TheFileName);

            //FOR TEST @ HOME
            string GetTheFileName = @"C:\InHouseApps\BOM\BOMType.txt";


            using (StreamReader F = File.OpenText(GetTheFileName))
            {
                string s = F.ReadLine();

                while (s != null)
                {
                    AllBOMName.Add(s.ToUpper());
                    s = F.ReadLine();
                }
            }
        }

        public static string MakePersonSignature()
        {
            string result = "";

            CultureInfo cultureInfo = System.Threading.Thread.CurrentThread.CurrentCulture;
            TextInfo textInfo = cultureInfo.TextInfo;

            string user1 = EmployeeData.Rows[0]["FirstName"].ToString().Trim() + " " + EmployeeData.Rows[0]["LastName"].ToString().Trim();     //Full Name
            string user2 = EmployeeData.Rows[0]["Desig"].ToString().Trim();       //Designation
            string user3 = EmployeeData.Rows[0]["DepName"].ToString().Trim();     //Department.

            //result = user1 + "\n" + user2 + "\n" + user3;
            result = "Regards, <br>" + user1 + " <br>" + user2 + "&nbsp;[" + user3 + "]";

            return result;
        }

        public static bool IsDoubleValue(string givenValue)
        {
            bool isSuccess = false;

            try
            {
                double val = double.Parse(givenValue);
                isSuccess = true;
            }
            catch
            {
                isSuccess = false;
            }

            return isSuccess;
        }

        public static void FormShow(Form theForm)
        {

            for (double i = 25; i >= 0; i--)
            {
                double val = Math.Round(i / 25, 2);
                double val2 = 1 - val;
                theForm.Opacity = val2;
                Application.DoEvents();
                System.Threading.Thread.Sleep(1);
            }

        }

        public static void FormHide(Form theForm)
        {
            for (double i = 25; i >= 0; i--)
            {
                double val = Math.Round(i / 25, 2);
                theForm.Opacity = val;
                Application.DoEvents();
                System.Threading.Thread.Sleep(4);
            }
        }

        public static bool isAssemblyPartListAvailable(string formName, Control PnlControl, ref AssemblyPartList RForm)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (AssemblyPartList)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }
        public static bool isBuyoutListAvailable(string formName, Control PnlControl, ref BuyOutList RForm)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (BuyOutList)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }
        public static bool isFASFormAvailable(string formName, Control PnlControl, ref FASViewer RForm)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (FASViewer)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }

        public static bool isFASAvailable(string formName, Control PnlControl, ref FAS.TheContainer RForm)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (FAS.TheContainer)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }

        public static bool isTUPaintAvailable(string formName, Control PnlControl, ref TouchUp RForm)
        {
            bool isAvailble = false;

            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (TouchUp)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }
        public static bool isPaintListAvailable(string formName, Control PnlControl, ref PaintFinish RForm)
        {
            bool isAvailble = false;

            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (PaintFinish)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }
        public static bool isSheetingListAvailable(string formName, Control PnlControl, ref SheetingData RForm)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;

                    RForm = (SheetingData)ctrl;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }
        public static bool isFormAvailable(string formName, Control PnlControl)
        {
            bool isAvailble = false;


            foreach (Control ctrl in PnlControl.Controls)
            {
                if (ctrl.Name == formName)
                {
                    ctrl.Visible = true;
                    isAvailble = true;
                }
                else
                    ctrl.Hide();
            }

            return isAvailble;
        }

        public static bool CheckPhaseData(ref string[] sqlQueries)
        {
            bool Result = false;

            string ThePhaseId = "";
            int ThePhaseRev = 0;

            if (AllPhaseData.Rows.Count == 1)
            {
                bool isExist;
                Result = PhaseReleasedOrNot (out ThePhaseId, out ThePhaseRev, out isExist);

                if (isExist == false)
                {
                    object[] AllPhaseDetails = new object[18];
                    object[] AllPhaseInfo = AllPhaseData.Rows[0].ItemArray;

                    string[] splitJobId = AllPhaseInfo[0].ToString().Split(new char[] { '-' });

                    AllPhaseDetails[0] = splitJobId[0] + "-" + splitJobId[1];
                    AllPhaseDetails[1] = splitJobId[0] + "-" + splitJobId[1] + "-" + splitJobId[2];
                    AllPhaseDetails[2] = AllPhaseInfo[0].ToString().Trim();     //phaseid
                    AllPhaseDetails[3] = AllPhaseInfo[1].ToString().Trim();     //phaserevision
                    AllPhaseDetails[4] = "";                                    //Phaserevisionnotes
                    AllPhaseDetails[5] = AllPhaseInfo[3].ToString().Trim();     //Enggroup 
                    AllPhaseDetails[6] = Convert.ToDateTime(AllPhaseInfo[4].ToString().Trim()).ToString("MM/dd/yyyy HH:mm:ss");   //created_on //Convert.ToDateTime(DateTime.Now).ToString("MM/dd/yyyy HH:mm:ss");
                    AllPhaseDetails[7] = AllPhaseInfo[2].ToString().Trim();     //created_by 
                    AllPhaseDetails[8] = "EDP";                                 //department_status 
                    AllPhaseDetails[9] = "0";                                   //EngReleased
                    AllPhaseDetails[10] = "";                                   //EngReleased_on
                    AllPhaseDetails[11] = "";                                   //EngReleased_by
                    AllPhaseDetails[12] = "0";                                  //PPDReleased
                    AllPhaseDetails[13] = "";                                   //PPDReleased_on
                    AllPhaseDetails[14] = "";                                   //PPDReleased_by
                    AllPhaseDetails[15] = "";                                   //identicalbldgs
                    AllPhaseDetails[16] = AllPhaseInfo[18].ToString().Trim();   //specialnotesforshop
                    AllPhaseDetails[17] = "";                                   //BuildingUsage


                    if (DBClasses.DBUpdate.Delete_PhaseData(ref sqlQueries, ThePhaseId, ThePhaseRev))
                    {
                        if (DBClasses.DBInsert.Insert_PhaseData(ref sqlQueries, AllPhaseDetails))
                        {
                            Result = true;
                        }
                    }
                }
            }

            return Result;
        }

        private static bool PhaseReleasedOrNot(out string ThePhaseId, out int ThePhaseRev, out bool isExist)
        {
            bool Result = false;

            ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
            ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

            DataTable Dt1 = DBClasses.DBReader.IsThePhaseRevHighExist(ThePhaseId, ThePhaseRev);
            DataTable Dt2 = DBClasses.DBReader.IsThePhaseRevSameExist(ThePhaseId, ThePhaseRev);
            DataTable Dt3 = DBClasses.DBReader.IsThePhaseRevLowExist(ThePhaseId, ThePhaseRev);


            isExist = false;
            if (Dt1.Rows.Count > 0 || Dt2.Rows.Count > 0 || Dt3.Rows.Count > 0)
            {
                //lower revisiobn exist or not
                if (Dt3.Rows.Count > 0)
                {
                    string EngRel = Dt3.Rows[0]["EngReleased"].ToString();

                    if (EngRel == "False")
                    {
                        isExist = true;
                        MessageBox.Show("Lower revision still not released, so unable to upload", "Lower revision exist!", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        Result = false;
                    }
                }

                //higher revisiobn exist or not
                if (Dt1.Rows.Count > 0)
                {
                    isExist = true;
                    MessageBox.Show("Already higher phase revision exist in DB, so unable to upload", "Released phase revision!", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Result = false;
                }

                //same revision released or not
                if (Dt2.Rows.Count > 0)
                {
                    bool IsPhaseReleased = bool.Parse(Dt2.Rows[0]["EngReleased"].ToString());

                    if (IsPhaseReleased)
                    {
                        isExist = true;
                        MessageBox.Show("[" + ThePhaseId + " Rev:" + ThePhaseRev + "] Already released, so unable to upload", "Released phase revision", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        Result = false;
                    }
                    else
                    {
                        Result = true;
                    }
                }
            }

            return Result;
        }

        public static object ValidateNullvalue(object givenVal, bool isString)
        {

            if (isString)
            {
                if (givenVal.ToString() == "")
                    return "NULL";
                else
                    return " '" + givenVal + "'";
            }
            else
            {
                try
                {

                    if (givenVal.ToString() == "")
                        return 0;
                    else
                    {
                        double theVal = double.Parse(givenVal.ToString());
                        return theVal;
                    }
                }
                catch
                {
                    return 0;
                }
            }
        }


        //public static bool ThePaintFinishUpload(ref string[] sqlQueries, ref DataTable PaintModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_PaintData(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        PaintModifiedData = RevisionCheckedPaintData(ThePhaseId, ThePhaseRev);

        //        foreach (DataRow drowP in PaintModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[19];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                    //phaseid
        //            fVlas[1] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                  //phaserevno
        //            fVlas[2] = Cart.ValidateNullvalue(drowP["PFCODE"].ToString(), true) + ",";                                    //PFCODE
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["COAT"].ToString(), true) + ",";                                      //COAT
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["DFT"].ToString(), true) + ",";                                       //DFT
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["DESCRIPTION"].ToString(), true) + ",";                               //DESCRIPTION
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["MFR"].ToString(), true) + ",";                                       //MFR
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["COLOR"].ToString(), true) + ",";                                     //COLOR
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["REMARKS"].ToString(), true) + ",";                                   //REMARKS
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["STATUS"].ToString(), true) ;                                         //STATUS


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO [Bom_Sub_PaintFinish] " +
        //                                            @"([phaseid]
        //                                              ,[PHASEREVISION]
        //                                              ,[PFCODE]
        //                                              ,[COAT]
        //                                              ,[DFT]
        //                                              ,[DESCRIPTION]
        //                                              ,[MFR]
        //                                              ,[COLOR]
        //                                              ,[REMARKS]
        //                                              ,[STATUS]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9] + ")";

        //            //string test = sqlQueries[sqlQueries.Length - 1];
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}
        //public static bool ThePaintFinishUpload_Sec(ref string[] sqlQueries, ref DataTable PaintModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_PaintData_Sec(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        PaintModifiedData = RevisionCheckedPaintData_Sec(ThePhaseId, ThePhaseRev);

        //        foreach (DataRow drowP in PaintModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[19];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                    //phaseid
        //            fVlas[1] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                  //phaserevno
        //            fVlas[2] = Cart.ValidateNullvalue(drowP["PFCODE"].ToString(), true) + ",";                                    //PFCODE
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["COAT"].ToString(), true) + ",";                                      //COAT
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["DFT"].ToString(), true) + ",";                                       //DFT
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["DESCRIPTION"].ToString(), true) + ",";                               //DESCRIPTION
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["MFR"].ToString(), true) + ",";                                       //MFR
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["COLOR"].ToString(), true) + ",";                                     //COLOR
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["REMARKS"].ToString(), true) + ",";                                   //REMARKS
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["STATUS"].ToString(), true);                                         //STATUS


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO [Bom_Sub_PaintFinish_Sec] " +
        //                                            @"([phaseid]
        //                                              ,[PHASEREVISION]
        //                                              ,[PFCODE]
        //                                              ,[COAT]
        //                                              ,[DFT]
        //                                              ,[DESCRIPTION]
        //                                              ,[MFR]
        //                                              ,[COLOR]
        //                                              ,[REMARKS]
        //                                              ,[STATUS]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9] + ")";
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}
        //public static bool ThePaintFinishUpload_Surf(ref string[] sqlQueries, ref DataTable PaintModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_PaintData_Surf(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        PaintModifiedData = RevisionCheckedPaintData_Surf(ThePhaseId, ThePhaseRev);

        //        foreach (DataRow drowP in PaintModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[19];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                    //phaseid
        //            fVlas[1] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                  //phaserevno
        //            fVlas[2] = Cart.ValidateNullvalue(drowP["PFCODE"].ToString(), true) + ",";                                    //PFCODE
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["SURFACETREATMENTTYPE"].ToString(), true) + ",";                      //SURFACETREATMENTTYPE
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["PRIMER"].ToString(), true) + ",";                                    //PRIMER
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["STATUS"].ToString(), true);                                          //STATUS


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO [Bom_Sub_SurfaceTreatment] " +
        //                                            @"([phaseid]
        //                                              ,[PHASEREVISION]
        //                                              ,[PFCODE]
        //                                              ,[SURFACETREATMENTTYPE]
        //                                              ,[PRIMER]
        //                                              ,[STATUS]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]+ ")";
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}


        //public static bool TheDeckingPanelUpload(ref string[] sqlQueries, ref DataTable DeckModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_DeckData(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        DeckModifiedData = RevisionCheckedDeckData(ThePhaseId, ThePhaseRev);

        //        foreach (DataRow drowP in DeckModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[19];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                    //phaseid
        //            fVlas[1] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                  //phaserevno
        //            fVlas[2] = Cart.ValidateNullvalue(drowP["panelmark"].ToString(), true) + ",";                                 //panelmark
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["ptcode"].ToString(), true) + ",";                                    //ptcode
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["ptNo"].ToString(), false) + ",";                                       //ptNo
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["paneltype"].ToString(), true) + ",";                                  //paneltype
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["unitweight"].ToString(), false) + ",";                                 //unitweight
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["extgrade"].ToString(), true) + ",";                                   //extgrade
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["extmattype"].ToString(), true) + ",";                                 //extmattype
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["extmatfinish"].ToString(), true) + ",";                               //extmatfinish
        //            fVlas[10] = Cart.ValidateNullvalue(drowP["extprofile"].ToString(), true) + ",";                                //extprofile
        //            fVlas[11] = Cart.ValidateNullvalue(drowP["extthk"].ToString(), false) + ",";                                     //extthk
        //            fVlas[12] = Cart.ValidateNullvalue(drowP["extwidth"].ToString(), false) + ",";                                   //extwidth
        //            fVlas[13] = Cart.ValidateNullvalue(drowP["exttopcolor"].ToString(), true) + ",";                                //exttopcolor
        //            fVlas[14] = Cart.ValidateNullvalue(drowP["extbotcolor"].ToString(), true) + ",";                               //extbottcolor
        //            fVlas[15] = Cart.ValidateNullvalue(drowP["extweight"].ToString(), false) + ",";                                  //extweight
        //            fVlas[16] = Cart.ValidateNullvalue(drowP["ptstatus"].ToString(), true);                                         //ptstatus


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO Bom_Sub_PanelTrimRecords " +
        //                                            @"([phaseid]
        //                                              ,[phaserevno]
        //                                              ,[panelmark]
        //                                              ,[ptcode]
        //                                              ,[ptNo]
        //                                              ,[paneltype]
        //                                              ,[unitweight]
        //                                              ,[extgrade]
        //                                              ,[extmattype]
        //                                              ,[extmatfinish]
        //                                              ,[extprofile]
        //                                              ,[extthk]
        //                                              ,[extwidth]
        //                                              ,[exttopcolor]
        //                                              ,[extbottcolor]
        //                                              ,[extweight]
        //                                              ,[ptstatus]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9]
        //                                                     + fVlas[10]
        //                                                     + fVlas[11]
        //                                                     + fVlas[12]
        //                                                     + fVlas[13]
        //                                                     + fVlas[14]
        //                                                     + fVlas[15]
        //                                                     + fVlas[16] + ")";

        //            //string test = sqlQueries[sqlQueries.Length - 1];
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}
        //public static bool TheBuyoutUpload(ref string[] sqlQueries, ref DataTable BOModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_BOData(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        BOModifiedData = RevisionCheckedBOData(ThePhaseId, ThePhaseRev);

        //        foreach (DataRow drowP in BOModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[19];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                    //BOPHASEID
        //            fVlas[1] = Cart.ValidateNullvalue(drowP["BOPOS"].ToString(), true) + ",";                                     //BOPOS
        //            fVlas[2] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                  //BOREVNO
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["BOQTY"].ToString(), false) + ",";                                    //BOQTY
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["BODESCRIPTION"].ToString(), true) + ",";                              //BODESCRIPTION
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["BOUNITWT"].ToString(), false) + ",";                                  //BOUNITWT
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["BOTOTALWT"].ToString(), false) + ",";                                 //BOTOTALWT
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["BOACTQTY"].ToString(), false) + ",";                                  //BOACTQTY
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["BOADDQTY"].ToString(), false) + ",";                                   //BOADDITIONALQTY
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["BOPERCENTAGE"].ToString(), false) + ",";                               //BOPERCENTAGE
        //            fVlas[10] = Cart.ValidateNullvalue(drowP["BOMINIMUM"].ToString(), false) + ",";                                 //BOMINIMUM
        //            fVlas[11] = Cart.ValidateNullvalue(drowP["BOSTATUS"].ToString(), true) + ",";                                   //BOSTATUS
        //            fVlas[12] = Cart.ValidateNullvalue(drowP["BODEPARTMENTSTATUS"].ToString(), true) + ",";                         //BODEPARTMENTSTATUS
        //            fVlas[13] = Cart.ValidateNullvalue(drowP["BOREMARKS"].ToString(), true) + ",";                                  //BOREMARKS
        //            fVlas[14] = Cart.ValidateNullvalue(drowP["BOTAG"].ToString(), true) + ",";                                      //BOTAG
        //            fVlas[15] = Cart.ValidateNullvalue(drowP["BO_SHOP_OR_SITE"].ToString(), true) + ",";                            //BO_SHOP_OR_SITE
        //            fVlas[16] = Cart.ValidateNullvalue(drowP["BOASSMTAG"].ToString(), true) + ",";                                  //BOASSMTAG
        //            fVlas[17] = Cart.ValidateNullvalue(drowP["BOITEMCODE"].ToString(), true) + ",";                                 //BOITEMCODE
        //            fVlas[18] = Cart.ValidateNullvalue(drowP["BOADDITIONALNOTES"].ToString(), true);                                //BOADDITIONALNOTES


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO Bom_Main_BuyoutTable " +
        //                                            @"([BOPHASEID]
        //                                              ,[BOPOS]
        //                                              ,[BOREVNO]
        //                                              ,[BOQTY]
        //                                              ,[BODESCRIPTION]
        //                                              ,[BOUNITWT]
        //                                              ,[BOTOTALWT]
        //                                              ,[BOACTQTY]
        //                                              ,[BOADDITIONALQTY]
        //                                              ,[BOPERCENTAGE]
        //                                              ,[BOMINIMUM]
        //                                              ,[BOSTATUS]
        //                                              ,[BODEPARTMENTSTATUS]
        //                                              ,[BOREMARKS]
        //                                              ,[BOTAG]
        //                                              ,[BO_SHOP_OR_SITE]
        //                                              ,[BOASSMTAG]
        //                                              ,[BOITEMCODE]
        //                                              ,[BOADDITIONALNOTES]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9]
        //                                                     + fVlas[10]
        //                                                     + fVlas[11]
        //                                                     + fVlas[12]
        //                                                     + fVlas[13]
        //                                                     + fVlas[14]
        //                                                     + fVlas[15]
        //                                                     + fVlas[16]
        //                                                     + fVlas[17]
        //                                                     + fVlas[18] + ")";
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}
        //public static bool TheAssmBomUpload(ref string[] sqlQueries, DataTable PartModifiedDat, ref DataTable AssmModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_AssmData(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        AssmModifiedData = RevisionCheckedAssmlyData(ThePhaseId, ThePhaseRev, PartModifiedDat);

        //        foreach (DataRow drowP in AssmModifiedData.Rows)
        //        {
        //            object[] fVlas = new object[22];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                      //ASSMPHASEID
        //            fVlas[1] = Cart.ValidateNullvalue(drowP["ASSMPOS"].ToString(), true) + ",";                                     //ASSMPOS
        //            fVlas[2] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                    //ASSMREVNO
        //            fVlas[3] = Cart.ValidateNullvalue(drowP["ASSMQTY"].ToString(), false) + ",";                                    //ASSMQTY
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["ASSMNAME"].ToString(), true) + ",";                                    //ASSMNAME
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["ASSMOVERALL"].ToString(), true) + ",";              //ASSMOVERALL
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["ASSMPROFILE"].ToString(), true) + ",";              //ASSMPROFILE
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["ASSMLENGTH"].ToString(), false) + ",";                                 //ASSMLENGTH
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["ASSMUNITAREA"].ToString(), false) + ",";                               //ASSMUNITAREA
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["ASSMTOTALAREA"].ToString(), false) + ",";                               //ASSMTOTAREA
        //            fVlas[10] = Cart.ValidateNullvalue(drowP["ASSMUNITWEIGHT"].ToString(), false) + ",";                            //ASSMUNITWEIGHT
        //            fVlas[11] = Cart.ValidateNullvalue(drowP["ASSMTOTALWEIGHT"].ToString(), false) + ",";                             //ASSMTOTWEIGHT
        //            fVlas[12] = Cart.ValidateNullvalue(drowP["ASSMSTATUS"].ToString(), true) + ",";                                //ASSMSTATUS
        //            fVlas[13] = Cart.ValidateNullvalue(drowP["ASSMDEPARTMENTSTATUS"].ToString(), true) + ",";                      //ASSMDEPARTMENTSTATUS
        //            fVlas[14] = Cart.ValidateNullvalue(drowP["ASSMREMARKS"].ToString(), true) + ",";                               //ASSMREMARKS
        //            fVlas[15] = Cart.ValidateNullvalue(drowP["ASSMTAG"].ToString(), true) + ",";                                   //ASSMTAG
        //            fVlas[16] = Cart.ValidateNullvalue(drowP["ASSMID"].ToString(), true) + ",";                                    //ASSMID
        //            fVlas[17] = Cart.ValidateNullvalue(drowP["ASSMTRIMID"].ToString(), true) + ",";                                //ASSMTRIMID
        //            fVlas[18] = Cart.ValidateNullvalue(drowP["ASSMSHEETINGID"].ToString(), true) + ",";                            //ASSMSHEETINGID
        //            fVlas[19] = Cart.ValidateNullvalue(drowP["ASSMDOORID"].ToString(), true) + ",";                                //ASSMDOORID
        //            fVlas[20] = Cart.ValidateNullvalue(drowP["ASSMADDITIONALNOTES"].ToString(), true);                              //ASSMADDNOTES


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO Bom_Main_AssemblyTable " +
        //                                            @"([ASSMPHASEID]
        //                                          ,[ASSMPOS]
        //                                          ,[ASSMREVNO]
        //                                          ,[ASSMQTY]
        //                                          ,[ASSMNAME]
        //                                          ,[ASSMOVERALL]
        //                                          ,[ASSMPROFILE]
        //                                          ,[ASSMLENGTH]
        //                                          ,[ASSMUNITAREA]
        //                                          ,[ASSMTOTAREA]
        //                                          ,[ASSMUNITWEIGHT]
        //                                          ,[ASSMTOTWEIGHT]
        //                                          ,[ASSMSTATUS]
        //                                          ,[ASSMDEPARTMENTSTATUS]
        //                                          ,[ASSMREMARKS]
        //                                          ,[ASSMTAG]
        //                                          ,[ASSMID]
        //                                          ,[ASSMTRIMID]
        //                                          ,[ASSMSHEETINGID]
        //                                          ,[ASSMDOORID]
        //                                          ,[ASSMADDNOTES]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9]
        //                                                     + fVlas[10]
        //                                                     + fVlas[11]
        //                                                     + fVlas[12]
        //                                                     + fVlas[13]
        //                                                     + fVlas[14]
        //                                                     + fVlas[15]
        //                                                     + fVlas[16]
        //                                                     + fVlas[17]
        //                                                     + fVlas[18]
        //                                                     + fVlas[19]
        //                                                     + fVlas[20] + ")";
        //        }

        //        isSuccess = true;
        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}
        //public static bool ThePartBomUpload(ref string[] sqlQueries, ref DataTable PartModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(AllPhaseData.Rows[0]["PHASEREV"].ToString());

        //    if (DBClasses.DBUpdate.Delete_PartData(ref sqlQueries, ThePhaseId, ThePhaseRev))
        //    {
        //        DataTable theFinalTable = RevisionCheckedPartData(ThePhaseId, ThePhaseRev);

        //        if (ThePhaseRev != 0)
        //            PartModifiedData = theFinalTable;

        //        foreach (DataRow drowP in theFinalTable.Rows)
        //        {
        //            object[] fVlas = new object[26];

        //            fVlas[0] = Cart.ValidateNullvalue(ThePhaseId, true) + ",";                                                      //ASSMPHASEID
        //            fVlas[1] = Cart.ValidateNullvalue(drowP["PARTASSEMBLYPOS"].ToString(), true) + ",";                             //PARTASSMPOS
        //            fVlas[2] = Cart.ValidateNullvalue(drowP["PARTPOS"].ToString(), true) + ",";                                     //PARTPOS
        //            fVlas[3] = Cart.ValidateNullvalue(ThePhaseRev, false) + ",";                                                    //PARTREVNO 
        //            fVlas[4] = Cart.ValidateNullvalue(drowP["PARTQTY"].ToString(), false) + ",";                                    //PARTQTY
        //            fVlas[5] = Cart.ValidateNullvalue(drowP["PARTTOTALQTY"].ToString(), false) + ",";                              //PARTTOTQTY
        //            fVlas[6] = Cart.ValidateNullvalue(drowP["PARTNAME"].ToString(), true) + ",";                                  //PARTNAME
        //            fVlas[7] = Cart.ValidateNullvalue(drowP["PARTPROFILE"].ToString(), true) + ",";         //PARTPROFILE
        //            fVlas[8] = Cart.ValidateNullvalue(drowP["PARTTHK"].ToString(), false) + ",";                                  //PARTTHICKNESS
        //            fVlas[9] = Cart.ValidateNullvalue(drowP["PARTWIDTH"].ToString(), false) + ",";                                //PARTWIDTH
        //            fVlas[10] = Cart.ValidateNullvalue(drowP["PARTLENGTH"].ToString(), false) + ",";                              //PARTLENGTH
        //            fVlas[11] = Cart.ValidateNullvalue(drowP["PARTMATERIAL"].ToString(), true) + ",";                             //PARTMATERIAL
        //            fVlas[12] = Cart.ValidateNullvalue(drowP["PARTUNITAREA"].ToString(), false) + ",";                              //PARTUNITAREA
        //            fVlas[13] = Cart.ValidateNullvalue(drowP["PARTTOTALAREA"].ToString(), false) + ",";                             //PARTTOTAREA
        //            fVlas[14] = Cart.ValidateNullvalue(drowP["PARTUNITWEIGHT"].ToString(), false) + ",";                            //PARTUNITWEIGHT
        //            fVlas[15] = Cart.ValidateNullvalue(drowP["PARTTOTALWEIGHT"].ToString(), false) + ",";                           //PARTTOTWEIGHT
        //            fVlas[16] = Cart.ValidateNullvalue(drowP["PARTSTATUS"].ToString(), true) + ",";                                //PARTSTATUS
        //            fVlas[17] = Cart.ValidateNullvalue(drowP["PARTDEPARTMENTSTATUS"].ToString(), true) + ",";                      //PARTDEPARTMENTSTATUS
        //            fVlas[18] = Cart.ValidateNullvalue(drowP["PARTREMARKS"].ToString(), true) + ",";                               //PARTREMARKS
        //            fVlas[19] = Cart.ValidateNullvalue(drowP["PARTTAG"].ToString(), true) + ",";                                   //PARTTAG
        //            fVlas[20] = Cart.ValidateNullvalue(drowP["PARTID"].ToString(), true) + ",";                                       //PARTID
        //            fVlas[21] = Cart.ValidateNullvalue(drowP["TRIMID"].ToString(), true) + ",";                                       //PARTTRIMID
        //            fVlas[22] = Cart.ValidateNullvalue(drowP["SHEETINGID"].ToString(), true) + ",";                                   //PARTSHEETINGID
        //            fVlas[23] = Cart.ValidateNullvalue(drowP["DOORID"].ToString(), true) + ",";                                        //PARTDOORID
        //            fVlas[24] = Cart.ValidateNullvalue(drowP["RMITEMCODE"].ToString(), true) + ",";                                    //RMITEMCODE
        //            fVlas[25] = Cart.ValidateNullvalue(drowP["ADDITIONALNOTES"].ToString(), true);                                   //ADDITIONALNOTES


        //            Array.Resize(ref sqlQueries, sqlQueries.Length + 1);
        //            sqlQueries[sqlQueries.Length - 1] = "INSERT INTO Bom_Main_PartTable " +
        //                                                    @"([PARTASSMPHASEID]
        //                                                      ,[PARTASSMPOS]
        //                                                      ,[PARTPOS]
        //                                                      ,[PARTREVNO]
        //                                                      ,[PARTQTY]
        //                                                      ,[PARTTOTQTY]
        //                                                      ,[PARTNAME]
        //                                                      ,[PARTPROFILE]
        //                                                      ,[PARTTHICKNESS]
        //                                                      ,[PARTWIDTH]
        //                                                      ,[PARTLENGTH]
        //                                                      ,[PARTMATERIAL]
        //                                                      ,[PARTUNITAREA]
        //                                                      ,[PARTTOTAREA]
        //                                                      ,[PARTUNITWEIGHT]
        //                                                      ,[PARTTOTWEIGHT]
        //                                                      ,[PARTSTATUS]
        //                                                      ,[PARTDEPARTMENTSTATUS]
        //                                                      ,[PARTREMARKS]
        //                                                      ,[PARTTAG]
        //                                                      ,[PARTID]
        //                                                      ,[PARTTRIMID]
        //                                                      ,[PARTSHEETINGID]
        //                                                      ,[PARTDOORID]
        //                                                      ,[RMITEMCODE]
        //                                                      ,[ADDITIONALNOTES]) VALUES("
        //                                                     + fVlas[0]
        //                                                     + fVlas[1]
        //                                                     + fVlas[2]
        //                                                     + fVlas[3]
        //                                                     + fVlas[4]
        //                                                     + fVlas[5]
        //                                                     + fVlas[6]
        //                                                     + fVlas[7]
        //                                                     + fVlas[8]
        //                                                     + fVlas[9]
        //                                                     + fVlas[10]
        //                                                     + fVlas[11]
        //                                                     + fVlas[12]
        //                                                     + fVlas[13]
        //                                                     + fVlas[14]
        //                                                     + fVlas[15]
        //                                                     + fVlas[16]
        //                                                     + fVlas[17]
        //                                                     + fVlas[18]
        //                                                     + fVlas[19]
        //                                                     + fVlas[20]
        //                                                     + fVlas[21]
        //                                                     + fVlas[22]
        //                                                     + fVlas[23]
        //                                                     + fVlas[24]
        //                                                     + fVlas[25] + ")";
        //        }

        //        isSuccess = true;

        //    }
        //    else
        //    {
        //        isSuccess = false;
        //    }

        //    return isSuccess;
        //}


        private static DataTable RevisionCheckedAssmlyData(string PhaseId, int PhaseRev, DataTable PartModifiedDat)
        {
            DataTable EarlierTable = new DataTable();

            List<string> AllModifiedAssmPos = new List<string>(); // to know all modified assembly marks -> to avoid repeated data

            DataTable theCurrentXlTable = AllAssemblyData;
            DataTable TheResultTable = theCurrentXlTable.Clone();

            if (PhaseRev == 0) // THE RAW DATA
            {
                TheResultTable = theCurrentXlTable;//same
            }
            else // CHECK FOR MODIFIED OR DELETED DATA
            {

                EarlierTable = DBClasses.DBReader.GetTheSelectedAssmData(PhaseId, PhaseRev);

                if (EarlierTable.Rows.Count > 0)
                {
                    //CHECK FOR MODIFIED OR DELETED DATA
                    //COMPARE EARLIER DATA WITH THE NEW DATA.
                    //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
                    //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

                    var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
                                            (dr2 => dr1.Field<string>("ASSMPOS") == dr2.Field<string>("ASSMPOS") &&
                                                    dr1.Field<decimal>("ASSMQTY") == dr2.Field<decimal>("ASSMQTY") &&
                                                    dr1.Field<string>("ASSMNAME") == dr2.Field<string>("ASSMNAME") &&
                                                    dr1.Field<string>("ASSMPROFILE") == dr2.Field<string>("ASSMPROFILE") &&
                                                    dr1.Field<decimal>("ASSMTOTAREA") == dr2.Field<decimal>("ASSMTOTALAREA") &&
                                                    dr1.Field<decimal>("ASSMTOTWEIGHT") == dr2.Field<decimal>("ASSMTOTALWEIGHT") &&
                                                    dr1.Field<string>("ASSMADDNOTES") == dr2.Field<string>("ASSMADDITIONALNOTES")));

                    if (datarows_in_dt1_only.Count() > 0)
                    {
                        DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
                        for (int i = 0; i < ComparedTable.Rows.Count; i++)
                        {
                            object[] oldRowData = ComparedTable.Rows[i].ItemArray;

                            string TheAssmPos = ComparedTable.Rows[i]["ASSMPOS"].ToString();

                            DataRow[] foundRows = theCurrentXlTable.Select("ASSMPOS Like '" + TheAssmPos + "'");

                            if (foundRows.Length > 0)
                            {
                                object[] NewRowData = foundRows[0].ItemArray;

                                NewRowData[2] = PhaseRev;
                                NewRowData[12] = "MODIFIED";
                                NewRowData[13] = "EDP";
                                TheResultTable.Rows.Add(NewRowData);
                                AllModifiedAssmPos.Add(TheAssmPos);
                            }
                            else
                            {
                                oldRowData[2] = PhaseRev;
                                oldRowData[12] = "DELETED";
                                oldRowData[13] = "EDP";
                                TheResultTable.Rows.Add(oldRowData);
                                AllModifiedAssmPos.Add(TheAssmPos);
                            }
                        }
                    }

                    //CHECK FOR NEW DATA
                    //COMPARE NEW DATA WITH THE EARLIER DATA.
                    //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

                    var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
                                                (dr2 => dr1.Field<string>("ASSMPOS") == dr2.Field<string>("ASSMPOS")));


                    if (datarows_in_dt2_only.Count() > 0)
                    {
                        DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

                        for (int i = 0; i < ComparedTable2.Rows.Count; i++)
                        {
                            object[] NewRowData = ComparedTable2.Rows[i].ItemArray;
                            TheResultTable.Rows.Add(NewRowData);
                            AllModifiedAssmPos.Add(NewRowData[1].ToString());
                        }
                    }

                    //LAST CHECK FOR ALL THE MODIFIED 'PART'POSITIONS IN ASSEMBLY DATA, MARK AS MODIFIED.
                    for (int i = 0; i < PartModifiedDat.Rows.Count; i++)
                    {
                        string TheAssmPos = PartModifiedDat.Rows[i]["PARTASSEMBLYPOS"].ToString();

                        if (!AllModifiedAssmPos.Contains(TheAssmPos))
                        {
                            DataRow[] efoundRows = EarlierTable.Select("ASSMPOS Like '" + TheAssmPos + "'");

                            if (efoundRows.Length > 0)
                            {
                                object[] NewRowData = efoundRows[0].ItemArray;

                                NewRowData[2] = PhaseRev;
                                NewRowData[12] = "MODIFIED";

                                TheResultTable.Rows.Add(NewRowData);
                                AllModifiedAssmPos.Add(TheAssmPos);
                            }
                            else
                            {
                                //NEW DATA - so already added.
                            }
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
                    {
                        TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
                    }
                }
            }

            return TheResultTable;

        }
        private static DataTable RevisionCheckedPartData(string PhaseId, int PhaseRev)
        {
            DataTable EarlierTable = new DataTable();

            DataTable theCurrentXlTable = AllAssemblyPartData;
            DataTable TheResultTable = theCurrentXlTable.Clone();

            if (PhaseRev == 0) // THE RAW DATA
            {
                TheResultTable = theCurrentXlTable;//same
            }
            else // CHECK FOR MODIFIED OR DELETED DATA
            {

                EarlierTable = DBClasses.DBReader.GetTheSelectedPartData(PhaseId, PhaseRev);

                if (EarlierTable.Rows.Count > 0)
                {

                    //CHECK FOR MODIFIED OR DELETED DATA
                    //COMPARE EARLIER DATA WITH THE NEW DATA.
                    //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
                    //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'
                    var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
                                                (dr2 => dr1.Field<string>("PARTASSMPOS") == dr2.Field<string>("PARTASSEMBLYPOS") &&
                                                        dr1.Field<string>("PARTPOS") == dr2.Field<string>("PARTPOS") &&
                                                        dr1.Field<decimal>("PARTQTY") == dr2.Field<decimal>("PARTQTY") &&
                                                        dr1.Field<decimal>("PARTTOTQTY") == dr2.Field<decimal>("PARTTOTALQTY") &&
                                                        dr1.Field<string>("PARTPROFILE") == dr2.Field<string>("PARTPROFILE") &&
                                                        dr1.Field<decimal>("PARTLENGTH") == dr2.Field<decimal>("PARTLENGTH") &&
                                                        dr1.Field<string>("PARTMATERIAL") == dr2.Field<string>("PARTMATERIAL") &&
                                                        dr1.Field<decimal>("PARTTOTWEIGHT") == dr2.Field<decimal>("PARTTOTALWEIGHT") &&
                                                        dr1.Field<string>("ADDITIONALNOTES") == dr2.Field<string>("ADDITIONALNOTES")));

                    if (datarows_in_dt1_only.Count() > 0)
                    {
                        DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
                        for (int i = 0; i < ComparedTable.Rows.Count; i++)
                        {
                            object[] oldRowData = ComparedTable.Rows[i].ItemArray;

                            string TheAssmPos = ComparedTable.Rows[i]["PARTASSMPOS"].ToString();
                            string ThePartPos = ComparedTable.Rows[i]["PARTPOS"].ToString();

                            DataRow[] foundRows = theCurrentXlTable.Select("PARTASSEMBLYPOS Like '" + TheAssmPos + "' And PARTPOS Like '" + ThePartPos + "'");

                            if (foundRows.Length > 0)
                            {
                                object[] NewRowData = foundRows[0].ItemArray;

                                NewRowData[3] = PhaseRev;
                                NewRowData[16] = "MODIFIED";
                                TheResultTable.Rows.Add(NewRowData);
                            }
                            else
                            {
                                oldRowData[3] = PhaseRev;
                                oldRowData[16] = "DELETED";
                                oldRowData[17] = "EDP";
                                TheResultTable.Rows.Add(oldRowData);
                            }
                        }
                    }

                    //CHECK FOR NEW DATA
                    //COMPARE NEW DATA WITH THE EARLIER DATA.
                    //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

                    var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
                                                (dr2 => dr1.Field<string>("PARTASSEMBLYPOS") == dr2.Field<string>("PARTASSMPOS") &&
                                                        dr1.Field<string>("PARTPOS") == dr2.Field<string>("PARTPOS")));

                    if (datarows_in_dt2_only.Count() > 0)
                    {
                        DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

                        for (int i = 0; i < ComparedTable2.Rows.Count; i++)
                        {
                            TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
                    {
                        TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
                    }
                }
            }

            return TheResultTable;
        }
        private static DataTable RevisionCheckedBOData(string PhaseId, int PhaseRev)
        {
            DataTable EarlierTable = new DataTable();

            DataTable theCurrentXlTable = AllBuyoutData;
            DataTable TheResultTable = theCurrentXlTable.Clone();

            if (PhaseRev == 0) // THE RAW DATA
            {
                TheResultTable = theCurrentXlTable;//same
            }
            else // CHECK FOR MODIFIED OR DELETED DATA
            {

                EarlierTable = DBClasses.DBReader.GetTheSelectedBuyoutData(PhaseId, PhaseRev);

                if (EarlierTable.Rows.Count > 0)
                {
                    //CHECK FOR MODIFIED OR DELETED DATA
                    //COMPARE EARLIER DATA WITH THE NEW DATA.
                    //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
                    //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

                    var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
                                            (dr2 => dr1.Field<string>("BOPOS") == dr2.Field<string>("BOPOS") &&
                                                    dr1.Field<decimal>("BOQTY") == dr2.Field<decimal>("BOQTY") &&
                                                    dr1.Field<string>("BODESCRIPTION") == dr2.Field<string>("BODESCRIPTION") &&
                                                    dr1.Field<decimal>("BOTOTALWT") == dr2.Field<decimal>("BOTOTALWT") &&
                                                    dr1.Field<string>("BOITEMCODE") == dr2.Field<string>("BOITEMCODE") &&
                                                    dr1.Field<string>("BOADDITIONALNOTES") == dr2.Field<string>("BOADDITIONALNOTES")));

                    if (datarows_in_dt1_only.Count() > 0)
                    {
                        DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
                        for (int i = 0; i < ComparedTable.Rows.Count; i++)
                        {
                            object[] oldRowData = ComparedTable.Rows[i].ItemArray;

                            string TheBOPos = ComparedTable.Rows[i]["BOPOS"].ToString();
                            string TheBOItemCode = ComparedTable.Rows[i]["BOITEMCODE"].ToString();

                            DataRow[] foundRows = theCurrentXlTable.Select("BOPOS Like '" + TheBOPos + "' And BOITEMCODE Like '" + TheBOItemCode + "'");

                            if (foundRows.Length > 0)
                            {
                                object[] NewRowData = foundRows[0].ItemArray;

                                NewRowData[2] = PhaseRev;
                                NewRowData[11] = "MODIFIED";
                                NewRowData[12] = "EDP";
                                TheResultTable.Rows.Add(NewRowData);
                            }
                            else
                            {
                                oldRowData[2] = PhaseRev;
                                oldRowData[11] = "DELETED";
                                oldRowData[12] = "EDP";
                                TheResultTable.Rows.Add(oldRowData);
                            }
                        }
                    }

                    //CHECK FOR NEW DATA
                    //COMPARE NEW DATA WITH THE EARLIER DATA.
                    //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

                    var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
                                                (dr2 => dr1.Field<string>("BOPOS") == dr2.Field<string>("BOPOS") &&
                                                        dr1.Field<string>("BOITEMCODE") == dr2.Field<string>("BOITEMCODE")));

                    if (datarows_in_dt2_only.Count() > 0)
                    {
                        DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

                        for (int i = 0; i < ComparedTable2.Rows.Count; i++)
                        {
                            TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
                    {
                        TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
                    }
                }
            }

            return TheResultTable;
        }
        private static DataTable RevisionCheckedDeckData(string PhaseId, int PhaseRev)
        {
            DataTable EarlierTable = new DataTable();

            DataTable theCurrentXlTable = AllDeckingPanelData;
            DataTable TheResultTable = theCurrentXlTable.Clone();

            if (PhaseRev == 0) // THE RAW DATA
            {
                TheResultTable = theCurrentXlTable;//same
            }
            else  //CHECK FOR MODIFIED OR DELETED DATA
            {

                EarlierTable = DBClasses.DBReader.GetTheSelectedDeckData(PhaseId, PhaseRev);

                if (EarlierTable.Rows.Count > 0)
                {
                    //CHECK FOR MODIFIED OR DELETED DATA
                    //COMPARE EARLIER DATA WITH THE NEW DATA.
                    //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
                    //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

                    var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
                                            (dr2 => dr1.Field<string>("panelmark") == dr2.Field<string>("panelmark") &&
                                                    dr1.Field<string>("paneltype") == dr2.Field<string>("paneltype") &&
                                                    dr1.Field<decimal>("unitweight") == dr2.Field<decimal>("unitweight") &&
                                                    dr1.Field<string>("extgrade") == dr2.Field<string>("extgrade") &&
                                                    dr1.Field<string>("extmatfinish") == dr2.Field<string>("extmatfinish") &&
                                                    dr1.Field<string>("extprofile") == dr2.Field<string>("extprofile") &&
                                                    dr1.Field<decimal>("extthk") == dr2.Field<decimal>("extthk") &&
                                                    dr1.Field<decimal>("extwidth") == dr2.Field<decimal>("extwidth") &&
                                                    dr1.Field<decimal>("extweight") == dr2.Field<decimal>("extweight")));

                    if (datarows_in_dt1_only.Count() > 0)
                    {
                        DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
                        for (int i = 0; i < ComparedTable.Rows.Count; i++)
                        {
                            object[] oldRowData = ComparedTable.Rows[i].ItemArray;

                            string TheDPPos = ComparedTable.Rows[i]["panelmark"].ToString();

                            DataRow[] foundRows = theCurrentXlTable.Select("panelmark Like '" + TheDPPos + "'");

                            if (foundRows.Length > 0)
                            {
                                object[] NewRowData = foundRows[0].ItemArray;

                                NewRowData[1] = PhaseRev;
                                NewRowData[29] = "MODIFIED";
                                TheResultTable.Rows.Add(NewRowData);
                            }
                            else
                            {
                                oldRowData[1] = PhaseRev;
                                oldRowData[29] = "DELETED";
                                TheResultTable.Rows.Add(oldRowData);
                            }
                        }
                    }

                    //CHECK FOR NEW DATA
                    //COMPARE NEW DATA WITH THE EARLIER DATA.
                    //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

                    var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
                                                (dr2 => dr1.Field<string>("panelmark") == dr2.Field<string>("panelmark")));

                    if (datarows_in_dt2_only.Count() > 0)
                    {
                        DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

                        for (int i = 0; i < ComparedTable2.Rows.Count; i++)
                        {
                            TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
                        }
                    }
                }
                else
                {
                    for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
                    {
                        TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
                    }
                }
            }

            return TheResultTable;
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

        public static string GetTheBOMNumber(string PhaseNumber)
        {
            string result = "";

            try
            {
                int thephaseno = int.Parse(PhaseNumber);

                if (0 < thephaseno && thephaseno < 100)
                    result = "001"; // anchor
                else if (100 < thephaseno && thephaseno < 130)
                    result = "101"; // primary steel
                else if (130 < thephaseno && thephaseno < 150)
                    result = "131"; // secondary steel
                else if (150 < thephaseno && thephaseno < 170)
                    result = "151"; // Primary HDG 
                else if (170 < thephaseno && thephaseno < 190)
                    result = "171"; // DECKING SBO 
                else if (190 < thephaseno && thephaseno < 200)
                    result = "191"; // touchup
                else if (200 < thephaseno && thephaseno < 240)
                    result = "201"; // single skin - inhouse
                else if (240 < thephaseno && thephaseno < 250)
                    result = "241"; // single skin outside
                else if (250 < thephaseno && thephaseno < 260)
                    result = "251"; // swp outside
                else if (290 < thephaseno && thephaseno < 300)
                    result = "291"; // by others - only detailing..
                else if (300 < thephaseno && thephaseno < 400)
                    result = "301"; // sbo
                else if (400 < thephaseno && thephaseno < 500)
                    result = "401"; // CAF
                else if (500 < thephaseno && thephaseno < 600)
                    result = "501"; // UMR
                else if (600 < thephaseno && thephaseno < 700)
                    result = "601"; // container skid 101
                else if (750 < thephaseno && thephaseno < 800)
                    result = "751"; // container SWP skid 201
                else if (800 < thephaseno && thephaseno < 900)
                    result = "801"; //sliding door
                else if (900 < thephaseno && thephaseno < 1000)
                    result = "901"; //parts order


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

            return result;
        }


        //////////////////////////////////////////////////////////////////////
        /////////////////////////ROBO COPY ///////////////////////////////////
        //////////////////////////////////////////////////////////////////////
        public static int RoboFileCopy(string sourceDirName, string destDirName, string fileName)
        {
            using (Process p = new Process())
            {
                p.StartInfo.Arguments = string.Format("/C ROBOCOPY {0} {1} {2} /mt /NP /z /IS", ///LOG:C:\\InHouseApps\\Backup.log
                                                      sourceDirName, destDirName, fileName);
                p.StartInfo.FileName = "CMD.EXE";
                p.StartInfo.UseShellExecute = false;
                p.StartInfo.CreateNoWindow = true;
                p.Start();
                Thread.Sleep(1);
                //p.WaitForExit();

                return 0;
            }
        }
    }
}
