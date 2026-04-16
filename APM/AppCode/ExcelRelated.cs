using AppCode;
using APM;
using ComponentFactory.Krypton.Toolkit;
using MetroFramework.Drawing.Html;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.IO.Ports;
using System.Linq;
using System.Linq.Expressions;
using System.Net.NetworkInformation;
using System.Reflection;
using System.Reflection.Emit;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.Excel;
using DBClasses;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Drawing;
using System.Runtime.InteropServices;
using ICSharpCode.SharpZipLib.Zip;


namespace MyExcelClass
{
    class ExcelRelated
    {
        public static event PrmDelegates.ePrmCustomHandler PassStringArray;

        public static string[] AllHRDB;
        public static string[] AllPLDB;
        public static string[] AllMISDB;
        public static string[] AllRAILDB;
        public static string[] AllANGDB;
        public static string[] AllCZDB;

        //FOR FINANCE REPORT
        public static bool WriteToFinReportExcel(Excel.Application exApp, string TheFileName)
        {
            bool result = false;

            bool isRRRequred = false;

            Excel.Workbook exWB = exApp.Workbooks.Open(TheFileName);

            try
            {
                exApp.Visible = false;


                FIN_ASSEMBLYPARTINFO(exWB);
                FIN_PANELTRIMINFO(exWB);
                FIN_PRODUCTIONDONEINFO(exWB);

                if (Cart.All_FIN_BuyoutData.Rows.Count > 0)
                {
                    FIN_BUYOUTINFO(exWB);
                }

                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("FG FORMAT");
                tempSht.Select(Missing.Value);

                //exApp.Visible = true;
                //exWB.Save();
                exWB.Close(true, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

                if (!isRRRequred && PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "All reports created successfully..";
                    PassStringArray(null, newArg);
                }
            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;

        }

        public static bool WriteToExcel(Excel.Application exApp, CheckedListBox kclb, string TheJobFolderName, string PhaseId, string PhaseRevId, bool IsCurrentRev)
        {
            bool result = false;
            
            bool isRRRequred = false;
            bool isDataReady = false;

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterFileName);

            try
            {
                Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevId));
                Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevId));
                Cart.AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(PhaseRevId));

                //exWB = (Excel.Workbook)(exApp.Workbooks.Open(Cart.BOMMasterFileName, 0, false, 5, "", "", true, Excel.XlPlatform.xlWindows, "\t", false, false, 0, true, 0, 0));

                exApp.Visible = false;

                //JOB INFORMATION
                #region JOB INFO
                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("JobInfo");
                tempSht.Select(Missing.Value);
                tempSht.Activate();

                Excel.Range cells = tempSht.get_Range("A2", "AJ2");
                cells.Value2 = Cart.SelectedPhaseData;

                cells = tempSht.get_Range("A5", "AJ5");
                cells.Value2 = Cart.SelectedPhaseUserData;

                #endregion

                bool isAssmLoaded = false;
                bool isPartloaded = false;


                int inc = 1;//for statusbar

                //RUN the macro now.
                for (int w = 0; w < kclb.Items.Count; w++)
                {
                    if (kclb.GetItemCheckState(w) == CheckState.Checked)
                    {
                        if (PassStringArray != null)
                        {
                            PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                            newArg.SelectedString = "Sorting data for " + kclb.Items[w].ToString();
                            newArg.SelectedInt = inc;
                            PassStringArray(null, newArg);
                        }

                        inc = inc + 1; //for statusbar

                        if (kclb.Items[w].ToString() == "Assembly_Part_List" ||
                                                        kclb.Items[w].ToString() == "Material_List" ||
                                                        kclb.Items[w].ToString() == "Secondary_Parts_List" ||
                                                        kclb.Items[w].ToString() == "Shipping_List" ||
                                                        kclb.Items[w].ToString() == "Cold_Formed_List" ||
                                                        kclb.Items[w].ToString() == "Main_Assembly_List_1" ||
                                                        kclb.Items[w].ToString() == "Main_Assembly_List_2" ||
                                                        kclb.Items[w].ToString() == "SBO_List" ||
                                                        kclb.Items[w].ToString() == "BuyOut_List")
                        {
                            isDataReady = true;

                            if (!isAssmLoaded)
                            {
                                //ASSEMBLY INFORMATION
                                #region ASSEMBLY INFORMATION
                                ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                                #endregion

                                #region BUYOUT INFORMATION
                                BUYOUTINFO(exWB, ref tempSht, ref cells, false);
                                #endregion

                                isAssmLoaded = true;                                
                            }

                            if (!isPartloaded)
                            {
                                //PART INFORMATION
                                #region PARTS INFORMATION
                                PARTSINFO(exWB, ref tempSht, ref cells, false);
                                isPartloaded = true;
                                #endregion
                            }
                        }

                        else if (kclb.Items[w].ToString() == "Louver_BOM" ||
                                 kclb.Items[w].ToString() == "300RV_BOM" ||
                                 kclb.Items[w].ToString() == "600RV_BOM")
                        {
                            isDataReady = true;

                            //PANEL INFORMATION
                            #region PANELCODE INFORMATION
                            PANELCODE(exWB, ref tempSht, ref cells, false);
                            #endregion

                            //PANELCODE INFORMATION
                            #region PANELCODE INFORMATION
                            PANELRECORDS(exWB, ref tempSht, ref cells);
                            #endregion

                            if (!isAssmLoaded)
                            {
                                //ASSEMBLY INFORMATION
                                #region ASSEMBLY INFORMATION
                                ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                                #endregion

                                #region BUYOUT INFORMATION
                                BUYOUTINFO(exWB, ref tempSht, ref cells, false);
                                #endregion

                                isAssmLoaded = true;
                            }

                            if (!isPartloaded)
                            {
                                //PART INFORMATION
                                #region PARTS INFORMATION
                                PARTSINFO(exWB, ref tempSht, ref cells, false);
                                isPartloaded = true;
                                #endregion
                            }
                        }

                        else if (kclb.Items[w].ToString() == "Decking_Panel_List" ||
                                 kclb.Items[w].ToString() == "Sheeting_Panel_List" ||
                                 kclb.Items[w].ToString() == "Trim_List")
                        {
                            isDataReady = true;

                            //PANEL INFORMATION
                            #region PANELCODE INFORMATION
                            PANELCODE(exWB, ref tempSht, ref cells, false);
                            #endregion

                            //PANELCODE INFORMATION
                            #region PANELCODE INFORMATION
                            PANELRECORDS(exWB, ref tempSht, ref cells);
                            #endregion

                            if (!isPartloaded)
                            {
                                //PART INFORMATION
                                #region PARTS INFORMATION
                                PARTSINFO(exWB, ref tempSht, ref cells, false);
                                isPartloaded = true;
                                #endregion
                            }
                        }

                        else if (kclb.Items[w].ToString() == "Paint_And_Finish_Details") //
                        {
                            isDataReady = true;

                            #region PAINT INFORMATION
                            //PAINT FINISH INFORMATION
                            PAINTINFO(exWB, ref tempSht, ref cells);
                            #endregion
                        }

                        else if (kclb.Items[w].ToString() == "Revision_Report") //
                        {
                            #region Revision_Report
                            //Revision_Report
                            isRRRequred = true;
                            isDataReady = false;
                            #endregion
                        }
                        else if (kclb.Items[w].ToString() == "TouchUp Paint") 
                        {
                            isDataReady = false; 
                        }


                        //If Revision_Report - NO NEED TO RUN MACRO - SPERATE AVIALABLE
                        if (isDataReady)
                        {
                            //RUN the macro now.
                            string TheMacroName = "Report_" + kclb.Items[w].ToString(); //Report_SBO_List

                            if (PassStringArray != null)
                            {
                                PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                                newArg.SelectedString = TheMacroName + "\nstarted, please wait..";
                                PassStringArray(null, newArg);
                            }

                            exApp.Visible = false;

                            try
                            {
                                exWB.Application.Run(TheMacroName, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                                     Missing.Value, Missing.Value);

                            }
                            catch (Exception epp)
                            {
                                MessageBox.Show(epp.Message);
                            }

                            Clipboard.Clear();

                            Thread.Sleep(250);

                            if (PassStringArray != null)
                            {
                                PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                                newArg.SelectedString = TheMacroName + "\nDone";
                                PassStringArray(null, newArg);
                            }
                        }
                    }
                }
                //exApp.Visible = true;
                //exWB.Save();
                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);


                //<<if all above satisfied..>>
                result = true;

                if (!isRRRequred && PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "All reports created successfully..";
                    PassStringArray(null, newArg);
                }
            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            //<< FOR REVISION REPORT >>
            if (isRRRequred)
            {
                exWB = exApp.Workbooks.Open(Cart.BOMMasterRRFileName);

                try
                {
                    int PPC_PhaseRev = 0;
                    string theReleaseAssmRevFilter = " ";
                    string theReleasePartRevFilter = " ";
                    string theReleaseBORevFilter = " ";

                    if (IsCurrentRev && int.Parse(PhaseRevId) > 0)
                    {
                        PPC_PhaseRev = DBReader.Get_PPC_MaxPhaseRev(PhaseId, int.Parse(PhaseRevId));

                        if (PPC_PhaseRev == -1)
                            PPC_PhaseRev = int.Parse(PhaseRevId) - 1;

                        else if (PPC_PhaseRev >= int.Parse(PhaseRevId))
                            PPC_PhaseRev = int.Parse(PhaseRevId) - 1;

                        else
                            PPC_PhaseRev = PPC_PhaseRev - 1;


                        if (PPC_PhaseRev <= int.Parse(PhaseRevId) && int.Parse(PhaseRevId) != 0)
                        {
                            theReleaseAssmRevFilter = " and ASSMREVNO <= " + PhaseRevId + " and ASSMREVNO > " + PPC_PhaseRev;
                            theReleasePartRevFilter = " and PARTREVNO <= " + PhaseRevId + " and PARTREVNO > " + PPC_PhaseRev;
                            theReleaseBORevFilter = " and BOREVNO <= " + PhaseRevId + " and BOREVNO > " + PPC_PhaseRev;
                        }
                    }

                    //exApp.Visible = true;

                    //JOB INFORMATION
                    #region JOB INFO
                    Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("JobInfo");
                    tempSht.Select(Missing.Value);
                    tempSht.Activate();

                    Excel.Range cells = tempSht.get_Range("A2", "AJ2");
                    cells.Value2 = Cart.SelectedPhaseData;

                    cells = tempSht.get_Range("Y2", "Y2");
                    cells.Value2 = PPC_PhaseRev;

                    cells = tempSht.get_Range("A5", "AJ5");
                    cells.Value2 = Cart.SelectedPhaseUserData;

                    #endregion

                    Cart.AllAssemblyData = DBClasses.DBReader.nGetFullAssmData_Rev(PhaseId, int.Parse(PhaseRevId), theReleaseAssmRevFilter);
                    Cart.AllAssemblyPartData = DBClasses.DBReader.nGetFullPartData_Rev(PhaseId, int.Parse(PhaseRevId), theReleasePartRevFilter);
                    Cart.AllBuyoutData = DBClasses.DBReader.nGetFullBuyoutData_Rev(PhaseId, int.Parse(PhaseRevId), theReleaseBORevFilter);

                    //ASSEMBLY INFORMATION
                    #region ASSEMBLY INFORMATION
                    ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                    #endregion

                    //BUYOUT INFORMATION
                    #region BUYOUT INFORMATION
                    BUYOUTINFO(exWB, ref tempSht, ref cells, false);
                    #endregion

                    //PART INFORMATION
                    #region PARTS INFORMATION
                    PARTSINFO(exWB, ref tempSht, ref cells, false);
                    #endregion


                    //RUN the macro now.
                    string TheMacroName = "Report_Revision";

                    if (PassStringArray != null)
                    {
                        PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                        newArg.SelectedString = TheMacroName + "\nstarted, please wait..";
                        PassStringArray(null, newArg);
                    }

                    exApp.Visible = false;

                    try
                    {
                        exWB.Application.Run(TheMacroName, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value);

                    }
                    catch (Exception epp)
                    {
                        MessageBox.Show(epp.Message);
                    }

                    Clipboard.Clear();
                    Thread.Sleep(250);

                    if (PassStringArray != null)
                    {
                        PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                        newArg.SelectedString = TheMacroName + "\nDone";
                        PassStringArray(null, newArg);
                    }


                    //exApp.Visible = true;
                    //exWB.Save();
                    exWB.Close(false, Missing.Value, Missing.Value);
                    ReleaseObject(exWB);
                    //Thread.Sleep(300);

                    //<<if all above satisfied..>>
                    result = true;

                    if (PassStringArray != null)
                    {
                        PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                        newArg.SelectedString = "All reports created successfully..";
                        PassStringArray(null, newArg);
                    }

                }
                catch (Exception ex)
                {
                    if (exWB != null)
                        exWB.Close(false, Missing.Value, Missing.Value);

                    ReleaseObject(exWB);

                    MessageBox.Show(ex.Message);
                    result = false;
                }
            }

            return result;

        }

        private static void GroupTheAssmblyInfo()
        {
            string thePath = "Y:\\PDApplications_SetupFiles\\BOM Viewer\\";
            //string thePath = "C:\\InHouseApps\\BOM\\";

            // Read all HR Prefix from the file
            MyExcelClass.ExcelRelated.AllHRDB = File.ReadAllLines(thePath + "HRDB.txt");

            // Read all PLATE Prefix from the file
            MyExcelClass.ExcelRelated.AllPLDB = File.ReadAllLines(thePath + "PLDB.txt");

            // Read all ANGLE known Prefix from the file
            MyExcelClass.ExcelRelated.AllANGDB = File.ReadAllLines(thePath + "ANHR.txt");

            // Read all RAIL known Prefix from the file
            MyExcelClass.ExcelRelated.AllRAILDB = File.ReadAllLines(thePath + "RAHR.txt");

            // Read all MISC known Prefix from the file
            MyExcelClass.ExcelRelated.AllMISDB = File.ReadAllLines(thePath + "MSHR.txt");

            // Read all OTH known Prefix from the file
            MyExcelClass.ExcelRelated.AllCZDB = File.ReadAllLines(thePath + "CZDB.txt");

            try
            {

                foreach (DataRow dr in Cart.AllAssemblyData.Rows)
                {
                    string theAssmMark = dr[1].ToString();
                    string thePartData = "";
                    string theAssmRemark = "";

                    // Step 1: Find the maximum length
                    var maxLength = Cart.AllAssemblyPartData.AsEnumerable()
                                         .Where(row => row.Field<string>("PARTASSMPOS")
                                                          .Equals(theAssmMark, StringComparison.Ordinal))
                                         .Max(row => row.Field<decimal>("PARTLENGTH"));

                    // Step 2: Get all rows with the maximum length
                    var maxRows = Cart.AllAssemblyPartData.AsEnumerable()
                                         .Where(row => row.Field<string>("PARTASSMPOS")
                                                          .Equals(theAssmMark, StringComparison.Ordinal) &&
                                                       row.Field<decimal>("PARTLENGTH") == maxLength)
                                         .ToList();

                    bool isHr = false;
                    bool isBu = false;
                    bool isAng = false;
                    bool isMis = false;
                    bool isRail = false;
                    bool isCZ = false;
                    bool isCF = false;


                    foreach (var row in maxRows)
                    {
                        string thePrefix = string.Empty;
                        string theRemark = row["PARTREMARKS"].ToString();
                        string thename= row["PARTNAME"].ToString();
                        string theProfile = row["PARTPROFILE"].ToString();
                        string theProfLength = row["PARTLENGTH"].ToString();

                        GetPrefix(theProfile, theProfLength, ref theRemark, ref thePrefix);

                        thePartData = thename + "  [" + theProfile + " - " + theProfLength + "]";

                        if (MyExcelClass.ExcelRelated.AllHRDB.Contains(thePrefix)) isHr = true;
                        else if (MyExcelClass.ExcelRelated.AllANGDB.Contains(thePrefix)) isAng = true;
                        else if (MyExcelClass.ExcelRelated.AllRAILDB.Contains(theProfile)) isRail = true;
                        else if (thePrefix == "PL") isBu = true;
                        else if (thePrefix == "CF") isCF = true;
                        else if (MyExcelClass.ExcelRelated.AllCZDB.Contains(thePrefix)) isCZ = true;
                        else if (MyExcelClass.ExcelRelated.AllCZDB.Contains(theProfile)) isCZ = true;
                        else if (MyExcelClass.ExcelRelated.AllMISDB.Contains(thePrefix)) isMis = true;
                    }


                    if (!isHr && !isBu && !isAng && !isRail && !isMis && !isCZ && !isCF) { theAssmRemark = "Missing"; }
                    else if (isHr) { theAssmRemark = "HR"; }
                    else if (isAng) theAssmRemark = "ANG";
                    else if (isRail) theAssmRemark = "H.Rail";
                    else if (isMis) theAssmRemark = "Misc";
                    else if (isBu) theAssmRemark = "BU";      //"BU"
                    else if (isCZ) theAssmRemark = "CnZ";
                    else if (isCF) theAssmRemark = "CF";
                    else if (isHr && isBu) { theAssmRemark = "Check"; }


                    dr["ASSMADDNOTES"] = thePartData;
                    dr["ASSMREMARKS"] = theAssmRemark;
                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }
        private static bool GetPrefix(string part_profile, string PartLength, ref string PartRemark, ref string PartPrefix)
        {
            bool isSuccess = false;

            double theProfInf2 = 0;
            double theProfInf3 = 0;

            string FirstLabel = new string(part_profile
                                             .TakeWhile(c => !char.IsDigit(c))
                                             .SkipWhile(c => char.IsDigit(c))
                                             .ToArray());

            if (AllPLDB.Contains(FirstLabel))
            {
                part_profile = part_profile.Replace(FirstLabel, "PL");

                double decPlaces = 0.0;

                theProfInf3 = double.Parse(PartLength);

                if (part_profile.Contains("x"))
                {
                    try
                    {
                        var tempitems = new[] { double.Parse(part_profile.Replace("PL", "").Split('x')[0]), double.Parse(part_profile.Replace("PL", "").Split('x')[1]) };
                        Array.Sort(tempitems);

                        decPlaces = Math.Round(tempitems[0], 2);
                        theProfInf2 = tempitems[1];
                    }
                    catch (Exception ep)
                    {
                        MessageBox.Show("Profile error [" + part_profile + "] " + ep.Message + "\nPlease check with PD", "#Profile error#");
                    }
                }
                else
                {
                    decPlaces = Math.Round(double.Parse(part_profile.Replace("PL", "").Split('x')[0]), 2);
                }

                var items = new[] { theProfInf2, theProfInf3 };
                Array.Sort(items);


                if (PartRemark != "BO")
                {
                    if (decPlaces <= 3)
                        PartRemark = "GI";
                }

                if (decPlaces < 3) PartPrefix = "CF";
                else PartPrefix = "PL";


                isSuccess = true;
            }
            else
            {
                PartPrefix = FirstLabel;

                isSuccess = false;
            }

            return isSuccess;
        }


        private void GetTheTotalWeight(System.Data.DataTable TheTableVal)
        {
            // LINQ query to calculate the total weight
            decimal totalWeight = TheTableVal.AsEnumerable()
                                        .Sum(row => row.Field<decimal>("WEIGHT"));

            //tbTotalWt.Text = totalWeight.ToString();
        }

        public static bool WriteToExcelGroupedAssm(Excel.Application exApp, string PhaseId, string PhaseRevId)
        {
            bool result = false;

            Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevId));
            Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevId));

            if (Cart.AllAssemblyData.Rows.Count <= 0)
                return true;

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterFileName);

            try
            {
                //add the identified information in remark column
                GroupTheAssmblyInfo();

                exApp.Visible = false;

                //JOB INFORMATION
                #region JOB INFO
                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("JobInfo");
                tempSht.Select(Missing.Value);
                tempSht.Activate();

                Excel.Range cells = tempSht.get_Range("A2", "AJ2");
                cells.Value2 = Cart.SelectedPhaseData;

                cells = tempSht.get_Range("A5", "AJ5");
                cells.Value2 = Cart.SelectedPhaseUserData;

                #endregion

                #region ASSEMBLY INFORMATION
                ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                #endregion

                #region PARTS INFORMATION
                PARTSINFO(exWB, ref tempSht, ref cells, false);
                #endregion

                //RUN the macro now.
                string TheMacroName = "Report_GAL";

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nstarted, please wait..";
                    PassStringArray(null, newArg);
                }

                try
                {
                    exWB.Application.Run(TheMacroName, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value);

                }
                catch (Exception epp)
                {
                    MessageBox.Show(epp.Message);
                }

                Clipboard.Clear();
                Thread.Sleep(250);

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nDone";
                    PassStringArray(null, newArg);
                }

                //exApp.Visible = true;
                //exWB.Save();
                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "All reports created successfully..";
                    PassStringArray(null, newArg);
                }
            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;
        }

        public static bool WriteToExcelSKID(Excel.Application exApp,string ReportName, string TheJobFolderName, string PhaseId, string PhaseRevId)
        {
            bool result = false;

            bool isRRRequred = false;

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterSKIDFileName);

            try
            {
                Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevId));
                Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevId));

                exApp.Visible = false;

                //JOB INFORMATION
                #region JOB INFO
                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("JobInfo");
                tempSht.Select(Missing.Value);
                tempSht.Activate();

                Excel.Range cells = tempSht.get_Range("A2", "AJ2");
                cells.Value2 = Cart.SelectedPhaseData;

                cells = tempSht.get_Range("A5", "AJ5");
                cells.Value2 = Cart.SelectedPhaseUserData;

                #endregion

                #region ASSEMBLY INFORMATION
                ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                #endregion

                #region PARTS INFORMATION
                PARTSINFO(exWB, ref tempSht, ref cells, false);
                #endregion

                //RUN the macro now.
                string TheMacroName = "Report_SKID";

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nstarted, please wait..";
                    PassStringArray(null, newArg);
                }

                try
                {
                    exWB.Application.Run(TheMacroName, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value);

                }
                catch (Exception epp)
                {
                    MessageBox.Show(epp.Message);
                }

                Clipboard.Clear();
                Thread.Sleep(250);

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nDone";
                    PassStringArray(null, newArg);
                }

                //exApp.Visible = true;
                //exWB.Save();
                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

                if (!isRRRequred && PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "All reports created successfully..";
                    PassStringArray(null, newArg);
                }
            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;
        }

        public static bool WriteToExcelTUP(Excel.Application exApp, string ReportName, string TheJobFolderName, string PhaseId, string PhaseRevId)
        {
            bool result = false;

            bool isRRRequred = false;

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterTUPFileName);

            try
            {
                Cart.AllTUPaintData = DBClasses.DBReader.GetFullTUPaintData(PhaseId, int.Parse(PhaseRevId));

                exApp.Visible = false;

                //JOB INFORMATION
                #region JOB INFO
                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("JobInfo");
                tempSht.Select(Missing.Value);
                tempSht.Activate();

                Excel.Range cells = tempSht.get_Range("A2", "AJ2");
                cells.Value2 = Cart.SelectedPhaseData;

                cells = tempSht.get_Range("A5", "AJ5");
                cells.Value2 = Cart.SelectedPhaseUserData;

                #endregion

                #region PAINT INFORMATION
                //PAINT FINISH INFORMATION
                TUPINFO(exWB, ref tempSht, ref cells);
                #endregion

                //RUN the macro now.
                string TheMacroName = "Report_TUP";

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nstarted, please wait..";
                    PassStringArray(null, newArg);
                }

                try
                {
                    exWB.Application.Run(TheMacroName, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value);

                }
                catch (Exception epp)
                {
                    MessageBox.Show(epp.Message);
                }

                Clipboard.Clear();
                Thread.Sleep(250);

                if (PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = TheMacroName + "\nDone";
                    PassStringArray(null, newArg);
                }

                //exApp.Visible = true;
                //exWB.Save();
                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

                if (!isRRRequred && PassStringArray != null)
                {
                    PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                    newArg.SelectedString = "All reports created successfully..";
                    PassStringArray(null, newArg);
                }
            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;
        }


        public static bool WriteToExcel_ForMaterialList(Excel.Application exApp, DataGridView dgvSelectedPhaseData, out KryptonDataGridView AllIgnoredPhaseIds)
        {
            bool result = false;
            string PhaseId = string.Empty;
            string PhaseRevId = string.Empty;
            AllIgnoredPhaseIds = new KryptonDataGridView();

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterFileName);

            try
            {
                for (int i = 0; i < dgvSelectedPhaseData.Rows.Count; i++)
                {
                    PhaseId = dgvSelectedPhaseData.Rows[i].Cells["PhaseId"].Value.ToString();
                    PhaseRevId = dgvSelectedPhaseData.Rows[i].Cells["PhaseRev"].Value.ToString();

                    Cart.AllAssemblyData = DBClasses.DBReader.GetFullAssmData(PhaseId, int.Parse(PhaseRevId));
                    Cart.AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(PhaseId, int.Parse(PhaseRevId));
                    Cart.AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(PhaseId, int.Parse(PhaseRevId));
                    Cart.AllPanelCodeData = DBClasses.DBReader.GetFullPanelCodeData(PhaseId, int.Parse(PhaseRevId));


                    exApp.Visible = true;

                    Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("Assembly");
                    Excel.Range cells = tempSht.get_Range("A2", "AJ2");

                    #region ASSEMBLY INFORMATION
                    ASSEMBLYINFO(exWB, ref tempSht, ref cells, false);
                    #endregion

                    #region PARTS INFORMATION
                    PARTSINFO(exWB, ref tempSht, ref cells, false);
                    #endregion

                    #region BUYOUT INFORMATION
                    BUYOUTINFO(exWB, ref tempSht, ref cells, false);
                    #endregion

                    //PANEL INFORMATION
                    #region PANELCODE INFORMATION
                    PANELCODE(exWB, ref tempSht, ref cells, false);
                    #endregion

                    result = true;
                }

                if (result)
                {
                    //RUN the macro now.
                    string TheMacroName = "Report_Bulk_Material_List";

                    try
                    {
                        exWB.Application.Run(TheMacroName, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value);

                    }
                    catch (Exception epp)
                    {
                        MessageBox.Show(epp.Message);
                    }
                }

                Clipboard.Clear();
                Thread.Sleep(250);

                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;
        }
        public static bool WriteToExcel_ForMaterialList(Excel.Application exApp, string TheOutPutFile)
        {
            bool result = false;
            string PhaseId = string.Empty;
            string PhaseRevId = string.Empty;

            Excel.Workbook exWB = exApp.Workbooks.Open(Cart.BOMMasterFileName);

            try
            {
                exApp.Visible = false;

                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("Assembly");
                Excel.Range cells = tempSht.get_Range("A1", "A1");
                cells.Value2 = TheOutPutFile;

                #region ASSEMBLY INFORMATION
                ASSEMBLYINFO(exWB, ref tempSht, ref cells, true);
                #endregion

                #region PARTS INFORMATION
                PARTSINFO(exWB, ref tempSht, ref cells, true);
                #endregion

                #region BUYOUT INFORMATION
                BUYOUTINFO(exWB, ref tempSht, ref cells, true);
                #endregion

                //PANEL INFORMATION
                #region PANELCODE INFORMATION
                PANELCODE(exWB, ref tempSht, ref cells, true);
                #endregion

                result = true;

                if (result)
                {
                    //RUN the macro now.
                    string TheMacroName = "Report_Bulk_Material_List";

                    try
                    {
                        exWB.Application.Run(TheMacroName, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                         Missing.Value, Missing.Value);

                    }
                    catch (Exception epp)
                    {
                        MessageBox.Show(epp.Message);
                    }
                }

                Clipboard.Clear();
                Thread.Sleep(250);

                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);

                //<<if all above satisfied..>>
                result = true;

            }
            catch (Exception ex)
            {
                if (exWB != null)
                    exWB.Close(false, Missing.Value, Missing.Value);

                ReleaseObject(exWB);

                MessageBox.Show(ex.Message);
                result = false;
            }

            return result;
        }


        private static void FIN_ASSEMBLYPARTINFO(Excel.Workbook exWB)
        {
            int i = 2;

            Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("AssemblyPartList");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            foreach (DataRow dr in Cart.All_FIN_AssemblyPartData.Rows)
            {
                Excel.Range cells = tempSht.get_Range("A" + i, "Z" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }

            //--
            i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("AssemblyList");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            foreach (DataRow dr in Cart.All_FIN_AssemblyData.Rows)
            {
                Excel.Range cells = tempSht.get_Range("A" + i, "U" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }
        private static void FIN_PANELTRIMINFO(Excel.Workbook exWB)
        {
            int i = 2;

            Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PanelTrim");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            foreach (DataRow dr in Cart.All_FIN_PanelTrimData.Rows)
            {
                Excel.Range cells = tempSht.get_Range("A" + i, "AD" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }
        private static void FIN_PRODUCTIONDONEINFO(Excel.Workbook exWB)
        {
            int i = 2;

            Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("ProductionCompleted");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            foreach (DataRow dr in Cart.Full_ReleasedBomData.Rows)
            {
                Excel.Range cells = tempSht.get_Range("A" + i, "J" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }

            //try
            //{
            //    exWB.Application.Run("FG_FORMAT", Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //                                     Missing.Value, Missing.Value);

            //}
            //catch (Exception epp)
            //{
            //    MessageBox.Show(epp.Message);
            //}
        }
        private static void FIN_BUYOUTINFO(Excel.Workbook exWB)
        {
            int i = 2;

            Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("BuyOutList");
            tempSht.Select(Missing.Value);
            tempSht.Activate();


            foreach (DataRow dr in Cart.All_FIN_BuyoutData.Rows)
            {
                Excel.Range cells = tempSht.get_Range("A" + i, "T" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }


        private static void SaveAsTheReport(Excel.Application exApp, string SelectedItemName, string FileNameWithPath)
        {

            try
            {
                string TheSheetName = FileNameWithPath + "\\" + SelectedItemName + ".xlsm";
                string TheXLWorkSheetName = "";

                if (SelectedItemName == "Assembly_Part_List")
                    TheXLWorkSheetName = "APL";
                else if (SelectedItemName == "Main_Assembly_List_1")
                    TheXLWorkSheetName = "AL1";
                else if (SelectedItemName == "Main_Assembly_List_2")
                    TheXLWorkSheetName = "AL2";
                else if (SelectedItemName == "Shipping_List")
                    TheXLWorkSheetName = "SHL";
                else if (SelectedItemName == "Cold_Formed_List")
                    TheXLWorkSheetName = "CFL";
                else if (SelectedItemName == "Secondary_Parts_List")
                    TheXLWorkSheetName = "SEC";
                else if (SelectedItemName == "Material_List")
                    TheXLWorkSheetName = "MAT";
                else if (SelectedItemName == "BuyOut_List")
                    TheXLWorkSheetName = "BOL";
                else if (SelectedItemName == "Decking_Panel_List")
                    TheXLWorkSheetName = "DPL";
                else if (SelectedItemName == "Sheeting_Panel_List")
                    TheXLWorkSheetName = "SHT";
                else if (SelectedItemName == "Trim_List")
                    TheXLWorkSheetName = "TRM";
                else if (SelectedItemName == "Paint_And_Finish_Details")
                    TheXLWorkSheetName = "PAI";

                if (File.Exists(TheSheetName))
                    File.Delete(TheSheetName);

                File.Copy(Cart.BOMMasterFileName, TheSheetName, true);

                Excel.Workbook exWB = exApp.Workbooks.Open(TheSheetName);
                //exWB = (Excel.Workbook)(exApp.Workbooks.Open(TheSheetName, 0, false, 5, "", "", true, Excel.XlPlatform.xlWindows, "\t", false, false, 0, true, 0, 0));

                Excel.Worksheet tempSht = (Excel.Worksheet)exWB.Sheets.get_Item(TheXLWorkSheetName);
                tempSht.Select(Missing.Value);

                exApp.ActiveWindow.Activate();
                tempSht.Activate();

                //exApp.DisplayAlerts = false;
                //for (int i = exApp.ActiveWorkbook.Worksheets.Count; i > 0; i--)
                //{
                //    Worksheet wkSheet = (Worksheet)exApp.ActiveWorkbook.Worksheets[i];
                //    if (wkSheet.Name != TheXLWorkSheetName)
                //    {
                //        wkSheet.Delete();
                //    }
                //}

                //exApp.DisplayAlerts = true;

                exWB.Application.Run("SheetHide", TheXLWorkSheetName,
                                                     Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                                                     Missing.Value, Missing.Value);
                exWB.Save();
                exWB.Close(false, Missing.Value, Missing.Value);
                ReleaseObject(exWB);
                Thread.Sleep(300);

            }
            catch (Exception ep)
            {
                MessageBox.Show(ep.Message);
                //exWB.Close(false, Missing.Value, Missing.Value);
                //ReleaseObject(exWB);
            }
        }

        private static void TUPINFO(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells)
        {
            int i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PaintFinish");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllTUPaintData.Rows) 
            {
                cells = tempSht.get_Range("A" + i, "L" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }
        private static void PAINTINFO(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells)
        {
            int i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PaintFinish");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllPaintFinishData.Rows)
            {
                cells = tempSht.get_Range("A" + i, "J" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
            //PAINT FINISH SEC INFORMATION
            i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PaintFinishSec");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllPaintFinishDataSec.Rows)
            {
                cells = tempSht.get_Range("A" + i, "J" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
            //SURF Treat INFORMATION
            i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("SurfaceT");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllSurfaceTreatData_Pri.Rows)
            {
                cells = tempSht.get_Range("A" + i, "F" + i);
                cells.Value2 = dr.ItemArray;
                break;
                i++;
            }
            //SURF Treat Sec INFORMATION
            i = 4;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("SurfaceT");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllSurfaceTreatData_Sec.Rows)
            {
                cells = tempSht.get_Range("A" + i, "F" + i);
                cells.Value2 = dr.ItemArray;
                break;
                i++;
            }
        }
        private static void PANELRECORDS(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells)
        {
            int i = 2;
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PanelRecords");
            tempSht.Select(Missing.Value);
            tempSht.Activate();
            foreach (DataRow dr in Cart.AllDeckingPanelData.Rows)
            {
                cells = tempSht.get_Range("A" + i, "U" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }


        private static void PANELCODE(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells, bool IsMat)
        {
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("PanelCode");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            Excel.Range lastCell = tempSht.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);
            
            int i = 2;            
            if (IsMat) i = lastCell.Row + 1;

            foreach (DataRow dr in Cart.AllPanelCodeData.Rows)
            {
                cells = tempSht.get_Range("A" + i, "AF" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }

        }
        private static void BUYOUTINFO(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells, bool IsMat)
        {
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("Buyout");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            Excel.Range lastCell = tempSht.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);

            int i = 2;
            if (IsMat) i = lastCell.Row + 1;

            foreach (DataRow dr in Cart.AllBuyoutData.Rows)
            {
                cells = tempSht.get_Range("B" + i, "V" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }
        private static void ASSEMBLYINFO(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells, bool IsMat)
        {
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("Assembly");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            Excel.Range lastCell = tempSht.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);

            int i = 2;
            if (IsMat) i = lastCell.Row + 1;

            foreach (DataRow dr in Cart.AllAssemblyData.Rows)
            {
                cells = tempSht.get_Range("B" + i, "W" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }
        }
        private static void PARTSINFO(Excel.Workbook exWB, ref Excel.Worksheet tempSht, ref Excel.Range cells, bool IsMat)
        {
            tempSht = (Excel.Worksheet)exWB.Sheets.get_Item("Parts");
            tempSht.Select(Missing.Value);
            tempSht.Activate();

            Excel.Range lastCell = tempSht.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell, Type.Missing);

            int i = 2;
            if (IsMat) i = lastCell.Row + 1;

            foreach (DataRow dr in Cart.AllAssemblyPartData.Rows)
            {
                cells = tempSht.get_Range("B" + i, "AA" + i);
                cells.Value2 = dr.ItemArray;

                i++;
            }

        }



        private static void CorrectJobNumberAndAreaCode(ref string JobNumber, ref string AreaCode)
        {
            string TempJobNo = JobNumber;

            if (!Cart.IsDoubleValue(TempJobNo))
            {
                JobNumber = AreaCode;
                AreaCode = TempJobNo;
            }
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
    }
}