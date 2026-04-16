using AppCode;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices.WindowsRuntime;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM
{
    public partial class MainForm : Form
    {
        public static event PrmDelegates.ePrmCustomHandler MainPassStringArray;

        public bool FormReturn = false;

        public MainForm()
        {
            InitializeComponent();
            this.TopLevel = false;
        }

        private void MainForm_Load(object sender, EventArgs e)
        {

        }

        public void AfterLoading()
        {
            //string ThePhaseId = ExcelRelated.AllPhaseData.Rows[0]["PHASEID"].ToString();
            //string ThePhaseRev = ExcelRelated.AllPhaseData.Rows[0]["PHASEREV"].ToString();

            //cbPhaseId.Items.Add(ThePhaseId + "-R" + ThePhaseRev);
            //cbPhaseId.SelectedIndex = 0;

            //CalculateTheWeight();

            //lblEstWt.Text = Cart.ThePimEstWt;


            

            lblResult.Text = "All datas for the selected phase is ready to release now.";
        }

        private void btnBackToSel_Click(object sender, EventArgs e)
        {

            if (MainPassStringArray != null)
            {
                PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                newArg.SelectedString = "MainBack";
                MainPassStringArray(null, newArg);
                Application.DoEvents();
            }

            //FormReturn = true;
            //this.Close();
        }
       
        private void btnVerifyAssmData_Click(object sender, EventArgs e)
        {
            if (MainPassStringArray != null)
            {
                PrmDelegates.ePrmCustomEventArg newArg = new PrmDelegates.ePrmCustomEventArg();
                newArg.SelectedString = "MainVerify";
                MainPassStringArray(null, newArg);
                Application.DoEvents();
            }          
        }

        private void sc003_EnabledChanged(object sender, EventArgs e)
        {
            //if (!sc003.Enabled)
            //{
            //    btnVerifyShtData.BackColor = SystemColors.Control;
            //    btnVerifyTrimData.BackColor = SystemColors.Control;
            //}
            //else
            //{
            //    btnVerifyShtData.BackColor = Color.DodgerBlue;
            //    btnVerifyTrimData.BackColor = Color.DodgerBlue;
            //}

        }

        private void dgvAssmPositions_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //AssemblyPartList showTheTableData = new AssemblyPartList();
            //showTheTableData.btnApproveData.Visible = false;
            //showTheTableData.btnBackToSel.Visible = false;
            //showTheTableData.ShowDialog();
        }

        private void dgvAssmPositions_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvAssmPositions.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            if (dgvAssmPositions.RowHeadersWidth < (int)(size.Width + 16))
                dgvAssmPositions.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.Black;
            e.Graphics.DrawString(strRowNumber, dgvAssmPositions.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 12, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }

        private void dgvBOPositions_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvBOPositions.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            if (dgvBOPositions.RowHeadersWidth < (int)(size.Width + 16))
                dgvBOPositions.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.Black;
            e.Graphics.DrawString(strRowNumber, dgvBOPositions.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 12, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void dgvBOPositions_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //BuyOutList showTheTableData = new BuyOutList();
            //showTheTableData.btnApproveData.Visible = false;
            //showTheTableData.btnBackToSel.Visible = false;
            //showTheTableData.ShowDialog();
        }

        private void dgvShtPositions_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvShtPositions.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            if (dgvShtPositions.RowHeadersWidth < (int)(size.Width + 16))
                dgvShtPositions.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.Black;
            e.Graphics.DrawString(strRowNumber, dgvShtPositions.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 12, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }

        private void btnCheck_Click(object sender, EventArgs e)
        {
            //string[] sqlQueries = new string[0];

            //if (AppCode.Cart.CheckPhaseData(ref sqlQueries))
            //{
            //    if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
            //        btnUploadtoDB.Enabled = true;
            //    else
            //        btnUploadtoDB.Enabled = false;
            //}
            //else
            //    btnUploadtoDB.Enabled = false;
        }


        //----------------------------------------------------------------------------------------------------------RELEASE-----------------------------

        private void btnRelease_Click(object sender, EventArgs e)
        {
            //DialogResult dr = MessageBox.Show("Do you want to release the selected phase to PPD..?",
            //                     "RELEASE to PPD!", MessageBoxButtons.YesNo, MessageBoxIcon.Information);

            //if (dr == DialogResult.Yes)
            //{
            //    string ThePhaseId = Cart.AllPhaseData.Rows[0]["PHASEID"].ToString();
            //    int ThePhaseRev = int.Parse(Cart.AllPhaseData.Rows[0]["PHASEREV"].ToString());

            //    if (ReleaseTheSelectedPhaseData(ThePhaseId, ThePhaseRev))
            //        EmailNotification(ThePhaseId, ThePhaseRev);
            //}

        }

        private bool ReleaseTheSelectedPhaseData(string ThePhaseId, int ThePhaseRev)
        {
            bool isSuccess = false;

            //Update_PhaseRelease
            lblResult.Text = "..";
            Application.DoEvents();

            btnRelease.Enabled = false;
            btnRelease.Text = "Released";

            string[] sqlQueries = new string[0];


            //if (DBClasses.DBUpdate.Update_PhaseRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev))
            //{
            //    if (DBClasses.DBUpdate.Update_PartDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev))
            //    {
            //        if (DBClasses.DBUpdate.Update_AssemblyDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev))
            //        {
            //            if (DBClasses.DBUpdate.Update_BuyoutDataRelease(ref sqlQueries, Cart.CurrentUserIni, ThePhaseId, ThePhaseRev))
            //            {
            //                if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
            //                {
            //                    lblResult.Text = ThePhaseId + " Phase released successfully";
            //                    isSuccess = true;
            //                }
            //                else
            //                {
            //                    isSuccess = false;
            //                    lblResult.Text = "Phase release Error ##";
            //                    btnRelease.Enabled = true;
            //                }
            //            }
            //        }
            //    }
            //}

            return isSuccess;
        }

        //-----------------------------------------------------------------------------------------------------------------------------------------------

        private void CalculateTheWeight()
        {
            string ThePhaseId = Cart.AllPhaseData.Rows[0]["PHASEID"].ToString();
            int ThePhaseRev = int.Parse(Cart.AllPhaseData.Rows[0]["PHASEREV"].ToString());

            //------------------------------------------------------------------------------------------------------------------
            DataTable AssmFinalData = DBClasses.DBReader.GetFullAssmData(ThePhaseId, ThePhaseRev);

            double theTotalQt = 0;
            double theTotalWt = 0;

            if (AssmFinalData.Rows.Count > 0)
            {
                dgvAssmPositions.DataSource = AssmFinalData;

                theTotalQt = Math.Round(double.Parse(AssmFinalData.Compute("Sum(ASSMQTY)", "").ToString()), 2);
                theTotalWt = Math.Round(double.Parse(AssmFinalData.Compute("Sum(ASSMTOTWEIGHT)", "").ToString()), 2);

                lblAssmQt.Text = theTotalQt.ToString();
                lblAssmWt.Text = theTotalWt.ToString();
            }

            //------------------------------------------------------------------------------------------------------------------
            //DataTable ShtFinalData = DBClasses.DBReader.GetFullDeckData(ThePhaseId, ThePhaseRev);
            //dgvShtPositions.DataSource = ShtFinalData;


            //------------------------------------------------------------------------------------------------------------------
            DataTable BuyoutFinalData = DBClasses.DBReader.GetFullBuyoutData(ThePhaseId, ThePhaseRev);

            if (BuyoutFinalData.Rows.Count > 0)
            {
                dgvBOPositions.DataSource = BuyoutFinalData;

                double theTempTotalQt = Math.Round(double.Parse(BuyoutFinalData.Compute("Sum(BOQTY)", "").ToString()), 2);
                double theTempTotalWt = Math.Round(double.Parse(BuyoutFinalData.Compute("Sum(BOTOTALWT)", "").ToString()), 2);

                lblBoQt.Text = theTempTotalQt.ToString();
                lblBoWt.Text = theTempTotalWt.ToString();

                lblPhaseQt.Text = (theTotalQt + theTempTotalQt).ToString();
                lblPhaseWt.Text = (theTotalWt + theTempTotalWt).ToString();
            }
        }

        //private void btnUploadtoDB_Click(object sender, EventArgs e)
        //{
        //    string[] sqlQueries = new string[0];

        //    lblResult.Text = "Started..";
        //    btnRelease.Enabled = false;
        //    btnRelease.BackColor = Color.White;

        //    bool isSuccess = false;

        //    if (AppCode.Cart.CheckPhaseData(ref sqlQueries))
        //    {
        //        lblResult.Text = "Phase data sorted.\nPart data sorting started...";
        //        Application.DoEvents();

        //        DataTable PartModifiedData = new DataTable();
        //        DataTable AssmModifiedData = new DataTable();
        //        DataTable BOModifiedData = new DataTable();
        //        DataTable DeckModifiedData = new DataTable();

        //        if (ExcelRelated.AllDeckingPanelData.Rows.Count <= 0) isSuccess = true;
        //        else isSuccess = TheDeckingPanelUpload(ref sqlQueries, ref DeckModifiedData);

        //        if (isSuccess)
        //        {
        //            lblResult.Text = "Decking data sorted.";
        //            Application.DoEvents();


        //            //PartModifiedData will be filled if the revision is > 0, then that parts' assembly also need to revise.
        //            if (ExcelRelated.AllAssemblyPartData.Rows.Count <= 0) isSuccess = true;
        //            else isSuccess = ThePartBomUpload(ref sqlQueries, ref PartModifiedData);

        //            if (isSuccess)
        //            {
        //                lblResult.Text = "Part data sorted..";
        //                Application.DoEvents();


        //                //PartModifiedData will be passed to assembly to revise the assembly data.
        //                if (ExcelRelated.AllAssemblyData.Rows.Count <= 0) isSuccess = true;
        //                else isSuccess = TheAssmBomUpload(ref sqlQueries, PartModifiedData, ref AssmModifiedData);

        //                if (isSuccess)
        //                {
        //                    lblResult.Text = "Assembly data sorted.";
        //                    Application.DoEvents();


        //                    //buyout check and upload
        //                    if (ExcelRelated.AllBuyoutData.Rows.Count <= 0) isSuccess = true;
        //                    else isSuccess = TheBuyoutUpload(ref sqlQueries, ref BOModifiedData);

        //                    if (isSuccess)
        //                    {
        //                        lblResult.Text = "BO data sorted.";
        //                        Application.DoEvents();


        //                        //Finally Execute the query - and commit the transaction.
        //                        if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
        //                        {
        //                            if (AssmModifiedData.Rows.Count > 0)
        //                                dgvAssmPositions.DataSource = AssmModifiedData;

        //                            if (BOModifiedData.Rows.Count > 0)
        //                                dgvBOPositions.DataSource = BOModifiedData;

        //                            if (DeckModifiedData.Rows.Count > 0)
        //                                dgvShtPositions.DataSource = DeckModifiedData;


        //                            CalculateTheWeight();


        //                            lblResult.Text = "All data uploaded.";
        //                            btnRelease.Enabled = true;
        //                            btnRelease.BackColor = Color.Aquamarine;

        //                            lblUpd.Visible = true;
        //                        }
        //                        else
        //                        {
        //                            lblResult.Text = "Assembly/Part data/Buyout/DeckingPanel data upload Error ##";
        //                            lblUpd.Visible = false;
        //                        }

        //                    }
        //                }
        //            }
        //        }
        //        else
        //        {
        //            lblResult.Text = "Unable to upload the selected phase revision";
        //            btnUploadtoDB.Enabled = false;
        //        }
        //    }
        //}
        //private bool TheDeckingPanelUpload(ref string[] sqlQueries, ref DataTable DeckModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = ExcelRelated.AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(ExcelRelated.AllPhaseData.Rows[0]["PHASEREV"].ToString());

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
        //private bool TheBuyoutUpload(ref string[] sqlQueries, ref DataTable BOModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = ExcelRelated.AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(ExcelRelated.AllPhaseData.Rows[0]["PHASEREV"].ToString());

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
        //private bool TheAssmBomUpload(ref string[] sqlQueries, DataTable PartModifiedDat, ref DataTable AssmModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = ExcelRelated.AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(ExcelRelated.AllPhaseData.Rows[0]["PHASEREV"].ToString());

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
        //private bool ThePartBomUpload(ref string[] sqlQueries, ref DataTable PartModifiedData)
        //{
        //    bool isSuccess = false;
        //    string ThePhaseId = ExcelRelated.AllPhaseData.Rows[0]["PHASEID"].ToString();
        //    int ThePhaseRev = int.Parse(ExcelRelated.AllPhaseData.Rows[0]["PHASEREV"].ToString());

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


        //private DataTable RevisionCheckedAssmlyData(string PhaseId, int PhaseRev, DataTable PartModifiedDat)
        //{
        //    DataTable EarlierTable = new DataTable();

        //    List<string> AllModifiedAssmPos = new List<string>(); // to know all modified assembly marks -> to avoid repeated data

        //    DataTable theCurrentXlTable = ExcelRelated.AllAssemblyData;
        //    DataTable TheResultTable = theCurrentXlTable.Clone();

        //    if (PhaseRev == 0) // THE RAW DATA
        //    {
        //        TheResultTable = theCurrentXlTable;//same
        //    }
        //    else // CHECK FOR MODIFIED OR DELETED DATA
        //    {

        //        EarlierTable = DBClasses.DBReader.GetTheSelectedAssmData(PhaseId, PhaseRev);

        //        if (EarlierTable.Rows.Count > 0)
        //        {
        //            //CHECK FOR MODIFIED OR DELETED DATA
        //            //COMPARE EARLIER DATA WITH THE NEW DATA.
        //            //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
        //            //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

        //            var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
        //                                    (dr2 => dr1.Field<string>("ASSMPOS") == dr2.Field<string>("ASSMPOS") &&
        //                                            dr1.Field<decimal>("ASSMQTY") == dr2.Field<decimal>("ASSMQTY") &&
        //                                            dr1.Field<string>("ASSMNAME") == dr2.Field<string>("ASSMNAME") &&
        //                                            dr1.Field<string>("ASSMPROFILE") == dr2.Field<string>("ASSMPROFILE") &&
        //                                            dr1.Field<decimal>("ASSMTOTAREA") == dr2.Field<decimal>("ASSMTOTALAREA") &&
        //                                            dr1.Field<decimal>("ASSMTOTWEIGHT") == dr2.Field<decimal>("ASSMTOTALWEIGHT") &&
        //                                            dr1.Field<string>("ASSMADDNOTES") == dr2.Field<string>("ASSMADDITIONALNOTES")));

        //            if (datarows_in_dt1_only.Count() > 0)
        //            {
        //                DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
        //                for (int i = 0; i < ComparedTable.Rows.Count; i++)
        //                {
        //                    object[] oldRowData = ComparedTable.Rows[i].ItemArray;

        //                    string TheAssmPos = ComparedTable.Rows[i]["ASSMPOS"].ToString();

        //                    DataRow[] foundRows = theCurrentXlTable.Select("ASSMPOS Like '" + TheAssmPos + "'");

        //                    if (foundRows.Length > 0)
        //                    {
        //                        object[] NewRowData = foundRows[0].ItemArray;

        //                        NewRowData[2] = PhaseRev;
        //                        NewRowData[12] = "MODIFIED";
        //                        NewRowData[13] = "EDP";
        //                        TheResultTable.Rows.Add(NewRowData);
        //                        AllModifiedAssmPos.Add(TheAssmPos);
        //                    }
        //                    else
        //                    {
        //                        oldRowData[2] = PhaseRev;
        //                        oldRowData[12] = "DELETED";
        //                        oldRowData[13] = "EDP";
        //                        TheResultTable.Rows.Add(oldRowData);
        //                        AllModifiedAssmPos.Add(TheAssmPos);
        //                    }
        //                }
        //            }

        //            //CHECK FOR NEW DATA
        //            //COMPARE NEW DATA WITH THE EARLIER DATA.
        //            //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

        //            var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
        //                                        (dr2 => dr1.Field<string>("ASSMPOS") == dr2.Field<string>("ASSMPOS")));


        //            if (datarows_in_dt2_only.Count() > 0)
        //            {
        //                DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

        //                for (int i = 0; i < ComparedTable2.Rows.Count; i++)
        //                {
        //                    object[] NewRowData = ComparedTable2.Rows[i].ItemArray;
        //                    TheResultTable.Rows.Add(NewRowData);
        //                    AllModifiedAssmPos.Add(NewRowData[1].ToString());
        //                }
        //            }

        //            //LAST CHECK FOR ALL THE MODIFIED 'PART'POSITIONS IN ASSEMBLY DATA, MARK AS MODIFIED.
        //            for (int i = 0; i < PartModifiedDat.Rows.Count; i++)
        //            {
        //                string TheAssmPos = PartModifiedDat.Rows[i]["PARTASSEMBLYPOS"].ToString();

        //                if (!AllModifiedAssmPos.Contains(TheAssmPos))
        //                {
        //                    DataRow[] efoundRows = EarlierTable.Select("ASSMPOS Like '" + TheAssmPos + "'");

        //                    if (efoundRows.Length > 0)
        //                    {
        //                        object[] NewRowData = efoundRows[0].ItemArray;

        //                        NewRowData[2] = PhaseRev;
        //                        NewRowData[12] = "MODIFIED";

        //                        TheResultTable.Rows.Add(NewRowData);
        //                        AllModifiedAssmPos.Add(TheAssmPos);
        //                    }
        //                    else
        //                    {
        //                        //NEW DATA - so already added.
        //                    }
        //                }
        //            }
        //        }
        //        else
        //        {
        //            for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
        //            {
        //                TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
        //            }
        //        }
        //    }

        //    return TheResultTable;

        //}
        //private DataTable RevisionCheckedPartData(string PhaseId, int PhaseRev)
        //{
        //    DataTable EarlierTable = new DataTable();

        //    DataTable theCurrentXlTable = ExcelRelated.AllAssemblyPartData;
        //    DataTable TheResultTable = theCurrentXlTable.Clone();

        //    if (PhaseRev == 0) // THE RAW DATA
        //    {
        //        TheResultTable = theCurrentXlTable;//same
        //    }
        //    else // CHECK FOR MODIFIED OR DELETED DATA
        //    {

        //        EarlierTable = DBClasses.DBReader.GetTheSelectedPartData(PhaseId, PhaseRev);

        //        if (EarlierTable.Rows.Count > 0)
        //        {

        //            //CHECK FOR MODIFIED OR DELETED DATA
        //            //COMPARE EARLIER DATA WITH THE NEW DATA.
        //            //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
        //            //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'
        //            var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
        //                                        (dr2 => dr1.Field<string>("PARTASSMPOS") == dr2.Field<string>("PARTASSEMBLYPOS") &&
        //                                                dr1.Field<string>("PARTPOS") == dr2.Field<string>("PARTPOS") &&
        //                                                dr1.Field<decimal>("PARTQTY") == dr2.Field<decimal>("PARTQTY") &&
        //                                                dr1.Field<decimal>("PARTTOTQTY") == dr2.Field<decimal>("PARTTOTALQTY") &&
        //                                                dr1.Field<string>("PARTPROFILE") == dr2.Field<string>("PARTPROFILE") &&
        //                                                dr1.Field<decimal>("PARTLENGTH") == dr2.Field<decimal>("PARTLENGTH") &&
        //                                                dr1.Field<string>("PARTMATERIAL") == dr2.Field<string>("PARTMATERIAL") &&
        //                                                dr1.Field<decimal>("PARTTOTWEIGHT") == dr2.Field<decimal>("PARTTOTALWEIGHT") &&
        //                                                dr1.Field<string>("ADDITIONALNOTES") == dr2.Field<string>("ADDITIONALNOTES")));

        //            if (datarows_in_dt1_only.Count() > 0)
        //            {
        //                DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
        //                for (int i = 0; i < ComparedTable.Rows.Count; i++)
        //                {
        //                    object[] oldRowData = ComparedTable.Rows[i].ItemArray;

        //                    string TheAssmPos = ComparedTable.Rows[i]["PARTASSMPOS"].ToString();
        //                    string ThePartPos = ComparedTable.Rows[i]["PARTPOS"].ToString();

        //                    DataRow[] foundRows = theCurrentXlTable.Select("PARTASSEMBLYPOS Like '" + TheAssmPos + "' And PARTPOS Like '" + ThePartPos + "'");

        //                    if (foundRows.Length > 0)
        //                    {
        //                        object[] NewRowData = foundRows[0].ItemArray;

        //                        NewRowData[3] = PhaseRev;
        //                        NewRowData[16] = "MODIFIED";
        //                        TheResultTable.Rows.Add(NewRowData);
        //                    }
        //                    else
        //                    {
        //                        oldRowData[3] = PhaseRev;
        //                        oldRowData[16] = "DELETED";
        //                        oldRowData[17] = "EDP";
        //                        TheResultTable.Rows.Add(oldRowData);
        //                    }
        //                }
        //            }

        //            //CHECK FOR NEW DATA
        //            //COMPARE NEW DATA WITH THE EARLIER DATA.
        //            //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

        //            var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
        //                                        (dr2 => dr1.Field<string>("PARTASSEMBLYPOS") == dr2.Field<string>("PARTASSMPOS") &&
        //                                                dr1.Field<string>("PARTPOS") == dr2.Field<string>("PARTPOS")));

        //            if (datarows_in_dt2_only.Count() > 0)
        //            {
        //                DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

        //                for (int i = 0; i < ComparedTable2.Rows.Count; i++)
        //                {
        //                    TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
        //                }
        //            }
        //        }
        //        else
        //        {
        //            for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
        //            {
        //                TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
        //            }
        //        }
        //    }

        //    return TheResultTable;
        //}
        //private DataTable RevisionCheckedBOData(string PhaseId, int PhaseRev)
        //{
        //    DataTable EarlierTable = new DataTable();

        //    DataTable theCurrentXlTable = ExcelRelated.AllBuyoutData;
        //    DataTable TheResultTable = theCurrentXlTable.Clone();

        //    if (PhaseRev == 0) // THE RAW DATA
        //    {
        //        TheResultTable = theCurrentXlTable;//same
        //    }
        //    else // CHECK FOR MODIFIED OR DELETED DATA
        //    {

        //        EarlierTable = DBClasses.DBReader.GetTheSelectedBuyoutData(PhaseId, PhaseRev);

        //        if (EarlierTable.Rows.Count > 0)
        //        {
        //            //CHECK FOR MODIFIED OR DELETED DATA
        //            //COMPARE EARLIER DATA WITH THE NEW DATA.
        //            //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
        //            //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

        //            var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
        //                                    (dr2 => dr1.Field<string>("BOPOS") == dr2.Field<string>("BOPOS") &&
        //                                            dr1.Field<decimal>("BOQTY") == dr2.Field<decimal>("BOQTY") &&
        //                                            dr1.Field<string>("BODESCRIPTION") == dr2.Field<string>("BODESCRIPTION") &&
        //                                            dr1.Field<decimal>("BOTOTALWT") == dr2.Field<decimal>("BOTOTALWT") &&
        //                                            dr1.Field<string>("BOITEMCODE") == dr2.Field<string>("BOITEMCODE") &&
        //                                            dr1.Field<string>("BOADDITIONALNOTES") == dr2.Field<string>("BOADDITIONALNOTES")));

        //            if (datarows_in_dt1_only.Count() > 0)
        //            {
        //                DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
        //                for (int i = 0; i < ComparedTable.Rows.Count; i++)
        //                {
        //                    object[] oldRowData = ComparedTable.Rows[i].ItemArray;

        //                    string TheBOPos = ComparedTable.Rows[i]["BOPOS"].ToString();
        //                    string TheBOItemCode = ComparedTable.Rows[i]["BOITEMCODE"].ToString();

        //                    DataRow[] foundRows = theCurrentXlTable.Select("BOPOS Like '" + TheBOPos + "' And BOITEMCODE Like '" + TheBOItemCode + "'");

        //                    if (foundRows.Length > 0)
        //                    {
        //                        object[] NewRowData = foundRows[0].ItemArray;

        //                        NewRowData[2] = PhaseRev;
        //                        NewRowData[11] = "MODIFIED";
        //                        NewRowData[12] = "EDP";
        //                        TheResultTable.Rows.Add(NewRowData);
        //                    }
        //                    else
        //                    {
        //                        oldRowData[2] = PhaseRev;
        //                        oldRowData[11] = "DELETED";
        //                        oldRowData[12] = "EDP";
        //                        TheResultTable.Rows.Add(oldRowData);
        //                    }
        //                }
        //            }

        //            //CHECK FOR NEW DATA
        //            //COMPARE NEW DATA WITH THE EARLIER DATA.
        //            //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

        //            var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
        //                                        (dr2 => dr1.Field<string>("BOPOS") == dr2.Field<string>("BOPOS") &&
        //                                                dr1.Field<string>("BOITEMCODE") == dr2.Field<string>("BOITEMCODE")));

        //            if (datarows_in_dt2_only.Count() > 0)
        //            {
        //                DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

        //                for (int i = 0; i < ComparedTable2.Rows.Count; i++)
        //                {
        //                    TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
        //                }
        //            }
        //        }
        //        else
        //        {
        //            for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
        //            {
        //                TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
        //            }
        //        }
        //    }

        //    return TheResultTable;
        //}
        //private DataTable RevisionCheckedDeckData(string PhaseId, int PhaseRev)
        //{
        //    DataTable EarlierTable = new DataTable();

        //    DataTable theCurrentXlTable = ExcelRelated.AllDeckingPanelData;
        //    DataTable TheResultTable = theCurrentXlTable.Clone();

        //    if (PhaseRev == 0) // THE RAW DATA
        //    {
        //        TheResultTable = theCurrentXlTable;//same
        //    }
        //    else  //CHECK FOR MODIFIED OR DELETED DATA
        //    {

        //        EarlierTable = DBClasses.DBReader.GetTheSelectedDeckData(PhaseId, PhaseRev);

        //        if (EarlierTable.Rows.Count > 0)
        //        {
        //            //CHECK FOR MODIFIED OR DELETED DATA
        //            //COMPARE EARLIER DATA WITH THE NEW DATA.
        //            //  IF EARLIER DATA NOT EXIST IN THE NEW DATA MEANS 'DELETED'
        //            //  IF EARLIER DATA IS MIMATCHING WITH NEW DATA MEANS 'MODIFIED'

        //            var datarows_in_dt1_only = EarlierTable.AsEnumerable().Where(dr1 => !theCurrentXlTable.AsEnumerable().Any
        //                                    (dr2 => dr1.Field<string>("panelmark") == dr2.Field<string>("panelmark") &&
        //                                            dr1.Field<string>("paneltype") == dr2.Field<string>("paneltype") &&
        //                                            dr1.Field<decimal>("unitweight") == dr2.Field<decimal>("unitweight") &&
        //                                            dr1.Field<string>("extgrade") == dr2.Field<string>("extgrade") &&
        //                                            dr1.Field<string>("extmatfinish") == dr2.Field<string>("extmatfinish") &&
        //                                            dr1.Field<string>("extprofile") == dr2.Field<string>("extprofile") &&
        //                                            dr1.Field<decimal>("extthk") == dr2.Field<decimal>("extthk") &&
        //                                            dr1.Field<decimal>("extwidth") == dr2.Field<decimal>("extwidth") &&
        //                                            dr1.Field<decimal>("extweight") == dr2.Field<decimal>("extweight")));

        //            if (datarows_in_dt1_only.Count() > 0)
        //            {
        //                DataTable ComparedTable = datarows_in_dt1_only.CopyToDataTable();
        //                for (int i = 0; i < ComparedTable.Rows.Count; i++)
        //                {
        //                    object[] oldRowData = ComparedTable.Rows[i].ItemArray;

        //                    string TheDPPos = ComparedTable.Rows[i]["panelmark"].ToString();

        //                    DataRow[] foundRows = theCurrentXlTable.Select("panelmark Like '" + TheDPPos + "'");

        //                    if (foundRows.Length > 0)
        //                    {
        //                        object[] NewRowData = foundRows[0].ItemArray;

        //                        NewRowData[1] = PhaseRev;
        //                        NewRowData[29] = "MODIFIED";
        //                        TheResultTable.Rows.Add(NewRowData);
        //                    }
        //                    else
        //                    {
        //                        oldRowData[1] = PhaseRev;
        //                        oldRowData[29] = "DELETED";
        //                        TheResultTable.Rows.Add(oldRowData);
        //                    }
        //                }
        //            }

        //            //CHECK FOR NEW DATA
        //            //COMPARE NEW DATA WITH THE EARLIER DATA.
        //            //  IF NEW DATA NOT EXIST IN EARLIER MEANS 'NEW'

        //            var datarows_in_dt2_only = theCurrentXlTable.AsEnumerable().Where(dr1 => !EarlierTable.AsEnumerable().Any
        //                                        (dr2 => dr1.Field<string>("panelmark") == dr2.Field<string>("panelmark") ));

        //            if (datarows_in_dt2_only.Count() > 0)
        //            {
        //                DataTable ComparedTable2 = datarows_in_dt2_only.CopyToDataTable();

        //                for (int i = 0; i < ComparedTable2.Rows.Count; i++)
        //                {
        //                    TheResultTable.Rows.Add(ComparedTable2.Rows[i].ItemArray);
        //                }
        //            }
        //        }
        //        else
        //        {
        //            for (int i = 0; i < theCurrentXlTable.Rows.Count; i++)
        //            {
        //                TheResultTable.Rows.Add(theCurrentXlTable.Rows[i].ItemArray);
        //            }
        //        }
        //    }

        //    return TheResultTable;
        //}

        //-----------------------------------------------------------------------------------------------------------------------------------------------

    }
}

