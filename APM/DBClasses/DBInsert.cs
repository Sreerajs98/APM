using AppCode;
using ICSharpCode.SharpZipLib.Zip;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.ComponentModel.Design.ObjectSelectorEditor;

namespace DBClasses
{
    class DBInsert
    {
        public static bool Insert_FAS_FromNCR_ReturnFile(ref string[] queries, string enquiryCode, string jobNo, string buildingNo, string phaseNo, string phaseRevNo,
                                                 string uploadType, int docRevNo, string sourcePath, string destinationPath, string rawFileName,
                                                 string fileSizeKB, string actionTag)
        {
            bool isSuccess = false;

            try
            {

                string phOnly = (phaseNo ?? "").Trim().ToUpper();

                if (phOnly.Contains("-"))
                {
                    string[] p = phOnly.Split(new char[] { '-' }, StringSplitOptions.RemoveEmptyEntries);
                    if (p.Length > 0)
                        phOnly = p[p.Length - 1];
                }

                if (phOnly.Length > 10 && phOnly.All(char.IsDigit) == false)
                {

                }

                string safeSource = (sourcePath ?? "").Replace("'", "''");
                string safeDest = (destinationPath ?? "").Replace("'", "''");
                string safeRaw = (rawFileName ?? "").Replace("'", "''");
                string safeUpload = (uploadType ?? "").Replace("'", "''");
                string safeEnq = (enquiryCode ?? "").Replace("'", "''");
                string safeJob = (jobNo ?? "").Replace("'", "''");
                string safeBld = (buildingNo ?? "").Replace("'", "''");

                int phRev = 0;
                int.TryParse(phaseRevNo, out phRev);

                string buildingRev = "NULL";
                string phasenumber = "NULL";
                string phaserevision = "NULL";

                if (!string.IsNullOrWhiteSpace(phOnly))
                {
                    buildingRev = "NULL";
                    phasenumber = "'" + phOnly + "'";
                    phaserevision = phRev.ToString();
                }
                else
                {

                    buildingRev = phRev.ToString();
                    phasenumber = "NULL";
                    phaserevision = "NULL";
                }

                // ---------- FILE_NAME pattern like FAS ----------

                string fileNameInternal = safeJob + "-" + safeBld;
                if (!string.IsNullOrWhiteSpace(phOnly))
                    fileNameInternal = fileNameInternal + "-" + phOnly;

                fileNameInternal = fileNameInternal + "_" + phRev.ToString() + "_" + docRevNo.ToString() + "_" + safeRaw;

                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"INSERT INTO Master_FAS (  [ACTION_BY]
                                                                          ,[SOURCE_PATH]
                                                                          ,[DESTINATION_PATH]
                                                                          ,[FILE_NAME]
                                                                          ,[ACTION]
                                                                          ,[ACTION_DATE]
                                                                          ,[ENQUIRY_CODE]
                                                                          ,[ENQUIRY_REV_NO]
                                                                          ,[JOB_NO]
                                                                          ,[JOB_REV_NO]
                                                                          ,[BUILDING_NO]
                                                                          ,[BUILDING_REV_NO]
                                                                          ,[PHASE_NO]
                                                                          ,[PHASE_REV_NO]
                                                                          ,[UPLOAD_TYPE]
                                                                          ,[DOC_REV_NO]
                                                                          ,[FILE_SIZE]
                                                                          ,[FILE_NAME_RAW]
                                                                         ) VALUES (" +
                    "'" + Environment.UserName + "', " +
                    "'" + safeSource + "', " +
                    "'" + safeDest + "', " +
                    "'" + fileNameInternal + "', " +
                    "'" + actionTag + "', " +
                    "Format (getdate(), 'yyyy-MM-dd hh:mm:ss tt'), " +
                    "'" + safeEnq + "', " +
                    "NULL, " +
                    "'" + safeJob + "', " +
                    "NULL, " +
                    "'" + safeBld + "', " +
                    buildingRev + ", " +
                    phasenumber + ", " +
                    phaserevision + ", " +
                    "'" + safeUpload + "', " +
                    "'" + docRevNo.ToString() + "', " +
                    "'" + fileSizeKB + "', " +
                    "'" + safeRaw + "')";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_FAS_FromNCR_ReturnFile " + ex.Message,
                    "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static bool Insert_NCRENGFAS(ref string[] queries, string NCRNo, string NCRYear, string EngFileName, string EngFilePath, string UploadType)
        {
            bool isSuccess = false;

            try
            {
                string safeEngFileName = (EngFileName ?? "").Replace("'", "''");
                string safeEngFilePath = (EngFilePath ?? "").Replace("'", "''");
                string safeUploadType = (UploadType ?? "").Replace("'", "''");

                string theUser = Cart.CurrentUserIni;
                string CurrentDateAndTime = DBClasses.DBReader.GetSqlDateTime("dd-MMM-yyyy HH:mm:ss");

                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] =
                    @"IF EXISTS (SELECT 1 
                         FROM [eEngineering].[dbo].[Master_NCRENGFAS] 
                         WHERE [NCRNO] = " + NCRNo + @" 
                           AND [NCRYear] = '" + NCRYear + @"'
                           AND [ENGFILENAME] = '" + safeEngFileName + @"'
                           AND ISNULL([UPLOADTYPE],'') = '" + safeUploadType + @"')
                      BEGIN
                          -- Same file name + same upload type for this NCR: update the path
                          UPDATE [eEngineering].[dbo].[Master_NCRENGFAS]
                          SET [ENGFILEPATH] = '" + safeEngFilePath + @"',
                              [UPLOADTYPE] = '" + safeUploadType + @"'
                          WHERE [NCRNO] = " + NCRNo + @" 
                            AND [NCRYear] = '" + NCRYear + @"'
                            AND [ENGFILENAME] = '" + safeEngFileName + @"'
                            AND ISNULL([UPLOADTYPE],'') = '" + safeUploadType + @"';
                      END
                      ELSE
                      BEGIN
                          INSERT INTO [eEngineering].[dbo].[Master_NCRENGFAS] ([NCRNO], [NCRYear], [ENGFILENAME], [ENGFILEPATH], [UPLOADTYPE], [UPLOADEDBY], [UPLOADEDON])
                          VALUES (" + NCRNo + ", " + NCRYear + ", '" + safeEngFileName + "', '" + safeEngFilePath + "', '" + safeUploadType + "', '" + theUser + "', '" + CurrentDateAndTime + @"');
                      END";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Master_NCRENGFAS " + ex.Message,
                                "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }


        public static bool Insert_NCRFAS(ref string[] queries, string NCRNo, string NCRYear, string FileName, string FilePath, string DesFilePath)
        {
            bool isSuccess = false;

            try
            {
                string theUser = Cart.CurrentUserIni;
                string CurrentDateAndTime = DBClasses.DBReader.GetSqlDateTime("dd-MMM-yyyy HH:mm:ss");

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"INSERT INTO  [eEngineering].[dbo].[Master_NCRFAS] 
                                                                ([NCRNO],[NCRYEAR],[FILENAME],[NCRFILEPATH]
                                                                ,[DESFILEPATH],[UPLOADEDBY], [UPLOADEDON]  ) VALUES (" + NCRNo + "," + NCRYear +
                                                                                              ",'" + FileName + "'" +
                                                                                              ",'" + FilePath + "'" +
                                                                                              ",'" + DesFilePath + "'" +
                                                                                              ",'" + theUser + "'" +
                                                                                              ",'" + CurrentDateAndTime + "')";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Master_EngScheduler " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }


        public static bool Insert_NCRPhaseData(ref string sqlStatement, string phaseId, string phaseRev)
        {
            bool isSuccess = false;

            try
            {
                sqlStatement = @"BEGIN TRAN;
                                                        DECLARE @NextNCRNO INT;
                                                        SELECT @NextNCRNO = ISNULL(MAX([NCRNO]), 0) + 1
                                                        FROM [eEngineering].[dbo].[Master_NCRScheduler] WITH (UPDLOCK, HOLDLOCK)
                                                        INSERT INTO [eEngineering].[dbo].[Master_NCRScheduler] ([PHASEID], [PHASEREV], [NCRNO], [REQUESTEDBY])
                                                        VALUES ('" + phaseId + "'," + phaseRev + @", @NextNCRNO, '" + Environment.UserName + @"');
                                                        COMMIT TRAN;
                                                        SELECT @NextNCRNO AS [InsertedNCRNO];";
                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_NCRPhaseData " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Insert_NCRPhaseData(ref string sqlStatement, string phaseId, string phaseRev, string requestedDept)
        {
            bool isSuccess = false;

            try
            {
                int year2Digit = DateTime.Now.Year % 100;

                string safeDept = requestedDept.Replace("'", "''");

                sqlStatement = @"BEGIN TRAN;
                                 DECLARE @NextNCRNO INT;
                                 SELECT @NextNCRNO = ISNULL(MAX([NCRNO]), 0) + 1
                                 FROM [eEngineering].[dbo].[Master_NCRScheduler] WITH (UPDLOCK, HOLDLOCK)
                                 WHERE NCRYEAR = " + year2Digit + @";

                                 INSERT INTO [eEngineering].[dbo].[Master_NCRScheduler]
                                     ([PHASEID],
                                      [PHASEREV],
                                      [NCRYEAR],
                                      [NCRNO],
                                      [REQUESTEDDEPT],
                                      [REQUESTEDBY],
                                      [REQUESTEDDATE],
                                      [ISREJECTED])
                                 VALUES
                                     ('" + phaseId + @"',
                                      " + phaseRev + @",
                                      " + year2Digit + @",
                                      @NextNCRNO,
                                      '" + safeDept + @"',
                                      '" + Cart.CurrentUserIni + @"',
                                      Format (getdate(), 'yyyy-MM-dd hh:mm:ss tt'),
                                      0);

                                 COMMIT TRAN;
                                 SELECT @NextNCRNO AS [InsertedNCRNO];";


                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_NCRPhaseData " + ex.Message,
                                "Error::Contact PD_SupportDesk",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }


        public static bool Insert_PhaseData(ref string[] queries, object[] PhDetails)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"INSERT INTO Master_EngScheduler  ([jobid]
                                                                                  ,[buildingid]
                                                                                  ,[taskid]
                                                                                  ,[taskrevision]
                                                                                  ,[taskrevisionnotes]
                                                                                  ,[Enggroup]
                                                                                  ,[created_on]
                                                                                  ,[created_by]
                                                                                  ,[department_status]
                                                                                  ,[EngReleased]
                                                                                  ,[specialnotesforshop] ) VALUES ('"
                                                                                         + PhDetails[0].ToString() + "', '"
                                                                                         + PhDetails[1].ToString() + "', '"
                                                                                         + PhDetails[2].ToString() + "', '"
                                                                                         + PhDetails[3].ToString() + "', '"
                                                                                         + PhDetails[4].ToString() + "', '"
                                                                                         + PhDetails[5].ToString() + "', '"
                                                                                         + PhDetails[6].ToString() + "', '"
                                                                                         + PhDetails[7].ToString() + "', '"
                                                                                         + PhDetails[8].ToString() + "', "
                                                                                         + PhDetails[9].ToString() + ", '"
                                                                                         + PhDetails[16].ToString() + "')";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_EmpInitial " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_ERPCodeUpdate(ref string[] queries, object[] PhDetails)
        {
            bool isSuccess = false;


            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"INSERT INTO PPD_ERPCodeUpdate  (   [PhaseID]
                                                                                  ,[PhaseRevID]
                                                                                  ,[AssmPos]
                                                                                  ,[PartPos]
                                                                                  ,[OldErpCode]
                                                                                  ,[NewErpCode]
                                                                                  ,[Saved_by]
                                                                                  ,[Saved_on]
                                                                                )   VALUES ('"
                                                                                         + PhDetails[0].ToString() + "', '"
                                                                                         + PhDetails[1].ToString() + "', '"
                                                                                         + PhDetails[2].ToString() + "', '"
                                                                                         + PhDetails[3].ToString() + "', '"
                                                                                         + PhDetails[4].ToString() + "', '"
                                                                                         + PhDetails[5].ToString() + "', '"
                                                                                         + PhDetails[6].ToString() + "', '"
                                                                                         + PhDetails[7].ToString() + "')";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_ERPCodeUpdate " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_DuplicateData_asRevision(ref string[] queries, string PhaseId, int PhaseRev, int TheOldPhaseRev, string AssmPos, string theRemark)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"INSERT INTO Bom_Main_AssemblyTable ([ASSMPHASEID]
                                      ,[ASSMPOS]
                                      ,[ASSMREVNO]
                                      ,[ASSMQTY]
                                      ,[ASSMNAME]
                                      ,[ASSMOVERALL]
                                      ,[ASSMPROFILE]
                                      ,ASSMLENGTH
                                      ,ASSMUNITAREA
                                      ,ASSMTOTAREA
                                      ,ASSMUNITWEIGHT
                                      ,ASSMTOTWEIGHT
                                      ,[ASSMSTATUS]
                                      ,[ASSMDEPARTMENTSTATUS]
                                      ,[ASSMREMARKS]
                                      ,[ASSMTAG]
                                      ,[ASSMID]
                                      ,[ASSMTRIMID]
                                      ,[ASSMSHEETINGID]
                                      ,[ASSMDOORID]
									  ,[ASSMADDNOTES])
                SELECT [ASSMPHASEID]
                                      ,[ASSMPOS]
                                      ," + PhaseRev + @" as [ASSMREVNO]
                                      ,[ASSMQTY]
                                      ,[ASSMNAME]
                                      ,[ASSMOVERALL]
                                      ,[ASSMPROFILE]
                                      ,ASSMLENGTH
                                      ,ASSMUNITAREA
                                      ,ASSMTOTAREA
                                      ,ASSMUNITWEIGHT
                                      ,ASSMTOTWEIGHT
                                      ,'MODIFIED' as [ASSMSTATUS]
                                      ,[ASSMDEPARTMENTSTATUS]
                                      ,'" + theRemark + @"' as [ASSMREMARKS]
                                      ,[ASSMTAG]
                                      ,[ASSMID]
                                      ,[ASSMTRIMID]
                                      ,[ASSMSHEETINGID]
                                      ,[ASSMDOORID]
									  ,[ASSMADDNOTES]
                FROM Bom_Main_AssemblyTable
                WHERE ASSMPHASEID like '" + PhaseId + "' AND ASSMREVNO = " + TheOldPhaseRev + " AND [ASSMPOS] = '" + AssmPos + "'";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_EmpInitial " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }



        public static bool Insert_PhaseData_Shp(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                string theShpDb = "ASM_Db";
                string theEngDB = "eEngineering";

                if (Cart.TheDBInstance == "DEV")
                {
                    theShpDb = "ASM_Db_Dev";
                    theEngDB = "eEngineering_Dev";
                }


                queries[queries.Length - 1] = "INSERT INTO [" + theShpDb + @"].[dbo].[Cmn_IntMasterEngScheduler] ([JobId]
                                                                          ,[BuildingId]
                                                                          ,[TaskId]
                                                                          ,[TaskRevision]
                                                                          ,[TaskRevisionNotes]
                                                                          ,[EngGroup]
                                                                          ,[CreatedOn]
                                                                          ,[CreatedBy]
                                                                          ,[DepartmentStatus]
                                                                          ,[EngReleased]
                                                                          ,[EngReleasedOn]
                                                                          ,[EngReleasedBy]
                                                                          ,[PpdReleased]
                                                                          ,[PpdReleasedOn]
                                                                          ,[PpdReleasedBy]
                                                                          ,[IdenticalBldgs]
                                                                          ,[SpecialNotesForShop]
                                                                          ,[BuildingUsage]
                                                                          ,[Segment1]
                                                                          ,[Segment2])
                                                SELECT  [jobid]
                                                                          ,[buildingid]
                                                                          ,[taskid]
                                                                          ,[taskrevision]
                                                                          ,[taskrevisionnotes]
                                                                          ,[Enggroup]
                                                                          ,[created_on]
                                                                          ,[created_by]
                                                                          ,[department_status]
                                                                          ,[EngReleased]
                                                                          ,[EngReleased_on]
                                                                          ,[EngReleased_by]
                                                                          ,[PPDReleased]
                                                                          ,[PPDReleased_on]
                                                                          ,[PPDReleased_by]
                                                                          ,[identicalbldgs]
                                                                          ,[specialnotesforshop]
                                                                          ,[BuildingUsage]
                                                                          ,[segment1]
                                                                          ,[segment2]
                                                FROM [" + theEngDB + @"].[dbo].[Master_EngScheduler]
                                                    where taskid like '" + PhaseId + "' and taskrevision = " + PhaseRev;


                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_PhaseData " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_Assembly_Shp(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                string theShpDb = "ASM_Db";
                string theEngDB = "eEngineering";

                if (Cart.TheDBInstance == "DEV")
                {
                    theShpDb = "ASM_Db_Dev";
                    theEngDB = "eEngineering_Dev";
                }


                queries[queries.Length - 1] = "INSERT INTO [" + theShpDb + @"].[dbo].[Cmn_IntMainAssembly] 
                                                                          ([AssmPhaseId]
                                                                          ,[AssmPos]
                                                                          ,[AssmRevNo]
                                                                          ,[AssmQty]
                                                                          ,[AssmName]
                                                                          ,[AssmOverall]
                                                                          ,[AssmProfile]
                                                                          ,[AssmLength]
                                                                          ,[AssmUnitArea]
                                                                          ,[AssmTotArea]
                                                                          ,[AssmUnitWeight]
                                                                          ,[AssmTotWeight]
                                                                          ,[AssmStatus]
                                                                          ,[AssmDepartmentStatus]
                                                                          ,[AssmRemarks]
                                                                          ,[AssmTag]
                                                                          ,[AssmId]
                                                                          ,[AssmTrimId]
                                                                          ,[AssmSheetingId]
                                                                          ,[AssmDoorId]
                                                                          ,[AssmAddNotes]
                                                                          ,[FgCategoryId])
                                                               SELECT  [ASSMPHASEID]
                                                                      ,[ASSMPOS]
                                                                      ,[ASSMREVNO]
                                                                      ,[ASSMQTY]
                                                                      ,[ASSMNAME]
                                                                      ,[ASSMOVERALL]
                                                                      ,[ASSMPROFILE]
                                                                      ,[ASSMLENGTH]
                                                                      ,[ASSMUNITAREA]
                                                                      ,[ASSMTOTAREA]
                                                                      ,[ASSMUNITWEIGHT]
                                                                      ,[ASSMTOTWEIGHT]
                                                                      ,[ASSMSTATUS]
                                                                      ,[ASSMDEPARTMENTSTATUS]
                                                                      ,[ASSMREMARKS]
                                                                      ,[ASSMTAG]
                                                                      ,[ASSMID]
                                                                      ,[ASSMTRIMID]
                                                                      ,[ASSMSHEETINGID]
                                                                      ,[ASSMDOORID]
                                                                      ,[ASSMADDNOTES]
                                                                      ,[FGCATEGORYID]
                                                FROM [" + theEngDB + @"].[dbo].[Bom_Main_AssemblyTable]
                                                    where ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO = " + PhaseRev;


                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_Cmn_IntMainAssembly " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_Parts_Shp(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                string theShpDb = "ASM_Db";
                string theEngDB = "eEngineering";

                if (Cart.TheDBInstance == "DEV")
                {
                    theShpDb = "ASM_Db_Dev";
                    theEngDB = "eEngineering_Dev";
                }


                queries[queries.Length - 1] = "INSERT INTO [" + theShpDb + @"].[dbo].[Cmn_IntMainParts] 
                                                                          ([PartAssmPhaseId]
                                                                          ,[PartAssmPos]
                                                                          ,[PartPos]
                                                                          ,[PartRevNo]
                                                                          ,[PartQty]
                                                                          ,[PartTotQty]
                                                                          ,[PartName]
                                                                          ,[PartProfile]
                                                                          ,[PartThickness]
                                                                          ,[PartWidth]
                                                                          ,[PartLength]
                                                                          ,[PartMaterial]
                                                                          ,[PartUnitArea]
                                                                          ,[PartTotArea]
                                                                          ,[PartUnitWeight]
                                                                          ,[PartTotWeight]
                                                                          ,[PartStatus]
                                                                          ,[PartDepartmentStatus]
                                                                          ,[PartRemarks]
                                                                          ,[PartTag]
                                                                          ,[PartId]
                                                                          ,[PartTrimId]
                                                                          ,[PartSheetingId]
                                                                          ,[PartDoorId]
                                                                          ,[RmItemCode]
                                                                          ,[AdditionalNotes])
                                                SELECT [PARTASSMPHASEID]
                                                      ,[PARTASSMPOS]
                                                      ,[PARTPOS]
                                                      ,[PARTREVNO]
                                                      ,[PARTQTY]
                                                      ,[PARTTOTQTY]
                                                      ,[PARTNAME]
                                                      ,[PARTPROFILE]
                                                      ,[PARTTHICKNESS]
                                                      ,[PARTWIDTH]
                                                      ,[PARTLENGTH]
                                                      ,[PARTMATERIAL]
                                                      ,[PARTUNITAREA]
                                                      ,[PARTTOTAREA]
                                                      ,[PARTUNITWEIGHT]
                                                      ,[PARTTOTWEIGHT]
                                                      ,[PARTSTATUS]
                                                      ,[PARTDEPARTMENTSTATUS]
                                                      ,[PARTREMARKS]
                                                      ,[PARTTAG]
                                                      ,[PARTID]
                                                      ,[PARTTRIMID]
                                                      ,[PARTSHEETINGID]
                                                      ,[PARTDOORID]
                                                      ,[RMITEMCODE]
                                                      ,[ADDITIONALNOTES]
                                                FROM [" + theEngDB + @"].[dbo].[Bom_Main_PartTable]
                                                    where PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO = " + PhaseRev;


                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Cmn_IntMainParts " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_Buyouts_Shp(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                string theShpDb = "ASM_Db";
                string theEngDB = "eEngineering";

                if (Cart.TheDBInstance == "DEV")
                {
                    theShpDb = "ASM_Db_Dev";
                    theEngDB = "eEngineering_Dev";
                }


                queries[queries.Length - 1] = "INSERT INTO [" + theShpDb + @"].[dbo].[Cmn_IntMainBuyouts]
                                                                          ([BoPhaseId]
                                                                          ,[BoPos]
                                                                          ,[BoRevNo]
                                                                          ,[BoQty]
                                                                          ,[BoDescription]
                                                                          ,[BoUnitWt]
                                                                          ,[BoTotalWt]
                                                                          ,[BoActQty]
                                                                          ,[BoAdditionalQty]
                                                                          ,[BoPercentage]
                                                                          ,[BoMinimum]
                                                                          ,[BoStatus]
                                                                          ,[BoDepartmentStatus]
                                                                          ,[BoRemarks]
                                                                          ,[BoTag]
                                                                          ,[BoShopOrSite]
                                                                          ,[BoAssmTag]
                                                                          ,[BoItemCode]
                                                                          ,[BoAdditionalNotes]
                                                                          ,[Grade])
                                                                SELECT [BOPHASEID]
                                                                      ,[BOPOS]
                                                                      ,[BOREVNO]
                                                                      ,[BOQTY]
                                                                      ,[BODESCRIPTION]
                                                                      ,[BOUNITWT]
                                                                      ,[BOTOTALWT]
                                                                      ,[BOACTQTY]
                                                                      ,[BOADDITIONALQTY]
                                                                      ,[BOPERCENTAGE]
                                                                      ,[BOMINIMUM]
                                                                      ,[BOSTATUS]
                                                                      ,[BODEPARTMENTSTATUS]
                                                                      ,[BOREMARKS]
                                                                      ,[BOTAG]
                                                                      ,[BO_SHOP_OR_SITE]
                                                                      ,[BOASSMTAG]
                                                                      ,[BOITEMCODE]
                                                                      ,[BOADDITIONALNOTES]
                                                                      ,[GRADE]
                                                FROM [" + theEngDB + @"].[dbo].[Bom_Main_BuyoutTable]
                                                    where BOPHASEID like '" + PhaseId + "' and BOREVNO = " + PhaseRev;


                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_Cmn_IntMainBuyouts" + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Insert_TUP_Shp(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                string theShpDb = "ASM_Db";
                string theEngDB = "eEngineering";

                if (Cart.TheDBInstance == "DEV")
                {
                    theShpDb = "ASM_Db_Dev";
                    theEngDB = "eEngineering_Dev";
                }


                queries[queries.Length - 1] = "INSERT INTO [" + theShpDb + @"].[dbo].[Cmn_IntMainTouchUpPaint]
                                                                          ([PhaseId]
                                                                          ,[TuRevNo]
                                                                          ,[TuCode]
                                                                          ,[TuDescription]
                                                                          ,[Color]
                                                                          ,[Remarks]
                                                                          ,[TuQty]
                                                                          ,[IsCan]
                                                                          ,[IsLiter]
                                                                          ,[TuUnitWt]
                                                                          ,[TuTotalWt]
                                                                          ,[TuStatus])
                                                SELECT [PHASEID]
                                                      ,[PHASEREVISION]
                                                      ,[TUCODE]
                                                      ,[TUDESCRIPTION]
                                                      ,[COLOR]
                                                      ,[REMARKS]
                                                      ,[TUQTY]
                                                      ,[ISCAN]
                                                      ,[ISLITER]
                                                      ,[TUUNITWT]
                                                      ,[TUTOTWT]
                                                      ,[STATUS]
                                                FROM [" + theEngDB + @"].[dbo].[Bom_Sub_TouchUpPaint]
                                                    where PHASEID like '" + PhaseId + "' and PHASEREVISION = " + PhaseRev;


                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_Cmn_IntMainTouchUpPaint " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
    }
}
