using AppCode;
using CADImport.Export.SimpleCADtoDXF;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Reflection.Emit;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Web;
using System.Windows.Forms;
using static System.ComponentModel.Design.ObjectSelectorEditor;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;

namespace DBClasses
{
    internal class DBReader
    {
        public static DataTable GetAllFilePathRelated_PhaseMaxRevFiles(string Jobno, string BuildingNumber, string PhaseNumber, string PhaseRevision, string UploadType, string TheExtension)
        {
            string newQry = @"SELECT   [SRNO]
                                      ,[ACTION_BY]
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
                                      ,REPLACE([FILE_NAME_RAW], '.pdf', '') AS [FILE_NAME_RAW]
                                      ,[SEGMENT1]
                                      ,[SEGMENT2]
                             FROM     [Master_FAS] where SRNO in (SELECT MAX (mf.SRNO) from [Master_FAS] mf " +
                                                                     " where   mf.JOB_NO like '" + Jobno + "' and " +
                                                                             " mf.BUILDING_NO = '" + BuildingNumber + "' and " +
                                                                             " mf.PHASE_NO = '" + PhaseNumber + "' and " +
                                                                             " mf.UPLOAD_TYPE = '" + UploadType + "' and " +
                                                                             " UPPER(mf.FILE_NAME_RAW) like '%" + TheExtension.ToUpper() + "' and " +
                                                                             " mf.PHASE_REV_NO <= " + PhaseRevision +
                                                                     " group by mf.FILE_NAME_RAW) " +
                                                                     " AND [ACTION] not like 'DELETED' order by [FILE_NAME_RAW] asc";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetAdvanceJobFilterPhaseData()
        {
            string theSql = "";
            DataTable TempDt = new DataTable();

            if (AppCode.Cart.SrcDescription != "" || AppCode.Cart.SrcColor != "")
            {
                string tempValue1 = "";
                string tempValue2 = "";
                string finalValue = "";

                if (AppCode.Cart.SrcDescription != "") tempValue1 = " [DESCRIPTION] LIKE '%" + AppCode.Cart.SrcDescription + @"%'";
                if (AppCode.Cart.SrcColor != "") tempValue2 = " REPLACE(COLOR, ' ', '') LIKE '%" + AppCode.Cart.SrcColor + @"%'";

                if (tempValue1 != "") tempValue1 = tempValue1 + " AND ";
                if (tempValue2 != "") tempValue2 = tempValue2 + " AND ";

                finalValue = tempValue1 + tempValue2;
                finalValue = finalValue.Substring(0, finalValue.Length - 5);


                theSql = @"SELECT DISTINCT
                                        PHASEID,
                                        PHASEREVISION AS PhaseRevision,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 1, 5) AS JobIDKey,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 7, LEN(PHASEID) - CHARINDEX('-', PHASEID) + 7) AS PhaseIDKey,
                                        'PaintFinish' AS TableName
                                    FROM [eEngineering].[dbo].[Bom_Sub_PaintFinish]
                                    WHERE " + finalValue;
            }

            if (AppCode.Cart.SrcDescription != "")
            {
                if (theSql != "")
                    theSql = theSql + "\n UNION \n";

                theSql = theSql + @"SELECT DISTINCT
                                        [PHASEID],
                                        [PHASEREVISION] AS PhaseRevision,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 1, 5) AS JobIDKey,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 7, LEN(PHASEID) - CHARINDEX('-', PHASEID) + 7) AS PhaseIDKey,
                                        'Surface Treat' AS TableName
                                    FROM [eEngineering].[dbo].[Bom_Sub_SurfaceTreatment]
                                    WHERE
                                        [SURFACETREATMENTTYPE] LIKE '%" + AppCode.Cart.SrcDescription + @"%'";
            }

            if (AppCode.Cart.SrcDescription != "" || AppCode.Cart.SrcPrefix != "")
            {
                if (theSql != "")
                    theSql = theSql + "\n UNION \n";

                string tempValue1 = "";
                string tempValue2 = "";
                string finalValue = "";

                if (AppCode.Cart.SrcDescription != "") tempValue1 = " [BODESCRIPTION] LIKE '%" + AppCode.Cart.SrcDescription + @"%'";
                if (AppCode.Cart.SrcPrefix != "") tempValue2 = " [BOPOS] LIKE '%" + AppCode.Cart.SrcPrefix + "%'";

                if (tempValue1 != "") tempValue1 = tempValue1 + " AND ";
                if (tempValue2 != "") tempValue2 = tempValue2 + " AND ";

                finalValue = tempValue1 + tempValue2;
                finalValue = finalValue.Substring(0, finalValue.Length - 5);


                theSql = theSql + @"SELECT DISTINCT
                                        [BOPHASEID] AS PHASEID,
                                        [BOREVNO]   AS PhaseRevision,
                                        SUBSTRING(BOPHASEID, CHARINDEX('-', BOPHASEID) + 1, 5) AS JobIDKey,
                                        SUBSTRING(BOPHASEID, CHARINDEX('-', BOPHASEID) + 7, LEN(BOPHASEID) - CHARINDEX('-', BOPHASEID) + 7) AS PhaseIDKey,
                                        'Buyout'    AS TableName
                                    FROM [eEngineering].[dbo].[Bom_Main_BuyoutTable]
                                    WHERE " + finalValue;
            }

            if (AppCode.Cart.SrcDescription != "" || AppCode.Cart.SrcPrefix != "" || AppCode.Cart.SrcProfile != "" || AppCode.Cart.SrcMaterial != "")
            {
                if (theSql != "")
                    theSql = theSql + "\n UNION \n";

                string tempValue1 = "";
                string tempValue2 = "";
                string tempValue3 = "";
                string tempValue4 = "";

                string finalValue = "";

                if (AppCode.Cart.SrcDescription != "") tempValue1 = " [PARTNAME] LIKE '%" + AppCode.Cart.SrcDescription + @"%'";
                if (AppCode.Cart.SrcPrefix != "") tempValue2 = " (PARTASSMPOS LIKE '%" + AppCode.Cart.SrcPrefix + @"%' OR PARTPOS LIKE '%" + AppCode.Cart.SrcPrefix + @"%')";
                if (AppCode.Cart.SrcProfile != "") tempValue3 = " PARTPROFILE LIKE '%" + AppCode.Cart.SrcProfile + @"%'";
                if (AppCode.Cart.SrcMaterial != "") tempValue4 = " PARTMATERIAL LIKE '%" + AppCode.Cart.SrcMaterial + "%'";

                if (tempValue1 != "") tempValue1 = tempValue1 + " AND ";
                if (tempValue2 != "") tempValue2 = tempValue2 + " AND ";
                if (tempValue3 != "") tempValue3 = tempValue3 + " AND ";
                if (tempValue4 != "") tempValue4 = tempValue4 + " AND ";

                finalValue = tempValue1 + tempValue2 + tempValue3 + tempValue4;
                finalValue = finalValue.Substring(0, finalValue.Length - 5);

                theSql = theSql + @"SELECT DISTINCT
                                    [PARTASSMPHASEID] AS PHASEID,
                                    [PARTREVNO]       AS PhaseRevision,
                                        SUBSTRING(PARTASSMPHASEID, CHARINDEX('-', PARTASSMPHASEID) + 1, 5) AS JobIDKey,
                                        SUBSTRING(PARTASSMPHASEID, CHARINDEX('-', PARTASSMPHASEID) + 7, LEN(PARTASSMPHASEID) - CHARINDEX('-', PARTASSMPHASEID) + 7) AS PhaseIDKey,
                                    'Assembly'        AS TableName
                                FROM [eEngineering].[dbo].[Bom_Main_PartTable]
                                WHERE " + finalValue; // + "and [PARTTRIMID] is null and [PARTSHEETINGID] is null";
            }

            if (AppCode.Cart.SrcDescription != "" || AppCode.Cart.SrcFinish != "" || AppCode.Cart.SrcProfile != "" || AppCode.Cart.SrcMaterial != "" || AppCode.Cart.SrcColor != "")
            {
                if (theSql != "")
                    theSql = theSql + "\n UNION \n";

                string tempValue1 = "";
                string tempValue2 = "";
                string tempValue3 = "";
                string tempValue4 = "";
                string tempValue5 = "";

                string finalValue = "";

                if (AppCode.Cart.SrcDescription != "") tempValue1 = " (paneltype      LIKE '%" + AppCode.Cart.SrcDescription + "%' OR putype  LIKE '%" + AppCode.Cart.SrcDescription + @"%')";
                if (AppCode.Cart.SrcProfile != "") tempValue2 = " (extprofile LIKE '%" + AppCode.Cart.SrcProfile + "%' OR intprofile    LIKE '%" + AppCode.Cart.SrcProfile + @"%')";
                if (AppCode.Cart.SrcMaterial != "") tempValue3 = " (extmattype LIKE '%" + AppCode.Cart.SrcMaterial + "%' OR intmattype    LIKE '%" + AppCode.Cart.SrcMaterial + @"%')";
                if (AppCode.Cart.SrcFinish != "") tempValue4 = " (extmatfinish LIKE '%" + AppCode.Cart.SrcFinish + "%' OR intmatfinish LIKE '%" + AppCode.Cart.SrcFinish + @"%')";
                if (AppCode.Cart.SrcColor != "") tempValue5 = " (REPLACE(exttopcolor, ' ', '')  LIKE '%" + AppCode.Cart.SrcColor + "%' OR REPLACE(inttopcolor, ' ', '')  LIKE '%" + AppCode.Cart.SrcColor + "%')";


                if (tempValue1 != "") tempValue1 = tempValue1 + " AND ";
                if (tempValue2 != "") tempValue2 = tempValue2 + " AND ";
                if (tempValue3 != "") tempValue3 = tempValue3 + " AND ";
                if (tempValue4 != "") tempValue4 = tempValue4 + " AND ";
                if (tempValue5 != "") tempValue5 = tempValue5 + " AND ";


                finalValue = tempValue1 + tempValue2 + tempValue3 + tempValue4 + tempValue5;
                finalValue = finalValue.Substring(0, finalValue.Length - 5);

                theSql = theSql + @"SELECT DISTINCT
                                        phaseid,
                                        phaserevno AS PhaseRevision,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 1, 5) AS JobIDKey,
                                        SUBSTRING(PHASEID, CHARINDEX('-', PHASEID) + 7, LEN(PHASEID) - CHARINDEX('-', PHASEID) + 7) AS PhaseIDKey,
                                        'Sheeting/Trim' AS TableName
                                    FROM [eEngineering].[dbo].[Bom_Sub_PanelTrimRecords]
                                    WHERE " + finalValue;
            }


            if (theSql != "")
            {
                string newQry = theSql + "\n ORDER BY  TableName, PHASEID,  PhaseRevision;";
                TempDt = DBReader.CollectedfromTable1(newQry);
            }
            else
            {
                TempDt = new DataTable();
                TempDt.Columns.Add("PHASEID");
                TempDt.Columns.Add("PhaseRevision");
                TempDt.Columns.Add("JobIDKey");
                TempDt.Columns.Add("PhaseIDKey");
                TempDt.Columns.Add("TableName");
            }

            return TempDt;
        }

        public static DataTable EmailIdForEngReleaseByRegion(string moduleNumber, string emailType, string region)
        {
            if (string.IsNullOrWhiteSpace(region))
                return new DataTable();

            string safeModule = moduleNumber.Replace("'", "''");
            string safeEmailType = emailType.Replace("'", "''");
            string safeRegion = region.Replace("'", "''");

            string sql = @"SELECT  E.[AppID],E.[EmpID],E.[EmpEmailID],E.[EmailTO],E.[EmailCC],E.[EmailType],E.[RefGroup],G.[GrpHead],G.[BGrpHead]
                          FROM    [eEngineering].[dbo].[EmailGroupList]  E INNER JOIN [eEngineering].[dbo].[Master_EngGroups] G ON E.RefGroup = G.Id
                          WHERE   E.AppID = " + safeModule + @"
                          AND   LTRIM(RTRIM(E.EmailType)) LIKE '" + safeEmailType + @"%'
                          AND   LTRIM(RTRIM(G.GrpName)) = '" + safeRegion + @"'
                          ORDER BY E.EmpID";

            DataTable temp = DBReader.CollectedfromTable1(sql);
            return temp;
        }

        public static DataTable GetNCR_UploadTypes_ForEngineer()
        {
            string newQry = @"
        SELECT 
            [UPLOADTYPE],
            [DOCEXTENSIONS],
            [TASKTAG],
            [ORDER],
            [SEG1],
            [SEG2]
        FROM [eEngineering].[dbo].[Master_FAS_UploadTypes]
        WHERE ISNULL(LTRIM(RTRIM([TASKTAG])), '') = 'DETDRG'
        ORDER BY [ORDER] ASC";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static string GetEngineerFullNameByInitial(string empInitial)
        {
            if (string.IsNullOrWhiteSpace(empInitial))
                return string.Empty;

            const string sql = @"SELECT TOP 1 CASE  WHEN ISNULL(e.FirstName, '') <> ''  AND ISNULL(e.LastName, '') <> '' 
                               THEN RTRIM(e.FirstName) + ' ' + RTRIM(e.LastName) WHEN ISNULL(e.FirstName, '') <> '' 
                               THEN RTRIM(e.FirstName) ELSE RTRIM(e.EmpName) END AS FullName FROM [Biometric].[dbo].[EmpInitials] ei
                               INNER JOIN [Biometric].[dbo].[Employee] e  ON ei.EmployeeID = e.EmpId WHERE ei.EmpInitial = @EmpInitial
                               AND e.Status = 'Active'";

            string connString = SqlServerDB.connectionString2;

            using (SqlConnection conn = new SqlConnection(connString))
            using (SqlCommand cmd = new SqlCommand(sql, conn))
            {
                cmd.Parameters.Add("@EmpInitial", SqlDbType.VarChar, 50).Value = empInitial.Trim();

                conn.Open();
                object name = cmd.ExecuteScalar();

                if (name != null && name != DBNull.Value)
                    return name.ToString();

                return string.Empty;
            }
        }

        public static DataTable GetEngineerPendingNCRsByPhase(string phaseId, string selectedStatus = "")
        {
            if (string.IsNullOrWhiteSpace(phaseId))
                return new DataTable();

            phaseId = phaseId.Replace("'", "''");

            string statusFilter;

            selectedStatus = (selectedStatus ?? "").Trim().ToUpperInvariant();


            if (selectedStatus == "QRQ" || selectedStatus == "PRQ")
            {
                statusFilter = " AND [DEPARTMENT_STATUS] = '" + selectedStatus + "'";
            }
            else
            {
                statusFilter = " AND 1 = 0";
            }

            string newQry = @"
        SELECT 
              [NCRNO]
            , [NCRYEAR]
            , [PHASEID]
            , [PHASEREV]
            , [DEPARTMENT_STATUS]
            , [NCREMAILNOTE]
            , [ENGEMAILNOTE]
            , [ISBOMREVISION]
            , [ISREJECTED]
            , [REQUESTEDDEPT]
            , [ISENGTREESELECTED]
        FROM [eEngineering].[dbo].[Master_NCRScheduler]
        WHERE [PHASEID] = '" + phaseId + "'" +
                      statusFilter + @"
        ORDER BY [NCRYEAR],[NCRNO] DESC";

            DataTable tempDt = DBReader.CollectedfromTable1(newQry);
            return tempDt;
        }

        public static string GetNcrRequestedDept(int ncrNo)
        {
            string dept = string.Empty;

            const string sql = @"SELECT TOP 1 LTRIM(RTRIM(REQUESTEDDEPT)) AS Dept
                         FROM [eEngineering].[dbo].[Master_NCRScheduler]
                         WHERE NCRNO = @NcrNo";

            using (SqlConnection conn = new SqlConnection(SqlServerDB.connectionString1))
            using (SqlCommand cmd = new SqlCommand(sql, conn))
            {
                cmd.Parameters.Add("@NcrNo", SqlDbType.Int).Value = ncrNo;
                conn.Open();
                object val = cmd.ExecuteScalar();
                if (val != null && val != DBNull.Value)
                    dept = val.ToString();
            }

            return dept;
        }

        public static string GetNcrRequesterAlias(int ncrNo)
        {
            string alias = string.Empty;

            const string sql = @"SELECT TOP 1 LTRIM(RTRIM(REQUESTEDBY)) AS Alias
                         FROM [eEngineering].[dbo].[Master_NCRScheduler]
                         WHERE NCRNO = @NcrNo";

            using (SqlConnection conn = new SqlConnection(SqlServerDB.connectionString1))
            using (SqlCommand cmd = new SqlCommand(sql, conn))
            {
                cmd.Parameters.Add("@NcrNo", SqlDbType.Int).Value = ncrNo;
                conn.Open();
                object val = cmd.ExecuteScalar();
                if (val != null && val != DBNull.Value)
                    alias = val.ToString();
            }

            return alias;
        }

        public static DataTable GetNCRListByStatus(string statusCode, string filterText)
        {
            string sql = "SELECT PHASEID, PHASEREV, NCRNO, NCRYEAR, DEPARTMENT_STATUS,REQUESTEDDEPT,ISBOMREVISION,ISREJECTED, " +
                         "       NCREMAILNOTE, ENGEMAILNOTE " +
                         "FROM [eEngineering].[dbo].[Master_NCRScheduler] " +
                         "WHERE DEPARTMENT_STATUS = '" + statusCode + "'";
            if (!string.IsNullOrEmpty(filterText))
            {
                filterText = filterText.Replace("'", "''");

                sql += @"AND (CAST(NCRNO AS VARCHAR(20)) LIKE '%" + filterText + @"%' OR PHASEID LIKE '%" + filterText + @"%')";
            }

            sql += " ORDER BY PHASEID, PHASEREV, NCRYEAR, NCRNO";

            DataTable temp = DBReader.CollectedfromTable1(sql);
            return temp;
        }

        public static DataTable CheckNCRENGFASData(int ncrNo, int ncrYear)
        {
            string sql = @"SELECT [NCRNO], [NCRYEAR], [ENGFILENAME],[ENGFILEPATH],[UPLOADTYPE],[UPLOADEDBY],[UPLOADEDON] 
                            FROM [eEngineering].[dbo].[Master_NCRENGFAS] 
                            WHERE [NCRNO] = " + ncrNo + " and [NCRYear] = " + ncrYear;

            DataTable tempDt = DBReader.CollectedfromTable1(sql);
            return tempDt;
        }

        public static DataTable GetEngTreeSelectedNcrsForDeptCompletion(string phaseId, string deptReturnStatus)
        {
            if (string.IsNullOrWhiteSpace(phaseId))
                return new DataTable();

            phaseId = phaseId.Replace("'", "''");

            deptReturnStatus = (deptReturnStatus ?? "").Trim().ToUpperInvariant();

            if (deptReturnStatus != "QEC" && deptReturnStatus != "PEC")
                return new DataTable();

            string newQry = @"
        SELECT 
              [NCRYEAR]
            , [NCRNO]
            , [PHASEID]
            , [PHASEREV]
            , [DEPARTMENT_STATUS]
            , [ISENGTREESELECTED]
        FROM [eEngineering].[dbo].[Master_NCRScheduler]
        WHERE LTRIM(RTRIM([PHASEID])) = '" + phaseId + @"'
          AND LTRIM(RTRIM(UPPER([DEPARTMENT_STATUS]))) = '" + deptReturnStatus + @"'
          AND ISNULL([ISENGTREESELECTED], 0) = 1
        ORDER BY [NCRYEAR] DESC, [NCRNO] DESC";

            return DBReader.CollectedfromTable1(newQry);
        }
        public static int GetNextDocRevNo_FAS(string destPath, string fileNameRaw, string uploadType)
        {
            int result = 0;

            try
            {
                if (string.IsNullOrWhiteSpace(destPath) || string.IsNullOrWhiteSpace(fileNameRaw))
                    return 0;

                string safeDest = destPath.Replace("'", "''");
                string safeRaw = fileNameRaw.Replace("'", "''");
                string safeType = (uploadType ?? "").Replace("'", "''");

                string sql = @"SELECT ISNULL(MAX([DOC_REV_NO]), -1) AS MaxRev
                               FROM [eEngineering].[dbo].[Master_FAS]
                               WHERE [DESTINATION_PATH] = '" + safeDest + @"'
                                 AND [FILE_NAME_RAW] = '" + safeRaw + @"'";

                if (!string.IsNullOrWhiteSpace(uploadType))
                    sql += " AND [UPLOAD_TYPE] = '" + safeType + "'";

                DataTable dt = CollectedfromTable4(sql);

                if (dt.Rows.Count > 0)
                {
                    int maxRev = Convert.ToInt32(dt.Rows[0]["MaxRev"]);
                    result = maxRev + 1; // first time => 0
                }
                else
                {
                    result = 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in GetNextDocRevNo_FAS : " + ex.Message,
                    "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                result = 0;
            }

            return result;
        }

        public static string GetTheEnquiryNumber(string JobNumber)
        {
            string EnqCode = "";

            string newQry = @"SELECT   jb.[Id]
                                      ,jb.[AreaPrefix]
                                      ,jb.[JobPrefix]
                                      ,jb.[JobNumber]
                                      ,jb.[JobCode]
                                      ,jb.[HOQID]
	                                  ,inq.[HOQCode]
	                                  ,inq.[EstimationNotes]
                          FROM [Jobs] jb
                          INNER JOIN[Inquiries] as inq ON(inq.ID = jb.[HOQID]) where jb.[JobCode] like '%" + JobNumber + "'";

            DataTable TempDt = DBReader.CollectedfromTable3(newQry);


            if (TempDt.Rows.Count > 0) EnqCode = TempDt.Rows[0]["HOQCode"].ToString();
            else EnqCode = "";


            return EnqCode;
        }

        public static DataTable CheckNCRFASData(int theNcrNo, int theNcrYear)
        {
            string newQry = @"SELECT           [NCRNO]
                                              ,[NCRYear]
                                              ,[FILENAME]
                                              ,[NCRFILEPATH],[DESFILEPATH],[UPLOADEDBY], [UPLOADEDON]
                                          FROM [eEngineering].[dbo].[Master_NCRFAS] where [NCRNO] = " + theNcrNo + " AND [NCRYEAR] = " + theNcrYear;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);

            return TempDt;
        }

        public static bool CheckNCRData(string PhaseId, string PhaseRev, string deptStatus, ref int theNcrNo, ref int theNcrYr, ref string theNote)
        {
            bool isSuccess = false;

            string newQry = @"SELECT TOP 1 [PHASEID]
                                          ,[PHASEREV]
                                          ,[DEPARTMENT_STATUS]
                                          ,[NCRNO]
                                          ,[NCRYEAR]
                                          ,[NCREMAILNOTE]
                                     FROM  [eEngineering].[dbo].[Master_NCRScheduler]
                                     where [PHASEID] like '" + PhaseId + "' and PHASEREV = " + PhaseRev + " and DEPARTMENT_STATUS like '" + deptStatus + "'";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                if (readerVal.Read())  //Use Read() to move to the first row
                {
                    isSuccess = true;

                    if (readerVal["NCRNO"] != DBNull.Value)
                    {
                        theNcrNo = Convert.ToInt32(readerVal["NCRNO"]);
                        theNcrYr = Convert.ToInt32(readerVal["NCRYEAR"]);
                        theNote = Convert.ToString(readerVal["NCREMAILNOTE"]);
                    }
                }
            }

            return isSuccess;
        }

        public static string GetSqlDateTime(string GivenFormat)
        {
            string result = "";

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection2();

            try
            {
                string sql = @"SELECT Format(getdate(), '" + GivenFormat + "')";

                SqlDataReader readerVal = newSql.getReader2(sql);

                if (readerVal.HasRows)
                {
                    while (readerVal.Read())
                    {
                        result = readerVal.GetValue(0).ToString();
                    }
                }

                newSql.closeConnection2();
            }
            catch
            {
                newSql.closeConnection2();
            }

            return result;
        }


        public static DataTable GetEmployeeDetails(string UserLogin)
        {
            string newQry = @"SELECT   Emp.EmpId
                                      ,TRIM (Emp.FirstName) as FirstName
                                      ,TRIM (Emp.LastName) as LastName
                                      ,TRIM (Emp.EmpName) as EmpName
                                      ,TRIM (Emp.Desig) as Desig
                                      ,Emp.DepId
                                      ,DP.DepName
                                      ,EI.EmpInitial as EmpInitial
                                      ,'' as SavedBy
                                      ,'' as SavedOn
                                      ,Emp.EmpGrpId
                                      ,Emp.LWD
                                      ,Emp.Status
                                      ,Emp.OTAllow
                                      ,Emp.Reporting
                                      ,Emp.DOJ
                                      ,Emp.Location
                                      ,Emp.Region
                                      ,TRIM (Emp.EmailId) as EmailId
                                      ,TRIM (Emp.Alias) as Alias
                                  FROM Employee as Emp 
                                  INNER JOIN Department as DP ON Emp.DepId = DP.DepId 
                                  LEFT JOIN EmpInitials as EI ON Emp.EmpId = EI.EmployeeID
                                  where Emp.Status = 'Active' And Alias = '" + UserLogin + "' order by TRIM (DP.DepName), TRIM (Emp.Location) DESC, TRIM (Emp.Desig), TRIM (Emp.FirstName)";


            DataTable TempDt = DBReader.CollectedfromTable2(newQry);
            //DataView DV = new DataView(TempDt);

            return TempDt;
        }

        public static DataTable GetTheGroupHeadInitial(string empId)
        {
            string newQry = @"SELECT [EmpInitial]
                                  FROM [EmpInitials]
                                  where EmployeeID like '" + empId + "'";

            DataTable TempDt = DBReader.CollectedfromTable2(newQry);
            return TempDt;
        }

        public static DataTable GetTheGroupDetails(string empId)
        {
            string newQry = @"SELECT   [Id]
                                      ,[GrpName]
                                      ,[GrpHead]
                                  FROM [Master_EngGroups] where GrpHead like '%" + empId + "%'";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheEmpReporting(string TheGrpName)
        {
            //string newQry = @"SELECT [EmpId]
            //                          ,[EmpName]
            //                          ,[Desig]
            //                          ,[Region]
            //                          ,[EmailId]
            //                          ,[Alias]
            //                          ,[FirstName]
            //                          ,[LastName]
            //                      FROM [Employee] where EMPID in (SELECT [Reporting]
            //                      FROM [Employee] where EMPID IN (SELECT [EmployeeID]
            //                      FROM [EmpInitials]
            //                      where EmpInitial like '" + UserIni + "'))";

            string newQry = @"DECLARE @GrpName NVARCHAR(100) = '" + TheGrpName + @"';
                                SELECT e.[EmpId],
                                       e.[EmpName],
                                       e.[Desig],
                                       e.[Region],
                                       e.[EmailId],
                                       e.[Alias],
                                       e.[FirstName],
                                       e.[LastName]
                                FROM Employee e
                                INNER JOIN [eEngineering].[dbo].[Master_EngGroups] g
                                    ON e.EmpId = g.GrpHead
                                    OR e.EmpId IN (
                                        SELECT LTRIM(RTRIM(m.n.value('.', 'VARCHAR(50)')))
                                        FROM (
                                            SELECT CAST('<x>' + REPLACE(BGrpHead, ',', '</x><x>') + '</x>' AS XML) AS xmlData
                                            FROM [eEngineering].[dbo].[Master_EngGroups]
                                            WHERE GrpName = @GrpName
                                        ) AS t
                                        CROSS APPLY xmlData.nodes('/x') AS m(n)
                                    )
                                WHERE g.GrpName = @GrpName;";


            DataTable TempDt = DBReader.CollectedfromTable2(newQry);

            return TempDt;
        }

        public static DataTable GetAllEmployeeDetails()
        {
            string newQry = @"SELECT   Emp.EmpId
                                      ,TRIM (Emp.FirstName) as FirstName
                                      ,TRIM (Emp.LastName) as LastName
                                      ,TRIM (Emp.EmpName) as EmpName
                                      ,TRIM (Emp.Desig) as Desig
	                                  ,DP.DepName
                                      ,'' as EmpInitial
                                      ,'' as SavedBy
                                      ,'' as SavedOn
                                      ,Emp.EmpGrpId
                                      ,Emp.LWD
                                      ,Emp.Status
                                      ,Emp.OTAllow
                                      ,Emp.Reporting
                                      ,Emp.DOJ
                                      ,Emp.Location
                                      ,Emp.Region
                                      ,TRIM (Emp.EmailId) as EmailId
                                      ,TRIM (Emp.Alias) as Alias
                                  FROM Employee as Emp 
                                  INNER JOIN Department as DP ON Emp.DepId = DP.DepId where Emp.Status = 'Active' order by TRIM (DP.DepName), TRIM (Emp.Location) DESC, TRIM (Emp.Desig), TRIM (Emp.FirstName)";

            DataTable TempDt = DBReader.CollectedfromTable2(newQry);

            return TempDt;
        }

        public static DataTable GetTheEmpDetails(string UserIni)
        {
            string newQry = @"SELECT [EmpId]
                                      ,[EmpName]
                                      ,[Desig]
                                      ,[Region]
                                      ,[EmailId]
                                      ,[Alias]
                                      ,[FirstName]
                                      ,[LastName]
                                  FROM [Employee] where EMPID in (SELECT [EmployeeID]
                                  FROM [EmpInitials]
                                  where EmpInitial like '" + UserIni + "')";


            DataTable TempDt = DBReader.CollectedfromTable2(newQry);

            return TempDt;
        }

        //---------------------------------------------------------------------//

        public static SqlDataReader CollectedfromReader1(string sqlQry)
        {
            SqlDataReader dataReader = null;

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection1();

            try
            {
                dataReader = newSql.getReader1(sqlQry);
            }
            catch (Exception ep)
            {
                newSql.closeConnection1();
                MessageBox.Show(ep.Message);
            }

            return dataReader;
        }

        public static DataTable EmailIdForRelease(string ModuleNumber, string EmailType)
        {
            string newQry = @"SELECT   [AppID]
                                      ,[EmpID]
                                      ,[EmpEmailID]
                                      ,[EmailTO]
                                      ,[EmailCC]
                                      ,[EmailType]
                                      ,[RefGroup]
                                 FROM [EmailGroupList] where AppID = " + ModuleNumber + " and Trim(EmailType) like '" + EmailType + "%' order by EmpID";

            //CHK to GRM Ready to Release

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        //---------------------------------------------------------------------//
        public static DataTable CollectedfromTable1(string sqlQry)
        {
            DataTable MyDataTable = new DataTable();

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection1();

            try
            {
                SqlDataAdapter myAdapter = newSql.getAdapter1(sqlQry);
                myAdapter.Fill(MyDataTable);
                newSql.closeConnection1();
            }
            catch (Exception ep)
            {
                newSql.closeConnection1();
                MessageBox.Show(ep.Message);
            }

            return MyDataTable;
        }
        public static DataTable CollectedfromTable2(string sqlQry)
        {
            DataTable MyDataTable = new DataTable();

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection2();

            try
            {
                SqlDataAdapter myAdapter = newSql.getAdapter2(sqlQry);
                myAdapter.Fill(MyDataTable);
                newSql.closeConnection2();

            }
            catch (Exception ep)
            {
                newSql.closeConnection2();
                MessageBox.Show(ep.Message);
            }

            return MyDataTable;
        }
        public static DataTable CollectedfromTable3(string sqlQry)
        {
            DataTable MyDataTable = new DataTable();

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection3();

            try
            {
                SqlDataAdapter myAdapter = newSql.getAdapter3(sqlQry);
                myAdapter.Fill(MyDataTable);

                newSql.closeConnection3();

            }
            catch (Exception ep)
            {
                newSql.closeConnection3();
                MessageBox.Show(ep.Message);
            }

            return MyDataTable;
        }
        public static DataTable CollectedfromTable4(string sqlQry)
        {
            DataTable MyDataTable = new DataTable();

            SqlServerDB newSql = new SqlServerDB();
            newSql.openConnection4();

            try
            {
                SqlDataAdapter myAdapter = newSql.getAdapter4(sqlQry);
                myAdapter.Fill(MyDataTable);

            }
            catch (Exception ep)
            {
                newSql.closeConnection4();
                MessageBox.Show(ep.Message);
            }

            return MyDataTable;
        }

        //-------------------------------PIM-----------------------------------//
        public static DataTable GetJobDataFromPIM(string ThePhaseCodes)
        {
            string newQry = @"SELECT ph.BuildingCode
                                      ,ph.BuildingRev
                                      ,ph.PhaseCode
                                      ,ph.PhaseNumber
                                      ,ph.PhaseTypeId
	                                  ,Py.PhaseDesc
									  ,ph.PhaseStatus
									  ,sp.StatusCode as PhaseStatusCode
									  ,ph.FinanceStatus
									  ,sc.StatusCode as FinStatusCode
                                      ,ph.EstimatedWeight
	                                  ,BL.JobCode
	                                  ,JB.ProjectName
	                                  ,JB.CustomerId
	                                  ,PT.Name as Customer
                                      ,ep.EmpDetails as PMDEng
                                      ,ph.IsActive
                                      ,FORMAT(ap.ActionDate, 'dd-MMM-yyyy') as ActionDate
                                  FROM Phases as ph
								  LEFT JOIN StatusConfig as sp ON (sp.Id = ph.PhaseStatus AND sp.IsActive = 1)
								  LEFT JOIN StatusConfig as sc ON (sc.Id = ph.FinanceStatus AND sc.IsActive = 1)
                                  LEFT JOIN PhaseTypes as Py ON (Py.Id = ph.PhaseTypeId AND Py.IsActive = 1)
                                  LEFT JOIN Buildings as BL ON (BL.BuildingCode = ph.BuildingCode AND BL.IsActive = 1)
                                  LEFT JOIN JOBS as JB ON (JB.JobCode = BL.JobCode AND JB.IsActive = 1)
                                  LEFT JOIN [EmpLookups] as ep ON (ep.[Id] = JB.[PMDEngineerId])
                                  LEFT JOIN parties as PT ON (PT.Id = JB.CustomerId )   
                                  LEFT JOIN ActivityPlans as ap ON (ap.SourceCode = ph.PhaseCode AND ap.ActivityId = 9 and ap.ActivityActionId = 3 and ap.IsActive  = 1)
                                    WHERE ph.PhaseCode in (" + ThePhaseCodes + ")" +
                                  " AND   ph.IsActive = 1";

            //--where ph.PhaseNumber in (select MAX(phs.PhaseNumber) from Phases as phs where phs.PhaseCode like '" + ThePhaseCode + @"' AND phs.IsActive = 1)

            DataTable TempDt = DBReader.CollectedfromTable3(newQry);
            return TempDt;
        }

        public static DataTable GetJobAreaCodeAndJobCode(string JobNumber)
        {
            string newQry = @"SELECT jb.[Id]
                                              ,jb.[AreaPrefix]
                                              ,jb.[JobPrefix]
                                              ,jb.[JobNumber]
                                              ,jb.[JobCode]
											  ,jb.[PMDEngineerId]
											  ,ep.[EmpDetails]
                                  FROM Jobs as jb
								  INNER JOIN [EmpLookups] as ep ON (ep.[Id] = jb.[PMDEngineerId])
                                               where jb.[JobNumber] = " + JobNumber;

            DataTable TempDt = DBReader.CollectedfromTable3(newQry);
            return TempDt;

        }

        public static DataTable IsThePhaseRevHighExist(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT    [jobid]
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
                                FROM Master_EngScheduler where taskid like '" + PhaseId + "' and taskrevision > " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable IsThePhaseRevSameExist(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT    [jobid]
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
                                FROM Master_EngScheduler where taskid like '" + PhaseId + "' and taskrevision = " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable IsThePhaseRevLowExist(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT    [jobid]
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
                                FROM Master_EngScheduler where taskid like '" + PhaseId + "' and taskrevision < " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        //---------------------------------ASSEMBLY / PART / DECK AND BUYOUT------------------//

        //--bom avialable or not--//

        public static bool CheckForAssmData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [ASSMPHASEID]
                                          ,[ASSMREVNO]
                                      FROM [Bom_Main_AssemblyTable] 
                                     where [ASSMPHASEID] like '" + PhaseId + "' and ASSMREVNO <= " + PhaseRev + theReleaseRevFilter;

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForAssmData_ML2(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [ASSMPHASEID]
                                          ,[ASSMREVNO]
                                       FROM [Bom_Main_AssemblyTable] 
                                      where [ASSMPHASEID] like '" + PhaseId + "' and ASSMREVNO <= " + PhaseRev + theReleaseRevFilter +
                                      " And (ASSMPROFILE LIKE 'ROD%' And (ASSMPOS like 'BS%' or ASSMPOS like  'BR%' or ASSMPOS like 'CR%' or ASSMPOS like 'SR%'))";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);
            if (readerVal.HasRows)
            {
                isSuccess = true;
            }
            return isSuccess;
        }
        public static bool CheckForBuyoutData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and BOREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and BOREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [BOPHASEID]
                                          ,[BOREVNO]
                                      FROM [Bom_Main_BuyoutTable]
                                     where [BOPHASEID] like '" + PhaseId + "' and BOREVNO <= " + PhaseRev + theReleaseRevFilter;

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForDeckingData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO > " + theReleaseRev;

            //string newQry = @"SELECT TOP 10 [phaseid]
            //                              ,[phaserevno]
            //                          FROM [Bom_Sub_PanelTrimRecords]
            //                        where [phaseid] like '" + PhaseId + "' and [phaserevno] <= " + PhaseRev + " and ptcode = 'P'";

            //string newQry = @"SELECT TOP 10 PTR.PHASEID, PTR.PHASEREVNO, PTR.PANELMARK, ASTBL.ASSMPOS
            //                            FROM BOM_SUB_PANELTRIMRECORDS AS PTR
            //                            INNER JOIN BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
            //                    ON (PTR.PHASEID = ASTBL.ASSMPHASEID AND PTR.PHASEREVNO = ASTBL.ASSMREVNO AND PTR.PANELMARK = ASTBL.ASSMSHEETINGID)
            //                    WHERE PTR.PHASEID LIKE '" + PhaseId + "' AND PTR.PHASEREVNO <= " + PhaseRev + theReleaseRevFilter +
            //                    " AND ASTBL.ASSMPOS LIKE 'DP%' AND PTR.PTCODE LIKE 'P'";

            string newQry = @"SELECT TOP 10         ASTBL.ASSMPHASEID, 
                                                    ASTBL.ASSMREVNO, 
                                                    ASTBL.ASSMSHEETINGID, 
                                                    ASTBL.ASSMPOS
                                                FROM 
                                                    BOM_SUB_PANELTRIMRECORDS AS PTR
                                                INNER JOIN 
                                                    BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
                                                    ON PTR.PHASEID = ASTBL.ASSMPHASEID 
                                                    AND PTR.PANELMARK = ASTBL.ASSMSHEETINGID
                                                WHERE 
                                                    ASTBL.ASSMPHASEID = '" + PhaseId + @"'
                                                    AND ASTBL.ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + @"
                                                    AND ASTBL.ASSMPOS LIKE 'DP%' 
                                                    AND PTR.PTCODE = 'P' ";


            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForSheetingData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO > " + theReleaseRev;


            //string newQry = @"SELECT TOP 10 PTR.PHASEID, PTR.PHASEREVNO, PTR.PANELMARK, ASTBL.ASSMPOS
            //                            FROM BOM_SUB_PANELTRIMRECORDS AS PTR
            //                            INNER JOIN BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
            //                    ON (PTR.PHASEID = ASTBL.ASSMPHASEID AND PTR.PHASEREVNO = ASTBL.ASSMREVNO AND PTR.PANELMARK = ASTBL.ASSMSHEETINGID)
            //                    WHERE PTR.PHASEID LIKE '" + PhaseId + "' AND PTR.PHASEREVNO <= " + PhaseRev + theReleaseRevFilter +
            //                    " AND ASTBL.ASSMPOS NOT LIKE 'DP%' AND PTR.PTCODE LIKE 'P'";

            string newQry = @"SELECT TOP 10         ASTBL.ASSMPHASEID, 
                                                    ASTBL.ASSMREVNO, 
                                                    ASTBL.ASSMSHEETINGID, 
                                                    ASTBL.ASSMPOS
                                                FROM 
                                                    BOM_SUB_PANELTRIMRECORDS AS PTR
                                                INNER JOIN 
                                                    BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
                                                    ON PTR.PHASEID = ASTBL.ASSMPHASEID 
                                                    AND PTR.PANELMARK = ASTBL.ASSMSHEETINGID
                                                WHERE 
                                                    ASTBL.ASSMPHASEID = '" + PhaseId + @"'
                                                    AND ASTBL.ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + @"
                                                    AND ASTBL.ASSMPOS NOT LIKE 'DP%' 
                                                    AND PTR.PTCODE = 'P' ";


            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForTrimData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASTBL.ASSMREVNO > " + theReleaseRev;


            //string newQry = @"SELECT TOP 10 PTR.PHASEID, PTR.PHASEREVNO, PTR.PANELMARK, ASTBL.ASSMPOS
            //                            FROM BOM_SUB_PANELTRIMRECORDS AS PTR
            //                            INNER JOIN BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
            //                    ON (PTR.PHASEID = ASTBL.ASSMPHASEID AND PTR.PHASEREVNO = ASTBL.ASSMREVNO AND PTR.PANELMARK = ASTBL.ASSMTRIMID)
            //                    WHERE PTR.PHASEID LIKE '" + PhaseId + "' AND PTR.PHASEREVNO <= " + PhaseRev + theReleaseRevFilter +
            //                    " AND ASTBL.ASSMPOS NOT LIKE 'DP%' AND PTR.PTCODE LIKE 'T'";

            string newQry = @"SELECT TOP 10         ASTBL.ASSMPHASEID, 
                                                    ASTBL.ASSMREVNO, 
                                                    ASTBL.ASSMTRIMID, 
                                                    ASTBL.ASSMPOS
                                                FROM 
                                                    BOM_SUB_PANELTRIMRECORDS AS PTR
                                                INNER JOIN 
                                                    BOM_MAIN_ASSEMBLYTABLE AS ASTBL 
                                                    ON PTR.PHASEID = ASTBL.ASSMPHASEID 
                                                    AND PTR.PANELMARK = ASTBL.ASSMTRIMID
                                                WHERE 
                                                    ASTBL.ASSMPHASEID = '" + PhaseId + @"'
                                                    AND ASTBL.ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + @"
                                                    AND ASTBL.ASSMPOS NOT LIKE 'DP%' 
                                                    AND PTR.PTCODE = 'T' ";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForCFData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and PARTREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and PARTREVNO > " + theReleaseRev;

            //string newQry = @"SELECT TOP 1 [phaseid]
            //                              ,[phaserevno]
            //                          FROM [Bom_Sub_PanelTrimRecords]
            //                        where [phaseid] like '" + PhaseId + "' and [phaserevno] <= " + PhaseRev + " and ptcode = 'T'";

            string newQry = @"SELECT TOP 10 [PARTASSMPHASEID]
                                          ,[PARTASSMPOS]
                                          ,[PARTPOS]
                                          ,[PARTREVNO]
                                          ,[PARTNAME]
                                          ,[PARTPROFILE]
                                  FROM Bom_Main_PartTable
                                  where PARTASSMPHASEID like '" + PhaseId + "' And PARTREVNO <= " + PhaseRev + theReleaseRevFilter + " And (PARTMATERIAL LIKE 'A653GR50' " +
                               @" OR  PARTPROFILE like '100C%' or PARTPROFILE like '120C%' or PARTPROFILE like '200C%' or PARTPROFILE like '250C%' or PARTPROFILE like '300C%' or 
                                      PARTPROFILE like '100Z%' or PARTPROFILE like '120Z%' or PARTPROFILE like '200Z%' or PARTPROFILE like '250Z%' or PARTPROFILE like '300Z%')";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForLouverData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [ASSMPHASEID]
                                          ,[ASSMREVNO]
                                       FROM [Bom_Main_AssemblyTable] 
                                      where [ASSMPHASEID] like '" + PhaseId + "' and ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + " AND ASSMTAG LIKE '%LVR'";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckFor300RVData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [ASSMPHASEID]
                                          ,[ASSMREVNO]
                                       FROM [Bom_Main_AssemblyTable] 
                                      where [ASSMPHASEID] like '" + PhaseId + "' and ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + " AND ASSMTAG LIKE '300RV'";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckFor600RVData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and ASSMREVNO > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [ASSMPHASEID]
                                          ,[ASSMREVNO]
                                       FROM [Bom_Main_AssemblyTable] 
                                      where [ASSMPHASEID] like '" + PhaseId + "' and ASSMREVNO <= " + PhaseRev + theReleaseRevFilter + " AND ASSMTAG LIKE '600RV'";

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForPaintFinishData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [phaseid]
                                          ,[phaserevision]
                                      FROM [Bom_Sub_PaintFinish]
                                     where [phaseid] like '" + PhaseId + "' and phaserevision <= " + PhaseRev + theReleaseRevFilter;

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForPaintFinishData_Sec(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [phaseid]
                                          ,[phaserevision]
                                      FROM [Bom_Sub_PaintFinish_Sec]
                                    where [phaseid] like '" + PhaseId + "' and phaserevision <= " + PhaseRev + theReleaseRevFilter;

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }
        public static bool CheckForTUPaintData(string PhaseId, string PhaseRev, int theReleaseRev, bool isWithRev)
        {
            bool isSuccess = false;

            string theReleaseRevFilter = "";

            if (!isWithRev && theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision >= " + theReleaseRev;
            else if (theReleaseRev <= int.Parse(PhaseRev) && int.Parse(PhaseRev) != 0 && theReleaseRev != -1)
                theReleaseRevFilter = " and phaserevision > " + theReleaseRev;

            string newQry = @"SELECT TOP 1 [phaseid]
                                          ,[phaserevision]
                                      FROM [Bom_Sub_touchuppaint]
                                    where [phaseid] like '" + PhaseId + "' and phaserevision <= " + PhaseRev + theReleaseRevFilter;

            SqlDataReader readerVal = DBReader.CollectedfromReader1(newQry);

            if (readerVal.HasRows)
            {
                isSuccess = true;
            }

            return isSuccess;
        }


        //--bom avialable or not--//


        //BOM WEIGHT
        public static DataTable BOMWeightForSelectedPhase(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT AYT.ASSMPHASEID
                                      , SUM (AYT.ASSMTOTWEIGHT) as TOTWT
                                       FROM Bom_Main_AssemblyTable AYT WHERE AYT.ASSMPHASEID like '" + PhaseId + @"' and (AYT.ASSMREVNO) IN 
                                            (SELECT MAX(AT.ASSMREVNO) FROM Bom_Main_AssemblyTable AT 
                                            WHERE AT.ASSMPHASEID like '" + PhaseId + "' and AT.ASSMREVNO <= " + PhaseRev +
                                             @" AND AT.ASSMPHASEID  = AYT.ASSMPHASEID
                                                AND AT.ASSMPOS  = AYT.ASSMPOS
                                                GROUP BY AT.ASSMPHASEID, AT.ASSMPOS) 
                                                AND AYT.ASSMSTATUS NOT LIKE 'DELETED' GROUP BY AYT.ASSMPHASEID
                                 UNION 
                                 SELECT BYT.BOPHASEID
                                      , SUM (BYT.BOTOTALWT) as TOTWT
                                 FROM Bom_Main_BuyoutTable BYT  WHERE BYT.BOPHASEID LIKE '" + PhaseId + @"' AND (BYT.BOREVNO) IN 
                                        (SELECT MAX(BT.BOREVNO) FROM Bom_Main_BuyoutTable BT
                                        WHERE BT.BOPHASEID LIKE '" + PhaseId + "' AND BT.BOREVNO <= " + PhaseRev +
                                        @"  AND BT.BOPHASEID  = BYT.BOPHASEID 
                                            AND BT.BOITEMCODE  = BYT.BOITEMCODE 
                                            AND BT.BOTAG  = BYT.BOTAG 
                                            GROUP BY BT.BOPHASEID, BT.BOTAG, BT.BOITEMCODE) 
                                            AND BYT.BOSTATUS NOT LIKE 'DELETED' GROUP BY BYT.BOPHASEID
                                  UNION
								  SELECT   BYT.PHASEID, sum (BYT.TUTOTWT) as TOTWT
                                  FROM [Bom_Sub_TouchUpPaint] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND  (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_TouchUpPaint BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev + @" AND BT.TUCODE  = BYT.TUCODE 
                                            GROUP BY BT.TUCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' GROUP BY BYT.PHASEID";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        public static DataTable GetTheSelectedAssmData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable AYT WHERE AYT.ASSMPHASEID like '" + PhaseId + @"' and (AYT.ASSMREVNO) IN 
                                            (SELECT MAX(AT.ASSMREVNO) FROM Bom_Main_AssemblyTable AT 
                                            WHERE AT.ASSMPHASEID like '" + PhaseId + "' and AT.ASSMREVNO < " + PhaseRev +
                                             @" AND AT.ASSMPHASEID  = AYT.ASSMPHASEID
                                                AND AT.ASSMPOS  = AYT.ASSMPOS
                                                GROUP BY AT.ASSMPHASEID, AT.ASSMPOS) 
                                                AND AYT.ASSMSTATUS NOT LIKE 'DELETED' ORDER BY AYT.ASSMPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetTheSelectedPartData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
                                      ,[PARTMATERIAL]
                                      ,PARTUNITAREA
                                      ,PARTTOTAREA
                                      ,PARTUNITWEIGHT
                                      ,PARTTOTWEIGHT
                                      ,[PARTSTATUS]
                                      ,[PARTDEPARTMENTSTATUS]
                                      ,[PARTREMARKS]
                                      ,[PARTTAG]
                                      ,[PARTID]
                                      ,[PARTTRIMID]
                                      ,[PARTSHEETINGID]
                                      ,[PARTDOORID]
                                      ,[RMITEMCODE]
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                                FROM Bom_Main_PartTable PRT WHERE PRT.PARTASSMPHASEID like '" + PhaseId + @"' and (PRT.PARTREVNO) IN 
                                            (SELECT MAX(PT.PARTREVNO) FROM Bom_Main_PartTable PT
                                            WHERE PT.PARTASSMPHASEID like '" + PhaseId + "' and PT.PARTREVNO < " + PhaseRev +
                                             @" AND PT.PARTASSMPHASEID  = PRT.PARTASSMPHASEID
                                                AND PT.PARTASSMPOS  = PRT.PARTASSMPOS
                                                AND PT.PARTPOS = PRT.PARTPOS
                                                GROUP BY PT.PARTASSMPHASEID, PT.PARTASSMPOS, PT.PARTPOS)
                                                AND PRT.PARTSTATUS NOT LIKE 'DELETED' ORDER BY PRT.PARTASSMPOS, PRT.PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetTheSelectedBuyoutData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [BOPHASEID]
                                      ,[BOPOS]
                                      ,[BOREVNO]
                                      ,[BOQTY]
                                      ,[BODESCRIPTION]
                                      ,BOUNITWT
                                      ,BOTOTALWT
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
                                      ,CASE WHEN [BOADDITIONALNOTES] IS NULL THEN '' ELSE [BOADDITIONALNOTES] END as [BOADDITIONALNOTES]
                                FROM Bom_Main_BuyoutTable BYT  WHERE BYT.BOPHASEID LIKE '" + PhaseId + @"' AND (BYT.BOREVNO) IN 
                                        (SELECT MAX(BT.BOREVNO) FROM Bom_Main_BuyoutTable BT
                                        WHERE BT.BOPHASEID LIKE '" + PhaseId + "' AND BT.BOREVNO < " + PhaseRev +
                                        @"  AND BT.BOPHASEID  = BYT.BOPHASEID 
                                            AND BT.BOITEMCODE  = BYT.BOITEMCODE 
                                            AND BT.BOTAG  = BYT.BOTAG 
                                            GROUP BY BT.BOPHASEID, BT.BOTAG, BT.BOITEMCODE) 
                                            AND BYT.BOSTATUS NOT LIKE 'DELETED' ORDER BY BYT.BOITEMCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetTheSelectedDeckData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [phaseid]
                                      ,[phaserevno]
                                      ,[panelmark]
                                      ,[ptcode]
                                      ,[ptNo]
                                      ,[paneltype]
                                      ,[unitweight]
                                      ,[extgrade]
                                      ,[extmattype]
                                      ,[extmatfinish]
                                      ,[extprofile]
                                      ,[extthk]
                                      ,[extwidth]
                                      ,[exttopcolor]
                                      ,[extbottcolor]
                                      ,[extweight]
                                      ,[ptstatus]
                                FROM [Bom_Sub_PanelTrimRecords] BYT  WHERE BYT.phaseid LIKE '" + PhaseId + @"' AND (BYT.phaserevno) IN 
                                        (SELECT MAX(BT.phaserevno) FROM Bom_Sub_PanelTrimRecords BT
                                        WHERE BT.phaseid LIKE '" + PhaseId + "' AND BT.phaserevno < " + PhaseRev +
                                        @"  AND BT.phaseid  = BYT.phaseid 
                                            AND BT.panelmark  = BYT.panelmark
                                            GROUP BY BT.phaseid,BT.panelmark) 
                                            AND BYT.PTStatus NOT LIKE 'DELETED' ORDER BY BYT.panelmark";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        public static DataTable GetTheSelectedPaintData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,[COAT]
                                      ,[DFT]
                                      ,[DESCRIPTION]
                                      ,CASE WHEN [MFR] IS NULL THEN '' ELSE [MFR] END as [MFR]
                                      ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                      ,CASE WHEN [REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                      ,[STATUS]
                                FROM [Bom_Sub_PaintFinish] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND  (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_PaintFinish BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION < " + PhaseRev +
                                        @"  AND BT.PFCODE  = BYT.PFCODE 
                                            GROUP BY BT.PFCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetTheSelectedPaintData_Sec(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,[COAT]
                                      ,CASE WHEN [DFT] IS NULL THEN '' ELSE [DFT] END as [DFT]
                                      ,[DESCRIPTION]
                                      ,CASE WHEN [MFR] IS NULL THEN '' ELSE [MFR] END as [MFR]
                                      ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                      ,CASE WHEN [REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                      ,[STATUS] 
                                FROM [Bom_Sub_PaintFinish_Sec] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_PaintFinish_Sec BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION < " + PhaseRev +
                                        @"  AND BT.PFCODE  = BYT.PFCODE 
                                            GROUP BY BT.PFCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetTheSelectedSurfaceTreatment(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,CASE WHEN [SURFACETREATMENTTYPE] IS NULL THEN '' ELSE [SURFACETREATMENTTYPE] END as [SURFACETREATMENTTYPE]
                                      ,CASE WHEN [PRIMER] IS NULL THEN '' ELSE [PRIMER] END as [PRIMER]
                                      ,[Status]
                                FROM [Bom_Sub_SurfaceTreatment] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_SurfaceTreatment BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION < " + PhaseRev +
                                        @"  AND BT.PFCODE  = BYT.PFCODE 
                                            GROUP BY BT.PFCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        //engineering in process
        public static DataTable GetTheAllEngProcessingPhaseData(string ThejobScrch)
        {
            string theFilter = "TOP (200)";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                theFilter = "TOP (50)";

            if (ThejobScrch != "")
            {
                theFilter = "";
                theJobSearch = " and taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = "SELECT  " + theFilter + @" mp.[jobid]
                                       ,mp.[buildingid]
                                       ,mp.[taskid]
                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 1, 5) AS JobIDKey
                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 7, LEN(taskid) - CHARINDEX('-', taskid) + 7) AS PhaseIDKey
                                       ,mp.[taskrevision]
                                       ,mp.[taskrevisionnotes]
                                       ,mp.[Enggroup]
                                       ,mp.[created_on]
                                       ,mp.[created_by]
                                       ,mp.[department_status]
                                       ,mp.[EngReleased]
                                       ,mp.[EngReleased_on]
                                       ,mp.[EngReleased_by]
                                       ,mp.[PPDReleased]
                                       ,mp.[PPDReleased_on]
                                       ,mp.[PPDReleased_by]
                                       ,mp.[identicalbldgs]
                                       ,mp.[specialnotesforshop]
                                       ,mp.[BuildingUsage]
                                        ,'' as PhaseDesc
                                        ,'' as PhaseStatus
                                        ,mp.[department_status] as FinStatus
                                        ,'' as ProjName
                                        ,'' as Customer
                                        ,'' as PMDEngName
                                        ,'' as FICDate
                                FROM Master_EngScheduler mp
                            where mp.department_status like 'EDP'" + theJobSearch + @" and mp.taskrevision in 
                    (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid and mps.department_status like 'EDP' group by mps.taskid )
                            order by JobIDKey DESC, PhaseIDKey";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        //engineering completed
        public static DataTable GetTheAllEngReleasedPhaseData(string ThejobScrch)
        {
            string fulldatastring = " TOP (200) ";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                fulldatastring = "TOP (50)";

            if (ThejobScrch != "")
            {
                fulldatastring = "";
                theJobSearch = " and taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = @"SELECT  " + fulldatastring + @"  mp.[jobid]
                                                   ,mp.[buildingid]
                                                   ,mp.[taskid]
                                                   ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 1, 5) AS JobIDKey
                                                   ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 7, LEN(taskid) - CHARINDEX('-', taskid) + 7) AS PhaseIDKey
                                                   ,mp.[taskrevision]
                                                   ,mp.[taskrevisionnotes]
                                                   ,mp.[Enggroup]
                                                   ,mp.[created_on]
                                                   ,mp.[created_by]
                                                   ,mp.[department_status]
                                                   ,mp.[EngReleased]
                                                   ,mp.[EngReleased_on]
                                                   ,mp.[EngReleased_by]
                                                   ,mp.[PPDReleased]
                                                   ,mp.[PPDReleased_on]
                                                   ,mp.[PPDReleased_by]
                                                   ,mp.[identicalbldgs]
                                                   ,mp.[specialnotesforshop]
                                                   ,mp.[BuildingUsage]
                                                    ,'' as PhaseDesc
                                                    ,'' as PhaseStatus
                                                    ,mp.[department_status] as FinStatus
                                                    ,'' as ProjName
                                                    ,'' as Customer
                                                    ,'' as PMDEngName
                                                    ,'' as FICDate
                                        FROM Master_EngScheduler mp
                                where mp.department_status in ( 'EDC', 'PPC' ) and mp.EngReleased = 1 
                                        and mp.taskrevision in (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid and mp.EngReleased = 1 group by mps.taskid )
                                        " + theJobSearch + " order by EngReleased_on DESC, JobIDKey DESC, PhaseIDKey";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        //PPD in process
        public static DataTable GetTheAllPPDProcessingPhaseData(string ThejobScrch)
        {
            string theFilter = "TOP (200)";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                theFilter = "TOP (50)";

            if (ThejobScrch != "")
            {
                theFilter = "";
                theJobSearch = " and taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = "SELECT  " + theFilter + @"  mp.[jobid]
                                       ,mp.[buildingid]
                                       ,mp.[taskid]
                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 1, 5) AS JobIDKey
                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 7, LEN(taskid) - CHARINDEX('-', taskid) + 7) AS PhaseIDKey
                                       ,mp.[taskrevision]
                                       ,mp.[taskrevisionnotes]
                                       ,mp.[Enggroup]
                                       ,mp.[created_on]
                                       ,mp.[created_by]
                                       ,mp.[department_status]
                                       ,mp.[EngReleased]
                                       ,mp.[EngReleased_on]
                                       ,mp.[EngReleased_by]
                                       ,mp.[PPDReleased]
                                       ,mp.[PPDReleased_on]
                                       ,mp.[PPDReleased_by]
                                       ,mp.[identicalbldgs]
                                       ,mp.[specialnotesforshop]
                                       ,mp.[BuildingUsage]
                                        ,'' as PhaseDesc
                                        ,'' as PhaseStatus
                                        ,'' as FinStatus
                                        ,'' as ProjName
                                        ,'' as Customer
                                        ,'' as PMDEngName
                                        ,'' as FICDate
                                FROM Master_EngScheduler mp
                            where  mp.department_status like 'EDC' " + theJobSearch + @" and mp.taskrevision in 
                    (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid and mps.EngReleased = 1 group by mps.taskid )
                            order by JobIDKey DESC, PhaseIDKey"; //, 'PPC'

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        //PPD completed
        public static DataTable GetTheAllPPDReleasedPhaseData(string ThejobScrch)
        {
            string fulldatastring = " TOP (200) ";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                fulldatastring = "TOP (50)";

            if (ThejobScrch != "")
            {
                fulldatastring = "";
                theJobSearch = " and taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = @"SELECT  " + fulldatastring + @" mp.[jobid]
                                                       ,mp.[buildingid]
                                                       ,mp.[taskid]
                                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 1, 5) AS JobIDKey
                                                       ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 7, LEN(taskid) - CHARINDEX('-', taskid) + 7) AS PhaseIDKey
                                                       ,mp.[taskrevision]
                                                       ,mp.[taskrevisionnotes]
                                                       ,mp.[Enggroup]
                                                       ,mp.[created_on]
                                                       ,mp.[created_by]
                                                       ,mp.[department_status]
                                                       ,mp.[EngReleased]
                                                       ,mp.[EngReleased_on]
                                                       ,mp.[EngReleased_by]
                                                       ,mp.[PPDReleased]
                                                       ,mp.[PPDReleased_on]
                                                       ,mp.[PPDReleased_by]
                                                       ,mp.[identicalbldgs]
                                                       ,mp.[specialnotesforshop]
                                                       ,mp.[BuildingUsage]
                                                        ,'' as PhaseDesc
                                                        ,'' as PhaseStatus
                                                        ,'' as FinStatus
                                                        ,'' as ProjName
                                                        ,'' as Customer
                                                        ,'' as PMDEngName
                                                        ,'' as FICDate
                                        FROM Master_EngScheduler mp
                                where mp.PPDReleased = 1 and mp.PPDReleased_by not like '..' and mp.taskrevision in 
                    (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid and mps.PPDReleased = 1 group by mps.taskid ) "
                                    + theJobSearch + " order by PPDReleased_on DESC, JobIDKey DESC, PhaseIDKey";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        //MAT
        public static DataTable GetAllEngReleasedPhaseData_MAT(string ThejobScrch)
        {
            string fulldatastring = " TOP (200) ";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                fulldatastring = "TOP (50)";

            if (ThejobScrch != "")
            {
                fulldatastring = "";
                theJobSearch = " and taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = @"SELECT  " + fulldatastring + @"  mp.[jobid]
                                                   ,mp.[buildingid]
                                                   ,mp.[taskid]
                                                   ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 1, 5) AS JobIDKey
                                                   ,SUBSTRING(taskid, CHARINDEX('-', taskid) + 7, LEN(taskid) - CHARINDEX('-', taskid) + 7) AS PhaseIDKey
                                                   ,mp.[taskrevision]
                                                   ,mp.[taskrevisionnotes]
                                                   ,mp.[Enggroup]
                                                   ,mp.[created_on]
                                                   ,mp.[created_by]
                                                   ,mp.[department_status]
                                                   ,mp.[EngReleased]
                                                   ,mp.[EngReleased_on]
                                                   ,mp.[EngReleased_by]
                                                   ,mp.[PPDReleased]
                                                   ,mp.[PPDReleased_on]
                                                   ,mp.[PPDReleased_by]
                                                   ,mp.[identicalbldgs]
                                                   ,mp.[specialnotesforshop]
                                                   ,mp.[BuildingUsage]
                                                    ,'' as PhaseDesc
                                                    ,'' as PhaseStatus
                                                    ,mp.[department_status] as FinStatus
                                                    ,'' as ProjName
                                                    ,'' as Customer
                                                    ,'' as PMDEngName
                                                    ,'' as FICDate
                                        FROM Master_EngScheduler mp
                                where mp.department_status in ( 'EDC', 'PPC' ) and mp.EngReleased = 1 and mp.taskrevision in 
                    (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid and mps.EngReleased = 1 group by mps.taskid )"
                                + theJobSearch + " order by PPDReleased_on, EngReleased_on DESC, JobIDKey DESC, PhaseIDKey";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetAllEngReleasedPhaseData_NCR(string ThejobScrch)
        {
            string fulldatastring = " TOP (200) ";
            string theJobSearch = "";

            if (Cart.CurrentUserLocation != "UAE")
                fulldatastring = "TOP (50)";

            if (ThejobScrch != "")
            {
                fulldatastring = "";
                theJobSearch = " and mp.taskid like '%" + ThejobScrch + "%'";
            }

            string newQry = @"SELECT  " + fulldatastring + @"  mp.[jobid],
                                                               mp.[taskid],
                                                               SUBSTRING(mp.taskid, CHARINDEX('-', mp.taskid) + 1, 5) AS JobIDKey,
                                                               SUBSTRING(mp.taskid, CHARINDEX('-', mp.taskid) + 7, LEN(mp.taskid) - CHARINDEX('-', mp.taskid) + 7) AS PhaseIDKey,
                                                               mp.[taskrevision],
                                                               mp.[taskrevisionnotes],
                                                               mp.[Enggroup],
                                                               mp.[department_status],
                                                               mp.[EngReleased],
                                                               mp.[EngReleased_on],
                                                               mp.[EngReleased_by],
                                                               mp.[PPDReleased],
                                                               mp.[PPDReleased_on],
                                                               mp.[PPDReleased_by],
                                                               mp.[identicalbldgs],
                                                               mp.[specialnotesforshop],
                                                               mp.[BuildingUsage],
                                                               sc.StatusCode AS PhaseStatus,
                                                               fsc.StatusCode + ' [' + sc.StatusCode + ']' AS FinanceStatus,
                                                               ep.EmpDetails AS PMDEngName,
	                                                           ut.[user] as Det,
	                                                           eg.GrpName as DetGrp,
	                                                           ut.[chk] as Chk,
	                                                           eh.GrpName as ChkGrp
                                                        FROM Master_EngScheduler mp
	                                                        INNER JOIN [Master_UserTaskAssigned] as ut ON (ut.[taskid] = mp.[taskid] and ut.[taskrevision] = mp.[taskrevision])
	                                                        INNER JOIN [Master_EngGroups] as eg ON (eg.Id = ut.[user_group])
	                                                        INNER JOIN [Master_EngGroups] as eh ON (eh.Id = ut.[chk_group])
	                                                        LEFT JOIN [PimProd].[dbo].[Phases] as ph ON (ph.PhaseCode = mp.taskid AND ph.IsActive = 1)
	                                                        LEFT JOIN [PimProd].[dbo].[StatusConfig] as sc ON (sc.Id = ph.PhaseStatus AND sc.IsActive = 1)
                                                            LEFT JOIN [PimProd].[dbo].[StatusConfig] as fsc ON (fsc.Id = ph.FinanceStatus AND fsc.IsActive = 1)
	                                                        LEFT JOIN [PimProd].[dbo].[Jobs] as JB ON (JB.JobCode = mp.[jobid] AND JB.IsActive = 1)
	                                                        LEFT JOIN [PimProd].[dbo].[EmpLookups] as ep ON (ep.[Id] = JB.[PMDEngineerId])
                                                        WHERE mp.department_status IN ('EDC', 'PPC')
                                                          AND mp.EngReleased = 1
                                                          AND mp.taskrevision IN (
                                                                SELECT MAX(mps.taskrevision)
                                                                FROM Master_EngScheduler mps
                                                                WHERE mps.taskid = mp.taskid
                                                                  AND mps.EngReleased = 1
                                                                GROUP BY mps.taskid
                                                              )"
                                                      + theJobSearch + @"
                                                        ORDER BY 
                                                            mp.[PPDReleased_on],
                                                            mp.[EngReleased_on] DESC,
                                                            JobIDKey DESC,
                                                            PhaseIDKey";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheAllPPDReleasedBuildingData_ForFinance(string theBuildingID)
        {
            string newQry = @"SELECT  ES.buildingid AS BLDGID
                                    , CONCAT(PS.PHASEID, ', R', ES.TASKREVISION, '  (', PS.STATUS, ')') AS NPHASEID
                                    , PS.PHASEID
                                    , PS.STATUS
                                    , PS.RELNUM
									, ES.TASKREVISION
                                  FROM[PRODUCTION_STATUS_SCHEDULER] PS
                                  RIGHT JOIN MASTER_ENGSCHEDULER ES ON PS.PHASEID = ES.TASKID
                                  WHERE PS.PHASEID LIKE '" + theBuildingID + @"%'
                                      AND(ES.DEPARTMENT_STATUS = 'PPC')
                                      --AND(ES.PPDRELEASED_ON < PS.MODIFIEDON) -- PRM Comment: this has to be enabled after sometime..
                                      AND ES.TASKREVISION = (SELECT MAX(ESS.TASKREVISION) FROM MASTER_ENGSCHEDULER ESS WHERE ESS.TASKID LIKE PS.PHASEID
                                      AND ESS.DEPARTMENT_STATUS = 'PPC')
                                      AND PS.RELNUM = (SELECT MAX(PSS.RELNUM) FROM[PRODUCTION_STATUS_SCHEDULER] PSS WHERE PSS.PHASEID LIKE PS.PHASEID)
                                  ORDER BY PS.PHASEID";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetJobFromMainScheduler_ForFinance(string theBuildingID)
        {
            string newQry = @"SELECT [buildingid]  AS BLDGID
	                                  , CONCAT(taskid, ', R', Taskrevision, '  (', 'BO', ')') AS NPHASEID
                                      , taskid as PHASEID
	                                  , 'BO' as STATUS
	                                  , 0 as RELNUM
                                      , TASKREVISION
                                  FROM [eEngineering].[dbo].[Master_EngScheduler] es
                                  WHERE taskid LIKE '" + theBuildingID + @"%' and department_status like 'PPC'
                                  AND ES.TASKREVISION = (SELECT MAX(ESS.TASKREVISION) FROM MASTER_ENGSCHEDULER ESS WHERE ESS.TASKID = ES.TASKID AND DEPARTMENT_STATUS LIKE 'PPC')";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheAllPPDReleasedBuyoutData_ForFinance(string thePhaseID)
        {

            string newQry = @"SELECT	  buildingid AS BLDGID
                                        , CONCAT(TASKID, ', R', TASKREVISION, '  ( Only BO )') AS NPHASEID
                                        , TASKID as PHASEID
                                        , 'BO' as STATUS
                                        , 0 as RELNUM
									    , TASKREVISION
                                      FROM Master_EngScheduler WHERE [taskid] LIKE '" + thePhaseID + @"%'
                                                                          AND (DEPARTMENT_STATUS like 'PPC')";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheAllPPDReleasedBuildingData_ForFinance()
        {
            string newQry = @"SELECT TOP(250) T.* FROM (SELECT DISTINCT (mp.[buildingid]), Substring (mp.[buildingid], CHARINDEX('-',  mp.[buildingid])+1, len([buildingid]) - CHARINDEX('-',  mp.[buildingid])) as BldgIDKey
                                FROM Master_EngScheduler mp
                            where mp.EngReleased = 1 AND mp.PPDReleased = 1) T ";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheAllPPDReleasedPhaseData_ForFinance(string BuildingID)
        {
            string newQry = @"SELECT             mp.[buildingid]
                                                ,CONCAT(Substring (mp.[taskid], CHARINDEX('-',  mp.[taskid])+1, len([taskid]) - CHARINDEX('-',  mp.[taskid])), ' R', mp.[taskrevision]) as PhaseIDKey  
                                                ,mp.[taskrevision]
                                FROM Master_EngScheduler mp
                            where mp.taskrevision in 
                    (select MAX(mps.taskrevision) from Master_EngScheduler mps where mps.taskid = mp.taskid group by mps.taskid )
                            AND mp.EngReleased = 1 AND mp.PPDReleased = 1 AND mp.[buildingid] like '%-" + BuildingID + "' order by PhaseIDKey ASC ";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetTheSelectedPhaseData(string thePhaseID, string thePhaseRevID)
        {
            string newQry = @"SELECT  Top(200)   mp.[jobid]
                                               ,mp.[buildingid]
                                               ,mp.[taskid]
                                               ,Substring (mp.taskid, CHARINDEX('-',  mp.[taskid])+1, len(taskid) - CHARINDEX('-',  mp.[taskid])) as PhaseIDKey
                                               ,mp.[taskrevision]
                                               ,mp.[taskrevisionnotes]
                                               ,mp.[Enggroup]
                                               ,mp.[created_on]
                                               ,mp.[created_by]
                                               ,mp.[department_status]
                                               ,mp.[EngReleased]
                                               ,mp.[EngReleased_on]
                                               ,mp.[EngReleased_by]
                                               ,mp.[PPDReleased]
                                               ,mp.[PPDReleased_on]
                                               ,mp.[PPDReleased_by]
                                               ,mp.[identicalbldgs]
                                               ,mp.[specialnotesforshop]
                                               ,mp.[BuildingUsage]
                                                ,'' as PhaseDesc
                                                ,'' as PhaseStatus
                                                ,'' as FinStatus
                                                ,'' as ProjName
                                                ,'' as Customer
                                                ,'' as PMDEngName
                                FROM Master_EngScheduler mp
                            where mp.taskid like '" + thePhaseID + "' And mp.[taskrevision] = " + thePhaseRevID;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetAllPhaseDataLowerRev_InEngg(string thePhaseID, int thePhaseRevID)
        {
            string newQry = @"SELECT mp.[taskid]
                                    ,Substring (mp.taskid, CHARINDEX('-',  mp.[taskid])+1, len(taskid) - CHARINDEX('-',  mp.[taskid])) as PhaseIDKey
                                    ,mp.[taskrevision]
                                    ,mp.[PPDReleased]
                                FROM Master_EngScheduler mp where mp.[taskid] like '" + thePhaseID + "' And mp.[taskrevision] < " + thePhaseRevID + " Order by taskrevision desc";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetAllPhaseDataLowerRev_InShip(string thePhaseID, int thePhaseRevID)
        {
            string newQry = @"SELECT mp.[taskid]
                                    ,Substring (mp.taskid, CHARINDEX('-',  mp.[taskid])+1, len(taskid) - CHARINDEX('-',  mp.[taskid])) as PhaseIDKey
                                    ,mp.[taskrevision]
                                    ,mp.[PPDReleased]
                                FROM Cmn_IntMasterEngScheduler mp where mp.[taskid] like '" + thePhaseID + "' And mp.[taskrevision] < " + thePhaseRevID + " Order by taskrevision desc";

            DataTable TempDt = DBReader.CollectedfromTable4(newQry);
            return TempDt;
        }

        public static DataTable GetTheSelectedUserTaskData(string PhaseId, string PhaseRev)
        {
            string newQry = @"SELECT    ph.[buildingid]
                                          ,ph.[taskid]
                                          ,ph.[taskrevision]
                                          ,ph.[relnum]
                                          ,ph.[assigned_by]
                                          ,ph.[reqd_rel_date]
                                          ,ph.[enggroup]
                                          ,ph.[tasktag]
                                          ,ph.[usertype]
                                          ,ph.[user]
                                          ,ph.[user_date_assigned]
                                          ,ph.[user_group]
                                          ,eg.GrpName as DetGrp
                                          ,ph.[actual_det_startdate]
                                          ,ph.[actual_det_finishdate]
                                          ,ph.[chk]
                                          ,ph.[chk_date_assigned]
                                          ,ph.[chk_group]
                                          ,ec.GrpName as ChkGrp
                                          ,ph.[actual_chk_startdate]
                                          ,ph.[actual_chk_finishdate]
                                FROM [Master_UserTaskAssigned]  as ph
                                        INNER JOIN Master_EngGroups as eg ON (eg.Id = ph.user_group)
                                        INNER JOIN Master_EngGroups as ec ON (ec.Id = ph.chk_group)
                                        where ph.taskid like '" + PhaseId + "' and ph.taskrevision = " + PhaseRev + " and ph.usertype like 'MAIN'";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetFullDeckingData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable AYT WHERE AYT.ASSMPHASEID like '" + PhaseId + @"' and AYT.ASSMREVNO IN 
                                            (SELECT MAX(AT.ASSMREVNO) FROM Bom_Main_AssemblyTable AT 
                                            WHERE AT.ASSMPHASEID like '" + PhaseId + "' and AT.ASSMREVNO <= " + PhaseRev +
                                             @" AND AT.ASSMPHASEID  = AYT.ASSMPHASEID
                                                AND AT.ASSMPOS  = AYT.ASSMPOS
                                                GROUP BY AT.ASSMPHASEID, AT.ASSMPOS) 
                                                AND (ASSMSHEETINGID LIKE 'P%' or ASSMTRIMID LIKE 'T%') AND AYT.ASSMSTATUS NOT LIKE 'DELETED' ORDER BY AYT.ASSMPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullPanelCodeData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [phaseid]
                                          ,[phaserevno]
                                          ,[panelmark]
                                          ,[ptcode]
                                          ,[ptNo]
                                          ,[paneltype]
                                          ,[unitweight]
                                          ,[extgrade]
                                          ,[extmattype]
                                          ,[extmatfinish]
                                          ,[extprofile]
                                          ,[extthk]
                                          ,[extwidth]
                                          ,[exttopcolor]
                                          ,[extbottcolor]
                                          ,[extweight]
                                          ,[intgrade]
                                          ,[intmattype]
                                          ,[intmatfinish]
                                          ,[intprofile]
                                          ,[intthk]
                                          ,[intwidth]
                                          ,[inttopcolor]
                                          ,[intbottcolor]
                                          ,[intweight]
                                          ,[puthick]
                                          ,[pudensity]
                                          ,[putype]
                                          ,[puweight]
                                          ,[ptStatus]
                                FROM [Bom_Sub_PanelTrimRecords] BYT  WHERE BYT.phaseid LIKE '" + PhaseId + @"' AND  BYT.phaserevno IN 
                                        (SELECT MAX(BT.phaserevno) FROM Bom_Sub_PanelTrimRecords BT
                                        WHERE BT.phaseid LIKE '" + PhaseId + "' AND BT.phaserevno <= " + PhaseRev +
                                        @"  AND BT.phaseid  = BYT.phaseid 
                                            AND BT.panelmark  = BYT.panelmark
                                            GROUP BY BT.phaseid,BT.panelmark) 
                                            AND BYT.PTStatus NOT LIKE 'DELETED' ORDER BY BYT.panelmark";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetFullAssmData_Rev(string PhaseId, int PhaseRev, string QryCheck)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable  WHERE ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO " + QryCheck + PhaseRev +
                                       " AND ASSMREVNO <> 0  ORDER BY ASSMREVNO, ASSMPOS"; //<= 

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable nGetFullAssmData_Rev(string PhaseId, int PhaseRev, string QryFilter)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable  WHERE ASSMPHASEID like '" + PhaseId + "' " + QryFilter +
                                       " ORDER BY ASSMREVNO, ASSMPOS"; //<= 

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullAssmData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [ASSMPHASEID]
                                      ,[ASSMPOS]
                                      ,[ASSMREVNO]
                                      ,[ASSMQTY]
                                      ,[ASSMNAME]
                                      ,[ASSMOVERALL]
                                      ,[ASSMPROFILE]
                                      ,TRY_CAST(LEFT(AYT.[ASSMOVERALL], CHARINDEX('x', AYT.[ASSMOVERALL]) - 1) AS DECIMAL(18,0)) AS ASSMLENGTH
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable AYT WHERE AYT.ASSMPHASEID like '" + PhaseId + @"' and AYT.ASSMREVNO IN 
                                            (SELECT MAX(AT.ASSMREVNO) FROM Bom_Main_AssemblyTable AT 
                                            WHERE AT.ASSMPHASEID like '" + PhaseId + "' and AT.ASSMREVNO <= " + PhaseRev +
                                             @" AND AT.ASSMPHASEID  = AYT.ASSMPHASEID
                                                AND AT.ASSMPOS  = AYT.ASSMPOS
                                                GROUP BY AT.ASSMPHASEID, AT.ASSMPOS) 
                                                AND AYT.ASSMSTATUS NOT LIKE 'DELETED' ORDER BY AYT.ASSMPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetFullReleasedAssmData(string PhaseId)
        {
            string newQry = @"SELECT PSS.PHASEID
                                ,PSR.ASSMPOS 
                                ,PSS.YEAR 
                                ,PSS.MONTH 
                                ,PSS.STATUS 
                                ,PSS.RELNUM 
                                ,PSR.ASSMQTY 
                                ,PSR.SENTQTY 
                                ,PSR.YEAR 
                                ,PSR.MONTH 
                    FROM Production_Status_Scheduler as PSS
                    INNER JOIN Production_Status_Records as PSR on PSR.PHASEID = PSS.PHASEID and PSR.RELNUM = PSS.RELNUM 
                    where PSS.PHASEID like '" + PhaseId + @"'
                    and PSR.ISACTIVE = 1 order by PSR.ASSMPOS ASC, PSR.RELNUM DESC";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetFullPartData_Rev(string PhaseId, int PhaseRev, string QryCheck)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
                                      ,[PARTMATERIAL]
                                      ,PARTUNITAREA
                                      ,PARTTOTAREA
                                      ,PARTUNITWEIGHT
                                      ,PARTTOTWEIGHT
                                      ,[PARTSTATUS]
                                      ,[PARTDEPARTMENTSTATUS]
                                      ,[PARTREMARKS]
                                      ,[PARTTAG]
                                      ,[PARTID]
                                      ,[PARTTRIMID]
                                      ,[PARTSHEETINGID]
                                      ,[PARTDOORID]
                                      ,[RMITEMCODE]
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                                FROM Bom_Main_PartTable WHERE PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO " + QryCheck + PhaseRev +
                                    " and PARTREVNO <> 0 ORDER BY PARTREVNO, PARTASSMPOS, PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable nGetFullPartData_Rev(string PhaseId, int PhaseRev, string QryFilter)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
                                      ,[PARTMATERIAL]
                                      ,PARTUNITAREA
                                      ,PARTTOTAREA
                                      ,PARTUNITWEIGHT
                                      ,PARTTOTWEIGHT
                                      ,[PARTSTATUS]
                                      ,[PARTDEPARTMENTSTATUS]
                                      ,[PARTREMARKS]
                                      ,[PARTTAG]
                                      ,[PARTID]
                                      ,[PARTTRIMID]
                                      ,[PARTSHEETINGID]
                                      ,[PARTDOORID]
                                      ,[RMITEMCODE]
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                                FROM Bom_Main_PartTable WHERE PARTASSMPHASEID like '" + PhaseId + "' " + QryFilter +
                                    " ORDER BY PARTREVNO, PARTASSMPOS, PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetFullPartData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
                                      ,[PARTMATERIAL]
                                      ,PARTUNITAREA
                                      ,PARTTOTAREA
                                      ,PARTUNITWEIGHT
                                      ,PARTTOTWEIGHT
                                      ,[PARTSTATUS]
                                      ,[PARTDEPARTMENTSTATUS]
                                      ,[PARTREMARKS]
                                      ,[PARTTAG]
                                      ,[PARTID]
                                      ,[PARTTRIMID]
                                      ,[PARTSHEETINGID]
                                      ,[PARTDOORID]
                                      ,[RMITEMCODE]
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                                FROM Bom_Main_PartTable PRT WHERE PRT.PARTASSMPHASEID like '" + PhaseId + @"' and (PRT.PARTREVNO) IN 
                                            (SELECT MAX(PT.PARTREVNO) FROM Bom_Main_PartTable PT
                                            WHERE PT.PARTASSMPHASEID like '" + PhaseId + "' and PT.PARTREVNO <= " + PhaseRev +
                                             @" AND PT.PARTASSMPHASEID  = PRT.PARTASSMPHASEID
                                                AND PT.PARTASSMPOS  = PRT.PARTASSMPOS
                                                AND PT.PARTPOS = PRT.PARTPOS
                                                GROUP BY PT.PARTASSMPHASEID, PT.PARTASSMPOS, PT.PARTPOS)
                                                AND PRT.PARTSTATUS NOT LIKE 'DELETED' ORDER BY PRT.PARTASSMPOS, PRT.PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullPartData_ForMaterial(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT
                                [PARTASSMPHASEID],
                                [PARTASSMPOS],
                                [PARTPOS],
                                [PARTREVNO],
                                [PARTQTY],
                                [PARTTOTQTY],
                                [PARTNAME],
                                [PARTPROFILE],
    
                                CASE 
                                    WHEN LEFT([PARTPROFILE], 2) = 'PL' AND [PARTTHICKNESS] <> '0.00' THEN 'PL' + FORMAT([PARTTHICKNESS], '0.##')
                                    ELSE CASE 
                                    WHEN LEFT([PARTPROFILE], 2) = 'SH' AND [PARTTHICKNESS] <> '0.00' THEN 'SH' + FORMAT([PARTTHICKNESS], '0.##')
                                    ELSE [PARTPROFILE]
		                            END
                                END AS [DISPLAYASPARTPROFILE],

                                PARTWIDTH,
                                PARTLENGTH,

                                CASE 
                                    WHEN LEFT(PARTTRIMID, 1) = 'T' THEN FORMAT(PAT.extthk, '0.##') + '-' + ISNULL(PAT.extmattype, '') + ', ' + ISNULL(PAT.extmatfinish, '') + '-' + ISNULL(PAT.exttopcolor, '')
                                    ELSE 
                                        CASE 
                                            WHEN LEFT(PARTSHEETINGID, 1) = 'P' THEN FORMAT(PAT.extthk, '0.##') + '-' + ISNULL(PAT.extmattype, '') + ', ' + ISNULL(PAT.extmatfinish, '') + '-' + ISNULL(PAT.exttopcolor, '')
                                            ELSE [PARTMATERIAL]
                                        END
                                END AS [PARTMATERIAL],

                                PARTUNITAREA,
                                PARTTOTAREA,
                                PARTUNITWEIGHT,
                                PARTTOTWEIGHT,
                                [PARTSTATUS],
                                [PARTDEPARTMENTSTATUS],
                                [PARTREMARKS],
                                [PARTTAG],
                                [PARTID],
                                [PARTTRIMID],
                                [PARTSHEETINGID],
                                [PARTDOORID],
                                [RMITEMCODE],

                                CASE 
                                    WHEN [ADDITIONALNOTES] IS NULL THEN '' 
                                    ELSE [ADDITIONALNOTES] 
                                END AS [ADDITIONALNOTES]

                            FROM Bom_Main_PartTable PRT
                            LEFT JOIN Bom_Sub_PanelTrimRecords AS PAT 
                                ON PAT.phaseid = PRT.PARTASSMPHASEID 
                                AND PAT.PHASEREVNO = PRT.PARTREVNO
	                            AND (PAT.PANELMARK = PRT.PARTTRIMID OR PAT.PANELMARK = PRT.PARTSHEETINGID)

                            WHERE
                                PRT.PARTASSMPHASEID LIKE '" + PhaseId + @"'
                                AND PRT.PARTREVNO IN (
                                    SELECT MAX(PT.PARTREVNO) 
                                    FROM Bom_Main_PartTable PT
                                    WHERE 
                                        PT.PARTASSMPHASEID LIKE '" + PhaseId + @"' 
                                        AND PT.PARTREVNO <= " + PhaseRev + @"
                                        AND PT.PARTASSMPHASEID = PRT.PARTASSMPHASEID
                                        AND PT.PARTASSMPOS = PRT.PARTASSMPOS
                                        AND PT.PARTPOS = PRT.PARTPOS
                                    GROUP BY PT.PARTASSMPHASEID, PT.PARTASSMPOS, PT.PARTPOS
                                )
                                AND PRT.PARTSTATUS NOT LIKE 'DELETED'

                            ORDER BY PRT.PARTASSMPOS, PRT.PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        //for FINANCE
        public static DataTable Get_FIN_FullAssmBuildingData(string BuildingID)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable AYT WHERE AYT.ASSMPHASEID like '" + BuildingID + @"-%' and AYT.ASSMREVNO IN 
                                            (SELECT MAX(AT.ASSMREVNO) FROM Bom_Main_AssemblyTable AT 
                                            WHERE AT.ASSMPHASEID like '" + BuildingID + @"-%'" +
                                            @" AND AT.ASSMPHASEID  = AYT.ASSMPHASEID
                                                AND AT.ASSMPOS  = AYT.ASSMPOS
                                                AND AT.ASSMDEPARTMENTSTATUS = 'PPC'
                                                GROUP BY AT.ASSMPHASEID, AT.ASSMPOS) 
                                                AND AYT.ASSMSTATUS NOT LIKE 'DELETED' ORDER BY AYT.ASSMPHASEID, AYT.ASSMPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable Get_FIN_FullAssmPartBuildingData(string BuildingID)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
                                      ,[PARTMATERIAL]
                                      ,PARTUNITAREA
                                      ,PARTTOTAREA
                                      ,PARTUNITWEIGHT
                                      ,PARTTOTWEIGHT
                                      ,[PARTSTATUS]
                                      ,[PARTDEPARTMENTSTATUS]
                                      ,[PARTREMARKS]
                                      ,[PARTTAG]
                                      ,[PARTID]
                                      ,[PARTTRIMID]
                                      ,[PARTSHEETINGID]
                                      ,[PARTDOORID]
                                      ,[RMITEMCODE]
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                                FROM Bom_Main_PartTable PRT WHERE PRT.PARTASSMPHASEID like '" + BuildingID + @"-%' and (PRT.PARTREVNO) IN 
                                            (SELECT MAX(PT.PARTREVNO) FROM Bom_Main_PartTable PT
                                            WHERE PT.PARTASSMPHASEID like '" + BuildingID + "-%'" +
                                             @" AND PT.PARTASSMPHASEID = PRT.PARTASSMPHASEID
                                                AND PT.PARTASSMPOS = PRT.PARTASSMPOS
                                                AND PT.PARTPOS = PRT.PARTPOS
                                                AND PT.PARTDEPARTMENTSTATUS = 'PPC'
                                                GROUP BY PT.PARTASSMPHASEID, PT.PARTASSMPOS, PT.PARTPOS)
                                                AND PRT.PARTSTATUS NOT LIKE 'DELETED' ORDER BY PRT.PARTASSMPHASEID, PRT.PARTASSMPOS, PRT.PARTPOS";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable Get_FIN_FullBuyoutData(string BuildingID)
        {
            string newQry = @"SELECT [BOPHASEID]
                                      ,[BOPOS]
                                      ,[BOREVNO]
                                      ,[BOQTY]
                                      ,[BODESCRIPTION]
                                      ,BOUNITWT
                                      ,BOTOTALWT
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
                                      ,[GRADE]
                                      ,CASE WHEN [BOADDITIONALNOTES] IS NULL THEN '' ELSE [BOADDITIONALNOTES] END as [BOADDITIONALNOTES]
                                FROM Bom_Main_BuyoutTable BYT  WHERE BYT.BOPHASEID LIKE '" + BuildingID + @"-%' AND BYT.BOREVNO IN 
                                        (SELECT MAX(BT.BOREVNO) FROM Bom_Main_BuyoutTable BT
                                        WHERE BT.BOPHASEID LIKE '" + BuildingID + "-%'" +
                                        @"  AND BT.BOPHASEID  = BYT.BOPHASEID 
                                            AND BT.BOITEMCODE  = BYT.BOITEMCODE 
                                            AND BT.BOTAG  = BYT.BOTAG
                                            AND BT.BODEPARTMENTSTATUS = 'PPC'
                                            GROUP BY BT.BOPHASEID, BT.BOTAG, BT.BOITEMCODE) 
                                            AND BYT.BOSTATUS NOT LIKE 'DELETED' ORDER BY BYT.BOPHASEID, BYT.BOITEMCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;

        }

        public static DataTable nGetFullBuyoutData_Rev(string PhaseId, int PhaseRev, string theReleaseBORevFilter)
        {
            string newQry = @"SELECT [BOPHASEID]
                                      ,[BOPOS]
                                      ,[BOREVNO]
                                      ,[BOQTY]
                                      ,[BODESCRIPTION]
                                      ,BOUNITWT
                                      ,BOTOTALWT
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
                                      ,[GRADE]
                                      ,CASE WHEN [BOADDITIONALNOTES] IS NULL THEN '' ELSE [BOADDITIONALNOTES] END as [BOADDITIONALNOTES]
                                FROM Bom_Main_BuyoutTable WHERE BOPHASEID LIKE '" + PhaseId + "' " + theReleaseBORevFilter +
                                " ORDER BY BOREVNO, BOITEMCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;

        }
        public static DataTable GetFullBuyoutData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [BOPHASEID]
                                      ,[BOPOS]
                                      ,[BOREVNO]
                                      ,[BOQTY]
                                      ,[BODESCRIPTION]
                                      ,BOUNITWT
                                      ,BOTOTALWT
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
                                      ,[GRADE]
                                      ,CASE WHEN [BOADDITIONALNOTES] IS NULL THEN '' ELSE [BOADDITIONALNOTES] END as [BOADDITIONALNOTES]
                                FROM Bom_Main_BuyoutTable BYT  WHERE BYT.BOPHASEID LIKE '" + PhaseId + @"' AND BYT.BOREVNO IN 
                                        (SELECT MAX(BT.BOREVNO) FROM Bom_Main_BuyoutTable BT
                                        WHERE BT.BOPHASEID LIKE '" + PhaseId + "' AND BT.BOREVNO <= " + PhaseRev +
                                        @"  AND BT.BOPHASEID  = BYT.BOPHASEID 
                                            AND BT.BOITEMCODE  = BYT.BOITEMCODE 
                                            AND BT.BOTAG  = BYT.BOTAG 
                                            GROUP BY BT.BOPHASEID, BT.BOTAG, BT.BOITEMCODE) 
                                            AND BYT.BO_SHOP_OR_SITE LIKE 'SITE'
                                            AND BYT.BOSTATUS NOT LIKE 'DELETED' ORDER BY BYT.BOITEMCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;

        }

        public static DataTable GetFullPaintData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,[COAT]
                                      ,[DFT]
                                      ,[DESCRIPTION]
                                      ,CASE WHEN [MFR] IS NULL THEN '' ELSE [MFR] END as [MFR]
                                      ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                      ,CASE WHEN [REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                      ,[STATUS]
                                FROM [Bom_Sub_PaintFinish] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND  (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_PaintFinish BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev +
                                        @"  AND BT.PHASEID = BYT.PHASEID
                                            AND BT.PFCODE  = BYT.PFCODE 
                                            AND BT.COAT  = BYT.COAT 
                                                GROUP BY BT.PFCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullPaintData_Sec(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,[COAT]
                                      ,CASE WHEN [DFT] IS NULL THEN '' ELSE [DFT] END as [DFT]
                                      ,[DESCRIPTION]
                                      ,CASE WHEN [MFR] IS NULL THEN '' ELSE [MFR] END as [MFR]
                                      ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                      ,CASE WHEN [REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                      ,[STATUS]
                                FROM [Bom_Sub_PaintFinish_Sec] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_PaintFinish_Sec BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev +
                                        @"  AND BT.PHASEID = BYT.PHASEID
                                            AND BT.PFCODE  = BYT.PFCODE 
                                            AND BT.COAT  = BYT.COAT
                                            GROUP BY BT.PFCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullSurfaceTreatment_Primary(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,CASE WHEN [SURFACETREATMENTTYPE] IS NULL THEN '' ELSE [SURFACETREATMENTTYPE] END as [SURFACETREATMENTTYPE]
                                      ,CASE WHEN [PRIMER] IS NULL THEN '' ELSE [PRIMER] END as [PRIMER]
                                      ,[Status]
                                FROM [Bom_Sub_SurfaceTreatment] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_SurfaceTreatment BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev +
                                        @"  AND PFCODE like 'PF%'
                                            AND BT.PHASEID = BYT.PHASEID
                                            AND BT.PFCODE  = BYT.PFCODE 
                                         GROUP BY BT.PFCODE) 
                                         AND PFCODE like 'PF%' AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullSurfaceTreatment_Second(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT   [PHASEID]
                                      ,[PHASEREVISION]
                                      ,[PFCODE]
                                      ,CASE WHEN [SURFACETREATMENTTYPE] IS NULL THEN '' ELSE [SURFACETREATMENTTYPE] END as [SURFACETREATMENTTYPE]
                                      ,CASE WHEN [PRIMER] IS NULL THEN '' ELSE [PRIMER] END as [PRIMER]
                                      ,[Status]
                                FROM [Bom_Sub_SurfaceTreatment] BYT  WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_SurfaceTreatment BT
                                        WHERE BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev +
                                        @"  AND PFCODE like 'GF%'
                                            AND BT.PHASEID = BYT.PHASEID
                                            AND BT.PFCODE  = BYT.PFCODE 
                                         GROUP BY BT.PFCODE) 
                                         AND PFCODE like 'GF%'AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.PFCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetFullTUPaintData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT       [PHASEID]
                                          ,[PHASEREVISION]
                                          ,[TUCODE]
                                          ,[TUQTY]
                                          ,[TUDESCRIPTION]
                                          ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                          ,[ISCAN]
                                          ,[ISLITER]
                                          ,[TUUNITWT]
                                          ,[TUTOTWT]
                                          ,CASE WHEN[REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                          ,[STATUS]
                                FROM [Bom_Sub_touchuppaint] BYT WHERE BYT.PHASEID LIKE '" + PhaseId + @"' AND  (BYT.PHASEREVISION) IN 
                                        (SELECT MAX(BT.PHASEREVISION) FROM Bom_Sub_touchuppaint BT
                                        WHERE       BT.PHASEID LIKE '" + PhaseId + "' AND BT.PHASEREVISION <= " + PhaseRev +
                                        @"      AND BT.PHASEID = BYT.PHASEID
                                                AND BT.TUCODE  = BYT.TUCODE 
                                            GROUP BY BT.TUCODE) 
                                            AND BYT.STATUS NOT LIKE 'DELETED' ORDER BY BYT.TUCODE";

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }

        public static DataTable GetCurRevAssmData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [ASSMPHASEID]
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
                                      ,CASE WHEN [ASSMADDNOTES] IS NULL THEN '' ELSE [ASSMADDNOTES] END as [ASSMADDNOTES] 
                                       FROM Bom_Main_AssemblyTable  WHERE ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO = " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetCurRevPartData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [PARTASSMPHASEID]
                                      ,[PARTASSMPOS]
                                      ,[PARTPOS]
                                      ,[PARTREVNO]
                                      ,[PARTQTY]
                                      ,[PARTTOTQTY]
                                      ,[PARTNAME]
                                      ,[PARTPROFILE]
                                      ,PARTTHICKNESS
                                      ,PARTWIDTH
                                      ,PARTLENGTH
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
                                      ,CASE WHEN [ADDITIONALNOTES] IS NULL THEN '' ELSE [ADDITIONALNOTES] END as [ADDITIONALNOTES]
                             FROM Bom_Main_PartTable WHERE PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO = " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }
        public static DataTable GetCurRevBOData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT [BOPHASEID]
                                      ,[BOPOS]
                                      ,[BOREVNO]
                                      ,[BOQTY]
                                      ,[BODESCRIPTION]
                                      ,BOUNITWT
                                      ,BOTOTALWT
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
                                      ,[GRADE]
                                      ,CASE WHEN [BOADDITIONALNOTES] IS NULL THEN '' ELSE [BOADDITIONALNOTES] END as [BOADDITIONALNOTES]
                                FROM Bom_Main_BuyoutTable WHERE BOPHASEID LIKE '" + PhaseId + "' AND BOREVNO = " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;

        }
        public static DataTable GetCurRevPaintData(string PhaseId, int PhaseRev)
        {
            string newQry = @"SELECT       [PHASEID]
                                          ,[PHASEREVISION]
                                          ,[TUCODE]
                                          ,[TUQTY]
                                          ,[TUDESCRIPTION]
                                          ,CASE WHEN [COLOR] IS NULL THEN '' ELSE [COLOR] END as [COLOR]
                                          ,[ISCAN]
                                          ,[ISLITER]
                                          ,[TUUNITWT]
                                          ,[TUTOTWT]
                                          ,CASE WHEN[REMARKS] IS NULL THEN '' ELSE [REMARKS] END as [REMARKS]
                                          ,[STATUS]
                                FROM [Bom_Sub_touchuppaint] WHERE PHASEID LIKE '" + PhaseId + "' AND PHASEREVISION = " + PhaseRev;

            DataTable TempDt = DBReader.CollectedfromTable1(newQry);
            return TempDt;
        }


        //----------------------------------Sheeting BOM------------------------------//
        public static int GetThePanelTrim_MaxCodeRev(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT  MAX (ptNo) as ptNo
                                  FROM Bom_Sub_PanelTrimRecords
                                  where phaseid like '" + PhaseId + "' AND phaserevno < " + PhaseRev + " and IsActive = 1 GROUP BY phaseid";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["ptNo"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }


        public static int GetAssemblyTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                from Bom_Main_AssemblyTable AT 
                                            WHERE  (ASSMPHASEID like '" + PhaseId + "') AND (ASSMREVNO = " + PhaseRev + ")";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetBuyoutTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Main_BuyoutTable
                                                WHERE (BOPHASEID LIKE '" + PhaseId + "') AND (BOREVNO = " + PhaseRev + ")";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetTUPTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Sub_touchuppaint
                                                WHERE (PHASEID LIKE '" + PhaseId + "') AND (PHASEREVISION = " + PhaseRev + ")";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetPaintMainTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Sub_PaintFinish
                                                WHERE (PHASEID LIKE '" + PhaseId + "') AND (PHASEREVISION = " + PhaseRev + ")";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetPaintSubTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Sub_PaintFinish_Sec
                                                WHERE (PHASEID LIKE '" + PhaseId + "') AND (PHASEREVISION = " + PhaseRev + ")";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetPaintSurfMainTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Sub_SurfaceTreatment
                                                WHERE PHASEID LIKE '" + PhaseId + "' AND PHASEREVISION = " + PhaseRev + " AND PFCODE like 'PF%'";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetPaintSurfSubTotalCount(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT        COUNT(*) AS Total
                                                FROM  Bom_Sub_SurfaceTreatment
                                                WHERE PHASEID LIKE '" + PhaseId + "' AND PHASEREVISION = " + PhaseRev + " AND PFCODE like 'GF%'";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int GetPaintFASTotalCount(string jobno, string buildingno, string phaseno, string uploadtype, int revision)
        {
            int TheMaxRev = 0;

            try
            {

                string newQry = @"@""SELECT        COUNT(*) AS Total
                                                FROM  Master_FAS
                                                where   JOB_NO = '" + jobno + "' and " +
                                                     " BUILDING_NO = '" + buildingno + "' and " +
                                                     " PHASE_NO = '" + phaseno + "' and " +
                                                     " UPLOAD_TYPE = '" + uploadtype + "' and " +
                                                     " PHASE_REV_NO = " + revision;


                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    TheMaxRev = int.Parse(TempDt.Rows[0]["Total"].ToString());
                }
                else
                {
                    TheMaxRev = 1;
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }


        public static int Get_PPC_MaxPhaseRev_2(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT MAX(taskrevision) as taskrevision
                                    FROM Master_EngScheduler WHERE taskid LIKE '" + PhaseId + "' AND taskrevision < " + PhaseRev + " AND department_status LIKE 'PPC'";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    if (TempDt.Rows[0]["taskrevision"].ToString() != "")
                        TheMaxRev = int.Parse(TempDt.Rows[0]["taskrevision"].ToString());
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int Get_PPC_MaxPhaseRev(string PhaseId, int PhaseRev)
        {
            int TheMaxRev = -1;

            try
            {
                string newQry = @"SELECT MAX(taskrevision) as taskrevision
                                    FROM Master_EngScheduler WHERE taskid LIKE '" + PhaseId + "' AND taskrevision <= " + PhaseRev + " AND department_status LIKE 'PPC'";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    if (TempDt.Rows[0]["taskrevision"].ToString() != "")
                        TheMaxRev = int.Parse(TempDt.Rows[0]["taskrevision"].ToString());
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }

        public static int Get_PPC_PhaseRev_AfterProductionStatusUpdate(string PhaseId, string PhaseStatusModifiedOn)
        {
            int TheMaxRev = 0;

            try
            {
                string newQry = @"SELECT MAX(taskrevision) as taskrevision
                                    FROM Master_EngScheduler WHERE taskid LIKE '" + PhaseId + "' AND department_status LIKE 'PPC'"
                                    + " AND (PPDReleased_on < CAST('" + PhaseStatusModifiedOn + "' AS DATETIME)) ";

                DataTable TempDt = DBReader.CollectedfromTable1(newQry);

                if (TempDt.Rows.Count > 0)
                {
                    if (TempDt.Rows[0]["taskrevision"].ToString() != "")
                        TheMaxRev = int.Parse(TempDt.Rows[0]["taskrevision"].ToString());
                }
            }
            catch (Exception ep)
            {
                TheMaxRev = -1;
                MessageBox.Show(ep.Message);
            }

            return TheMaxRev;
        }
        public static bool IsEngFileAlreadyExists_InNCR(int ncrNo, int ncrYear, string uploadType, string fileName)
        {
            try
            {
                if (ncrNo <= 0) return false;
                if (ncrYear <= 0) return false;
                if (string.IsNullOrWhiteSpace(uploadType)) return false;
                if (string.IsNullOrWhiteSpace(fileName)) return false;

                string safeUploadType = uploadType.Replace("'", "''").Trim();
                string safeFileName = fileName.Replace("'", "''").Trim();

                string sql =
                    "SELECT TOP 1 1 AS ExistsFlag " +
                    "FROM [eEngineering].[dbo].[Master_NCRENGFAS] " +
                    "WHERE [NCRNO] = " + ncrNo + " " +
                    "AND [NCRYEAR] = " + ncrYear + " " +
                    "AND UPPER(LTRIM(RTRIM([UploadType]))) = UPPER('" + safeUploadType + "') " +
                    "AND UPPER(LTRIM(RTRIM([ENGFILENAME]))) = UPPER('" + safeFileName + "')";

                DataTable dt = DBReader.CollectedfromTable1(sql);
                return (dt != null && dt.Rows.Count > 0);
            }
            catch (Exception ep)
            {
                MessageBox.Show("Error in IsEngFileAlreadyExists_InNCR : " + ep.Message,
                    "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        public static int GetLatestRevFromFAS_ForFile(
    string enquiryCode, string jobNo, string buildingNo,
    string phase, string uploadType, string rawFileName)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(rawFileName)) return -1;

                string safeEnq = (enquiryCode ?? "").Replace("'", "''");
                string safeJob = (jobNo ?? "").Replace("'", "''");
                string safeBld = (buildingNo ?? "").Replace("'", "''");
                string safePhase = (phase ?? "").Replace("'", "''");
                string safeUpload = (uploadType ?? "").Replace("'", "''");
                string safeFile = (rawFileName ?? "").Replace("'", "''");

                string sql = $@"SELECT TOP 1 [PHASE_REV_NO]
                        FROM [eEngineering].[dbo].[Master_FAS]
                        WHERE ENQUIRY_CODE = '{safeEnq}'
                          AND JOB_NO       = '{safeJob}'
                          AND BUILDING_NO  = '{safeBld}'
                          AND PHASE_NO     = '{safePhase}'
                          AND UPLOAD_TYPE  = '{safeUpload}'
                          AND FILE_NAME_RAW = '{safeFile}'
                          AND ISNULL([ACTION],'') != 'DELETED'
                        ORDER BY PHASE_REV_NO DESC";

                DataTable dt = CollectedfromTable1(sql);

                if (dt != null && dt.Rows.Count > 0 &&
                    dt.Rows[0]["PHASE_REV_NO"] != DBNull.Value)
                {
                    return Convert.ToInt32(dt.Rows[0]["PHASE_REV_NO"]);
                }
            }
            catch { }

            return -1; // not found
        }
    }
}
