using AppCode;
using CADImport.Export.SimpleCADtoDXF;
using ICSharpCode.SharpZipLib.Zip;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.ComponentModel.Design.ObjectSelectorEditor;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.Rebar;

namespace DBClasses
{
    class DBUpdate
    {
        public static void Delete_NCRENG_File(int ncrNo, int ncrYear, string fileName, string uploadType)
        {
            if (ncrNo <= 0) return;
            if (ncrYear <= 0) return;
            if (string.IsNullOrWhiteSpace(fileName)) return;

            string safeFileName = fileName.Replace("'", "''").Trim();

            string safeUploadType = "";
            if (!string.IsNullOrWhiteSpace(uploadType))
                safeUploadType = uploadType.Trim().Replace("'", "''").ToUpperInvariant();

            string sql = @"DELETE FROM [eEngineering].[dbo].[Master_NCRENGFAS] " +
                         "WHERE [NCRNO] = " + ncrNo + " " +
                         "AND [NCRYEAR] = " + ncrYear + " " +
                         "AND UPPER(LTRIM(RTRIM([ENGFILENAME]))) = UPPER('" + safeFileName + "')";

            if (!string.IsNullOrWhiteSpace(safeUploadType))
                sql += " AND UPPER(LTRIM(RTRIM(ISNULL([UPLOADTYPE],'')))) = '" + safeUploadType + "'";

            string[] queries = new string[] { sql };
            SqlServerDB.ExecuteTheQuery1(queries);
        }

        public static bool Update_NCREngTreeSelected(ref string[] queries, string ncrNo, string ncrYear, bool isSelected)
        {
            bool isSuccess = false;

            try
            {
                if (string.IsNullOrWhiteSpace(ncrNo) || string.IsNullOrWhiteSpace(ncrYear))
                    return false;

                if (!int.TryParse(ncrYear.Trim(), out int y))
                {
                    MessageBox.Show("Invalid NCR year: " + ncrYear,
                                    "Error::Contact PD Department",
                                    MessageBoxButtons.OK,
                                    MessageBoxIcon.Error);
                    return false;
                }

                int flag = isSelected ? 1 : 0;

                // Build NCR condition (single OR IN) in one flow
                string ncrCondition = "";

                string trimmedNo = ncrNo.Trim();
                if (trimmedNo.Contains(","))
                {
                    string cleaned = string.Join(",",
                        trimmedNo.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                                 .Select(x => x.Trim())
                                 .Where(x => int.TryParse(x, out _)));

                    if (string.IsNullOrWhiteSpace(cleaned))
                    {
                        MessageBox.Show("Invalid NCR number list: " + ncrNo,
                                        "Error::Contact PD Department",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error);
                        return false;
                    }

                    ncrCondition = " [NCRNO] IN (" + cleaned + ")";
                }
                else
                {
                    if (!int.TryParse(trimmedNo, out int n))
                    {
                        MessageBox.Show("Invalid NCR number: " + ncrNo,
                                        "Error::Contact PD Department",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error);
                        return false;
                    }

                    ncrCondition = " [NCRNO] = " + n;
                }

                string whereClause = " WHERE " + ncrCondition + " AND [NCRYEAR] = " + y;

                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] =
                    "UPDATE [eEngineering].[dbo].[Master_NCRScheduler] " +
                    "SET [ISENGTREESELECTED] = " + flag + " " +
                    whereClause + ";";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCREngTreeSelected: " + ex.Message,
                    "Error::Contact PD Department",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static bool Update_NCRStatus(ref string[] queries,string PhaseId, string PhaseRev,string NCRNo, string NCRYear,
            string EmailNote, string DeptStatus,
            bool bomFlag, bool rejFlag)
        {
            bool isSuccess = false;

            try
            {
                string safePhaseId = (PhaseId ?? "").Replace("'", "''").Trim();
                string safeNote = (EmailNote ?? "").Replace("'", "''");

                string revDigits = new string((PhaseRev ?? "0").Where(char.IsDigit).ToArray());
                if (string.IsNullOrWhiteSpace(revDigits)) revDigits = "0";

                string setClause =
                    " DEPARTMENT_STATUS = '" + DeptStatus + "', " +
                    " ENGEMAILNOTE = N'" + safeNote + "', " +
                    " ISBOMREVISION = " + (bomFlag ? 1 : 0) + ", " +
                    " ISREJECTED = " + (rejFlag ? 1 : 0) + ", " +
                    " DONEBY = N'" + Cart.CurrentUserIni + "', " +
                    " DONEDATE = Format(getdate(), 'yyyy-MM-dd hh:mm:ss tt')";

                if (DeptStatus == "QPC" || DeptStatus == "PPC")
                    setClause += ", ISACTIVE = 0";

                string whereClause =
                    " WHERE [PHASEID] = N'" + safePhaseId + "' AND [PHASEREV] = " + revDigits;

                if (NCRNo.Contains(","))
                    whereClause += " AND [NCRNO] IN (" + NCRNo + ") AND [NCRYEAR] = " + NCRYear;
                else
                    whereClause += " AND [NCRNO] = " + NCRNo + " AND [NCRYEAR] = " + NCRYear;

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] =
                    @"UPDATE [eEngineering].[dbo].[Master_NCRScheduler] SET " + setClause + whereClause + ";";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCRStatus: " + ex.Message,
                    "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }
        public static bool Update_NCRStatus(ref string[] queries, string NCRNo, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {
                DeptStatus = (DeptStatus ?? "").Trim().ToUpperInvariant();

                string setClause = " DEPARTMENT_STATUS = '" + DeptStatus + "'";

                if (DeptStatus == "QPC" || DeptStatus == "PPC")
                {
                    setClause += ", ISACTIVE = 0";
                    setClause += ", ISENGTREESELECTED = 0";   
                }

                string whereClause = "";
                if (!string.IsNullOrWhiteSpace(NCRNo) && NCRNo.Contains(","))
                    whereClause = " WHERE [NCRNO] IN (" + NCRNo + ")";
                else
                    whereClause = " WHERE [NCRNO] = " + NCRNo;

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] =
                    @"UPDATE [eEngineering].[dbo].[Master_NCRScheduler] SET " + setClause + whereClause + ";";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCRStatus: " + ex.Message,
                    "Error::Contact PD Department",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }


        public static bool Update_NCRStatus(ref string[] queries, string NCRNo, string NCRYear, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {
                DeptStatus = (DeptStatus ?? "").Trim().ToUpperInvariant();

                string setClause = " DEPARTMENT_STATUS = '" + DeptStatus + "'";

                if (DeptStatus == "QPC" || DeptStatus == "PPC")
                {
                    setClause += ", ISACTIVE = 0";
                    setClause += ", ISENGTREESELECTED = 0";   
                }

                string whereClause = "";

                // NCRYear is mandatory here
                if (string.IsNullOrWhiteSpace(NCRYear))
                    return false;

                if (!string.IsNullOrWhiteSpace(NCRNo) && NCRNo.Contains(","))
                    whereClause = " WHERE [NCRYEAR] = " + NCRYear + " AND [NCRNO] IN (" + NCRNo + ")";
                else
                    whereClause = " WHERE [NCRYEAR] = " + NCRYear + " AND [NCRNO] = " + NCRNo;

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] =
                    @"UPDATE [eEngineering].[dbo].[Master_NCRScheduler] SET " + setClause + whereClause + ";";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCRStatus (Year): " + ex.Message,
                    "Error::Contact PD Department",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }
        public static bool Update_NCREngEmailNote(ref string[] queries, string ncrNo, string ncrYr, string engEmailNote)
        {
            bool isSuccess = false;

            try
            {
                string safeNote = (engEmailNote ?? string.Empty)
                    .Replace("'", "''")
                    .Replace(Environment.NewLine, " ");

                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] =
                    "UPDATE [eEngineering].[dbo].[Master_NCRScheduler] " +
                    "SET [ENGEMAILNOTE] = N'" + safeNote + "' " +
                    "WHERE [NCRNO] = " + ncrNo + " AND [NCRYear] = " + ncrYr;

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCREngEmailNote: " + ex.Message,
                                "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static bool Update_NCREngFlags(ref string[] queries, string ncrNo,string ncrYear, bool isBomRevision, bool isRejected)
        {
            bool isSuccess = false;

            try
            {
                if (string.IsNullOrWhiteSpace(ncrNo))
                    return false;

                int bomFlag = isBomRevision ? 1 : 0;
                int rejFlag = isRejected ? 1 : 0;

                string whereClause;

                if (ncrNo.Contains(","))
                {
                    string cleaned = string.Join(",",
                        ncrNo.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                             .Select(x => x.Trim()));

                    whereClause = " WHERE [NCRNO] IN (" + cleaned + ") and ";
                }
                else
                {
                    if (!int.TryParse(ncrNo.Trim(), out int n))
                    {
                        MessageBox.Show("Invalid NCR number: " + ncrNo,
                                        "Error::Contact PD Department",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error);
                        return false;
                    }

                    whereClause = " WHERE [NCRNO] = " + n;
                }

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = "UPDATE [eEngineering].[dbo].[Master_NCRScheduler] " + "SET [ISBOMREVISION] = " + bomFlag + ", " + "    [ISREJECTED] = " + rejFlag + " " + whereClause + ";";

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error in Update_NCREngFlags: " + ex.Message,
                    "Error::Contact PD Department",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static bool Delete_AllUnusedNCRNo(ref string[] queries)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [eEngineering].[dbo].[Master_NCRScheduler] where [DEPARTMENT_STATUS] IS NULL AND [ISACTIVE] IS NULL AND [REQUESTEDBY] like '" + Environment.UserName + "'";
                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_NCRNo " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Delete_NCRNo(ref string[] queries, string PhaseId, string PhaseRev, string NCRNo, string NCRYear)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [eEngineering].[dbo].[Master_NCRScheduler] where [PHASEID] like '" + PhaseId + "' and [PHASEREV] = " + PhaseRev + " and [NCRNO] = " + NCRNo + " and [NCRYEAR] = " + NCRYear;

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [eEngineering].[dbo].[Master_NCRFAS] WHERE [NCRNO] = " + NCRNo + " and [NCRYEAR] = " + NCRYear;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_NCRNo " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static void Delete_NCRFAS_File(int ncrNo, int ncrYear, string fileName)
        {
            if (string.IsNullOrWhiteSpace(fileName))
                return;

            string safeFileName = fileName.Replace("'", "''");

            string sql =
                @"DELETE FROM [eEngineering].[dbo].[Master_NCRFAS] WHERE [NCRNO] = " + ncrNo + @" AND [NCRYEAR] = " + ncrYear + @"
                AND [FILENAME] = '" + safeFileName + @"'";

            string[] queries = new string[] { sql };
            SqlServerDB.ExecuteTheQuery1(queries);
        }
        public static bool Update_NCRDataRelease(ref string[] queries, string PhaseId, string PhaseRev, string NCRNo, string NCRYear, string DeptStatus, string theNote)
        {
            bool isSuccess = false;

            try
            {

                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE [eEngineering].[dbo].[Master_NCRScheduler] " +
                                                    " SET ISACTIVE = 1," +
                                                    " DEPARTMENT_STATUS = '" + DeptStatus + "'," +
                                                    " NCREMAILNOTE = '" + theNote + "'" +
                                                    " where [NCRNO] = " + NCRNo + " AND [NCRYEAR] = " + NCRYear;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Master_EngScheduler " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        #region Releasing data


        public static bool Update_PhaseRelease(ref string[] queries, string empIni, string PhaseId, int PhaseRev, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {

                Array.Resize(ref queries, queries.Length + 1);

                if (DeptStatus == "EDC")
                    queries[queries.Length - 1] = @"UPDATE Master_EngScheduler " +
                                                        " SET EngReleased = 1 ," +
                                                        " department_status = '" + DeptStatus + "' ," +
                                                        " EngReleased_on = " + "Format (getdate(), 'yyyy-MM-dd hh:mm:ss tt') ," +
                                                        " EngReleased_by = '" + empIni + "'" +
                                                        " where taskid like '" + PhaseId + "' and taskrevision = " + PhaseRev;
                else
                    queries[queries.Length - 1] = @"UPDATE Master_EngScheduler " +
                                                        " SET PPDReleased = 1 ," +
                                                        " department_status = '" + DeptStatus + "' ," +
                                                        " PPDReleased_on = " + "Format (getdate(), 'yyyy-MM-dd hh:mm:ss tt') ," +
                                                        " PPDReleased_by = '" + empIni + "'" +
                                                        " where taskid like '" + PhaseId + "' and taskrevision = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Master_EngScheduler " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }
        public static bool Update_AssemblyDataRelease(ref string[] queries, string empIni, string PhaseId, int PhaseRev, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE Bom_Main_AssemblyTable " +
                                                        " SET ASSMDEPARTMENTSTATUS = '" + DeptStatus + "' " +
                                                        " where ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_AssemblyTable " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }
        public static bool Update_PartDataRelease(ref string[] queries, string empIni, string PhaseId, int PhaseRev, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE Bom_Main_PartTable " +
                                                        " SET PARTDEPARTMENTSTATUS = '" + DeptStatus + "' " +
                                                        " where PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_AssemblyTable " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }
        public static bool Update_BuyoutDataRelease(ref string[] queries, string empIni, string PhaseId, int PhaseRev, string DeptStatus)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE Bom_Main_BuyoutTable " +
                                                        " SET BODEPARTMENTSTATUS = '" + DeptStatus + "' " +
                                                        " where BOPHASEID like '" + PhaseId + "' and BOREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_BuyoutTable " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static bool Update_ERPCode(ref string[] queries, string NewErpCode, string PhaseId, string PhaseRev, string AssmPos, string PartPos)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE Bom_Main_PartTable " +
                                                            " SET RMITEMCODE = '" + NewErpCode + "' " +
                                                        " where PARTASSMPHASEID like '" + PhaseId + "'" +
                                                            " and PARTREVNO = " + PhaseRev +
                                                            " and PARTASSMPOS like '" + AssmPos + "'" +
                                                            " and PARTPOS like '" + PartPos + "'";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_BuyoutTable " + ex.Message, "Error::Contact PD Department", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;
        }

        #endregion


        public static bool Delete_PaintData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [Bom_Sub_PaintFinish] where [phaseid] like '" + PhaseId + "' and [phaserevision] = " + PhaseRev;
                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_PaintData " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_PaintData_Sec(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [Bom_Sub_PaintFinish_Sec] where [phaseid] like '" + PhaseId + "' and [phaserevision] = " + PhaseRev;
                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_PaintData_Sec " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_PaintData_Surf(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"DELETE FROM [Bom_Sub_SurfaceTreatment] where [phaseid] like '" + PhaseId + "' and [phaserevision] = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_PaintData " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }

        public static bool Delete_PhaseData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Master_EngScheduler where taskid like '" + PhaseId + "' and taskrevision = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Master_EngScheduler " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_DeckData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Sub_PanelTrimRecords where [phaseid] like '" + PhaseId + "' and [phaserevno] = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Sub_PanelTrimRecords " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_BOData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Main_BuyoutTable where BOPHASEID like '" + PhaseId + "' and BOREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_BuyoutTable " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_AssmData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Main_AssemblyTable where ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_AssemblyTable " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Delete_PartData(ref string[] queries, string PhaseId, int PhaseRev)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Main_PartTable where PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO = " + PhaseRev;

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_PartTable " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }



        public static bool Ignore_AssmData_Rev(ref string[] queries, string PhaseId, int PhaseRev, string AssmPos)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Main_AssemblyTable where ASSMPHASEID like '" + PhaseId + "' and ASSMREVNO = " + PhaseRev + " and ASSMPOS Like '" + AssmPos + "'";
                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_AssemblyTable " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Ignore_PartData_Rev(ref string[] queries, string PhaseId, int PhaseRev, string AssmPos)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);

                queries[queries.Length - 1] = @"DELETE FROM Bom_Main_PartTable where PARTASSMPHASEID like '" + PhaseId + "' and PARTREVNO = " + PhaseRev + " and PARTASSMPOS Like '" + AssmPos + "'";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Bom_Main_PartTable " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }
        public static bool Update_AssmData_Revision_Remark(ref string[] queries, string PhaseId, int PhaseRev, string AssmPos, string theRemark)
        {
            bool isSuccess = false;

            try
            {
                Array.Resize(ref queries, queries.Length + 1);
                queries[queries.Length - 1] = @"UPDATE Bom_Main_AssemblyTable set ASSMREMARKS = '" + theRemark + "' " +
                                               "WHERE ASSMPHASEID like '" + PhaseId + "' AND ASSMREVNO = " + PhaseRev + " AND [ASSMPOS] = '" + AssmPos + "'";

                isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Insert_EmpInitial " + ex.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
                isSuccess = false;
            }

            return isSuccess;

        }


        public static bool IsDataExistIn_SHP_DB(string sql)
        {
            bool isSuccess = false;

            SqlServerDB newSql = new SqlServerDB();

            if (sql != "")
            {
                try
                {
                    DataTable myDatTable = DBReader.CollectedfromTable4(sql);

                    if (myDatTable.Rows.Count > 0)
                    {
                        isSuccess = true;
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: in isDataExistInCrp" + ex.Message);
                }
            }

            return isSuccess;
        }

        public static bool DELETE_SAMEREV_FROM_SHP_DB(ref string[] queries, string Phase_ID, int PhRevID)
        {
            bool isSuccess = false;

            try
            {
                //======================================================================================
                //DELETE FROM BUILDING INFO TABLE ================== RELEASE INFO ======================
                //======================================================================================

                string sqlQryRBP = "SELECT * FROM [Master_EngScheduler] WHERE ([taskid] = '" + Phase_ID + "' and [taskrevision] = " + PhRevID + ")";

                if (IsDataExistIn_SHP_DB(sqlQryRBP))
                {
                    sqlQryRBP = "DELETE FROM [Master_EngScheduler] WHERE ([taskid] = '" + Phase_ID + "' and [taskrevision] = " + PhRevID + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = sqlQryRBP;
                }


                //======================================================================================
                //ASSEMBLY  ============================================================================
                //======================================================================================

                string sqlQryAssm = "SELECT * FROM [Bom_Main_AssemblyTable] WHERE ([ASSMPHASEID] = '" + Phase_ID + "' and [ASSMREVNO] = " + PhRevID + ")";

                if (IsDataExistIn_SHP_DB(sqlQryAssm))
                {
                    sqlQryAssm = "DELETE FROM [Bom_Main_AssemblyTable] WHERE ([ASSMPHASEID] = '" + Phase_ID + "' and [ASSMREVNO] = " + PhRevID + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = sqlQryAssm;
                }

                //======================================================================================
                //   PART   ============================================================================
                //======================================================================================

                string sqlQryPart = "SELECT * FROM [Bom_Main_PartTable] WHERE ([PARTASSMPHASEID] = '" + Phase_ID + "' and [PARTREVNO] = " + PhRevID + ")";

                if (IsDataExistIn_SHP_DB(sqlQryPart))
                {
                    sqlQryPart = "DELETE FROM [Bom_Main_PartTable] WHERE ([PARTASSMPHASEID] = '" + Phase_ID + "' and [PARTREVNO] = " + PhRevID + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = sqlQryPart;
                }


                //======================================================================================
                //   BUYOUTS  ==========================================================================
                //======================================================================================

                string sqlQryBuyo = "SELECT * FROM [Bom_Main_BuyoutTable] WHERE ([BOPHASEID] = '" + Phase_ID + "' and [BOREVNO] = " + PhRevID + ")";

                if (IsDataExistIn_SHP_DB(sqlQryBuyo))
                {
                    sqlQryBuyo = "DELETE FROM [Bom_Main_BuyoutTable] WHERE ([BOPHASEID] = '" + Phase_ID + "' and [BOREVNO] = " + PhRevID + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = sqlQryBuyo;
                }

                //=====================================
                //TOUCHUPPAINT DELETING//==============
                //=====================================

                string sqlQryTouchUsage = "SELECT * FROM [Bom_Sub_TouchUpPaint] WHERE ([PHASEID] = '" + Phase_ID + "' and [PHASEREVISION] = " + PhRevID + ")";

                if (IsDataExistIn_SHP_DB(sqlQryTouchUsage))
                {
                    sqlQryTouchUsage = "DELETE FROM [Bom_Sub_TouchUpPaint] WHERE ([PHASEID] = '" + Phase_ID + "' and [PHASEREVISION] = " + PhRevID + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = sqlQryTouchUsage;
                }

                isSuccess = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: in Delete_SameRev_From_SHP_DB" + ex.Message);
                isSuccess = false;
            }

            return isSuccess;
        }

        public static void NewAssmTable(ref string[] queries, DataTable passOracleTable)
        {
            try
            {
                foreach (DataRow drowP in passOracleTable.Rows)
                {
                    if (drowP.RowState != DataRowState.Deleted)
                    {
                        object[] fVlas = drowP.ItemArray;

                        string qry = @"INSERT INTO XXRE_INT_EN_ASSEMBLY_TABLE
                                                    (
                                                    ASSMPHASEID,
                                                    ASSMPOS,
                                                    ASSMQTY,
                                                    ASSMNAME,
                                                    ASSMOVERALL,
                                                    ASSMPROFILE,
                                                    ASSMLENGTH,
                                                    ASSMAREA,
                                                    ASSMWEIGHT,
                                                    ASSMSTATUS,
                                                    ASSMREVNO,
                                                    ASSMDEPARTMENTALSTATUS,
                                                    ASSMREMARKS,
                                                    ASSMTOTWEIGHT,
                                                    ASSMTAG,
                                                    DOORTYPE,
                                                    DOORSIZE,
                                                    DOORSLIDINGTYPE,
                                                    DOORSLIDINGDIRECTION,
                                                    BLOCKWALL,
                                                    BLOCKWALLHT,
                                                    SHEETINGBY,
                                                    SHEETINGTYPE,
                                                    TRIMBY,
                                                    TRIMTYPE,
                                                    ASSMID,
                                                    FG_CATEGORY_ID,
                                                    ORACLE_ITEM_CODE,
                                                    IS_ACTIVE,
                                                    SINGLE_COMP
                                                    ) VALUES("
                                                         + ValidateNullvalue(fVlas[0].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[1].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[2].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[3].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[4].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[5].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[6].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[7].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[8].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[9].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[10].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[11].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[12].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[13].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[14].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[15].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[16].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[17].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[18].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[19].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[20].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[21].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[22].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[23].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[24].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[25].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[26].ToString(), false) + ","
                                                         + ValidateNullvalue(fVlas[27].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[28].ToString(), true) + ","
                                                         + ValidateNullvalue(fVlas[30].ToString(), true) + ")";    // fVlas[29] => 'ERROR CHECK COLUMN' NOT REQUIRED TO UPLOAD

                        Array.Resize(ref queries, queries.Length + 1);
                        queries[queries.Length - 1] = qry;

                    }
                }
            }
            catch (Exception EXP)
            {
                MessageBox.Show("Error: Insert to Assembly Table" + EXP.Message);
            }
        }
        public static void NewPartTable(ref string[] queries, DataTable passOracleTable)
        {
            try
            {
                foreach (DataRow drowP in passOracleTable.Rows)
                {
                    if (drowP.RowState != DataRowState.Deleted)
                    {
                        object[] fVlas = drowP.ItemArray;

                        Array.Resize(ref queries, queries.Length + 1);
                        queries[queries.Length - 1] = @"INSERT INTO XXRE_INT_EN_PART_TABLE
                                                    (
                                                    PARTASSMPHASEID,
                                                    PARTASSMPOS,
                                                    PARTPOS,
                                                    PARTQTY,
                                                    PARTNAME,
                                                    PARTPROFILE,
                                                    PARTLENGTH,
                                                    PARTMATERIAL,
                                                    PARTUNITAREA,
                                                    PARTUNITWEIGHT,
                                                    PARTTOTWEIGHT,
                                                    PARTSTATUS,
                                                    PARTREVNO,
                                                    PARTDEPARTMENTALSTATUS,
                                                    PARTREMARKS,
                                                    PARTTOTQTY,
                                                    SHTCODE,
                                                    DOORMATERIAL,
                                                    DOORFINISH,
                                                    DOORCOLOR,
                                                    PARTTAG,
                                                    PARTPRODUCTIONAREA,
                                                    PARTPRODUCTIONMACHINELINE,
                                                    PARTID,
                                                    ORACLE_ITEM_CODE,
                                                    PART_WIDTH,
                                                    PART_THICKNESS,
                                                    IS_ACTIVE,
                                                    RM_ITEM_CODE,
                                                    PARTSHAPE,

                                                    PARTMATERIALNAME,
                                                    PARTPROFILENAME,
                                                    PARTTHICKNESSNAME,
                                                    PARTFINISHNAME,
                                                    PARTTOPCOLOR,
                                                    PARTBOTCOLOR,
                                                    PARTSPECIALGRADE,
                                                    CORETHICKNESS,
                                                    COREDENSITY,
                                                    CORETYPE, 
                                                    ADDITIONALNOTES,
                                                    PREV_RM_ITEM_CODE
                                                    ) VALUES (" +
                                                         ValidateNullvalue(fVlas[0].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[1].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[2].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[3].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[4].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[5].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[6].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[7].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[8].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[9].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[10].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[11].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[12].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[13].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[14].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[15].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[16].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[17].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[18].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[19].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[20].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[21].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[22].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[23].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[24].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[25].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[26].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[27].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[28].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[29].ToString(), true) + "," +

                                                         ValidateNullvalue(fVlas[31].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[32].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[33].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[34].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[35].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[36].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[37].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[38].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[39].ToString(), false) + "," +
                                                         ValidateNullvalue(fVlas[40].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[41].ToString(), true) + "," +
                                                         ValidateNullvalue(fVlas[42].ToString(), true) + ")";

                    }
                }
            }
            catch (Exception EXP)
            {
                MessageBox.Show("ERROR:  Insert to Part Table" + EXP.Message);
            }
        }
        public static void NewBuytTable(ref string[] queries, DataTable passOracleTable)
        {
            try
            {
                foreach (DataRow drowP in passOracleTable.Rows)
                {
                    object[] fVlas = drowP.ItemArray;

                    string qry = @"INSERT INTO XXRE_INT_EN_BUYOUTS_TABLE
                                                    (
                                                    BOPHASEID,
                                                    ORACODE,
                                                    TEKCODE,
                                                    BODESCRIPTION,
                                                    BOQTY,
                                                    BOUNITWT,
                                                    BOTOTALWT,
                                                    BONOTICE,
                                                    BOTEKQTY,
                                                    BOADDITIONAL,
                                                    BOPERCENTAGE,
                                                    BOMINIMUM,
                                                    BOSTATUS,
                                                    BODEPARTMETALSTATUS,
                                                    BOREVNO,
                                                    BOREMARKS,
                                                    BOTAG,
                                                    BOUSAGE,
                                                    BOTYPE,
                                                    BOID,
                                                    BOASSMTAG,
                                                    BOASSMMOREINFO,
                                                    ORACLE_ITEM_CODE,
                                                    IS_ACTIVE,
                                                    BO_ITEM_CODE
                                                    ) VALUES(" +
                                                      ValidateNullvalue(fVlas[0].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[1].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[2].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[3].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[4].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[5].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[6].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[7].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[8].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[9].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[10].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[11].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[12].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[13].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[14].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[15].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[16].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[17].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[18].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[19].ToString(), false) + "," +
                                                      ValidateNullvalue(fVlas[20].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[21].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[22].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[23].ToString(), true) + "," +
                                                      ValidateNullvalue(fVlas[24].ToString(), true) + ")";

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = qry;
                }
            }
            catch (Exception EXP)
            {
                MessageBox.Show("ERROR:  Insert to Buyout Table" + EXP.Message);
            }
        }
        public static void NewTuPtTable(ref string[] queries, DataTable passOracleTable)
        {
            try
            {
                foreach (DataRow drowP in passOracleTable.Rows)
                {
                    object[] fVlas = drowP.ItemArray;

                    string addedOn = "TO_DATE('" + fVlas[6].ToString() + "','MM/DD/YYYY')"; // remove later.

                    Array.Resize(ref queries, queries.Length + 1);
                    queries[queries.Length - 1] = @"INSERT INTO XXRE_INT_EN_TOUCHUPPAINT
                                                    (
                                                    PHASEID,
                                                    PHASEREVISION,
                                                    TUCODE,
                                                    TUDESCRIPTION,
                                                    COLOR,
                                                    REMARKS,
                                                    ADDEDON,
                                                    TUQTY,
                                                    TUUNITWT,
                                                    TUTOTWT
                                                    ) VALUES(" +
                                                    " '" + fVlas[0] + "'," +
                                                    " '" + fVlas[1] + "'," +
                                                    " '" + fVlas[2] + "'," +
                                                    " '" + fVlas[3] + "'," +
                                                    " '" + fVlas[4] + "'," +
                                                    " '" + fVlas[5] + "'," +
                                                    " " + addedOn + "," +
                                                    " '" + fVlas[7] + "'," +
                                                    " '" + fVlas[8] + "'," +
                                                    " '" + fVlas[9] + "')";

                }
            }
            catch (Exception EXP)
            {
                MessageBox.Show("ERROR:  Insert to touchup paint Table" + EXP.Message);
            }
        }
        public static object ValidateNullvalue(object givenVal, bool isString)
        {
            if (givenVal.ToString() == "")
                return "NULL";
            else if (isString)
                return " '" + givenVal + "'";
            else
                return givenVal;
        }


    }
}
