using AppCode;
using ComponentFactory.Krypton.Toolkit;
using DBClasses;
using ICSharpCode.SharpZipLib.Zip;
using Microsoft.Web.WebView2.WinForms;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net.NetworkInformation;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices.WindowsRuntime;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;

namespace APM.AllForms
{
    public partial class NCRSys : MetroFramework.Forms.MetroForm
    {

     #region Fields_Constants_State

        WebView2 wbPDFViewer = new WebView2();

        DataTable ThePhasaeIDs = new DataTable();
        DataTable TheSelectedPhasaeIDs = new DataTable();

        int year2Digit = DateTime.Now.Year % 100;

        private string _currentPreviewFileFullPath = "";
        private string _currentPreviewFileName = "";

        string FileLocationPath = string.Empty;
        bool IsDataLoading = false;
        private Dictionary<string, List<int>> _checkedNcrMap = new Dictionary<string, List<int>>();

        public bool IsQc = false;
        public bool IsPPD = false;
        public bool IsEng = true;
        private int? _highlightNcrNo = null;

        private string _enquiryNo = "";
        private string _jobNo = "";
        private string _buildingNo = "";
        private Dictionary<string, string> _engOriginalSourcePathMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        private DataTable _dtEngUploadTypes;

        private const string BomAutoText = "This NCR Request required a BOM revision, Hence this will be released through AEM";
        private bool IsAddEditClicked = false;
        private string _currentEngTreeStatus = "";

        private bool _handlingCheck = false;
        private string _highlightPhaseId = "";
        private string _highlightPhaseRev = "";

        #endregion

    #region Constructor_Initialization

        public NCRSys(Size NewSize, string TheDBInstance)
        {
            this.Size = NewSize;

            InitializeComponent();
            kryptonGroupBox10.Visible = false;
            kryptonGroupBox10.Enabled = false;

            // LoadNCROptions(); 
            treeNCR.Visible = false;
            //sithara 18/12/2025
            dgvPhaseData.CellContentClick += dgvPhaseData_CellContentClick;

            dgvPhaseData.SelectionChanged += dgvPhaseData_SelectionChanged;

            dgvEngList.SelectionChanged += dgvEngList_SelectionChanged;

            dgvPhaseData.CellPainting += dgvPhaseData_CellPainting;
            dgvPhaseData.DataBindingComplete += dgvPhaseData_DataBindingComplete;

            treeNCR.BeforeExpand += treeNCR_BeforeExpand;
            treeNCR.AfterCheck += treeNCR_AfterCheck;
            Cart.TheDBInstance = TheDBInstance;
            DBClasses.SqlServerDB.setInstance(Cart.TheDBInstance);

        }
        private void LoadNCROptions()
        {
            IsDataLoading = true;

            cbNCROptions.Items.Clear();

            if (IsQc || IsPPD) { cbNCROptions.Items.Add("Engg Return"); cbNCROptions.Items.Add("Sent to Engg"); }
            else cbNCROptions.Items.Add("Pending");
            cbNCROptions.Items.Add("Completed");

            cbNCROptions.SelectedIndex = 0;

            IsDataLoading = false;
        }

        #endregion

    #region Form_Load_Startup
        private void MaterialList_Load(object sender, EventArgs e)
        {
           
            if (IsEng)
            {
                rbNCR.Checked = true;
                rbPhaseID.Checked = false;
                rbPhaseID.Enabled = false;
                cbNCROptions.Visible = true;
                rbPhaseID.Visible = false;
                cbNCROptions.SelectedIndex = 0;
                LoadNCROptions();
                ApplyNcrFilter();

            }
            else
            {
                rbPhaseID.Checked = true;
                LoadAllData("");
            }

            statusLabel.Text = "Ready";

            ApplyRolePermissions();

            if (IsEng)
                LoadEngUploadTypesDropdown();
        }

        #endregion

        bool RepOk = false;

    #region Role_Permissions_And_ModeSwitch
        private void ApplyRolePermissions()
        {
            bool canHandleNcrFiles = (IsQc || IsPPD);
            btnNcrAttach.Enabled = canHandleNcrFiles;

            bool canHandleEngFiles = IsEng;
            btnEngAttach.Enabled = canHandleEngFiles;

            if (lbleMailNote != null)
            {
                lbleMailNote.Enabled = (IsQc || IsPPD);
            }
            if (lbelEngMailBox != null)
            {
                lbelEngMailBox.Enabled = IsEng;
            }
            bool showRequestedBy = IsEng;

            if (label6 != null)
                label6.Visible = showRequestedBy;

            if (lbelDept != null)
            {
                lbelDept.Visible = showRequestedBy;


                if (!showRequestedBy)
                    lbelDept.Text = string.Empty;
            }
            if (chkbom != null)
            {
                chkbom.Visible = IsEng;
                chkbom.Enabled = IsEng;
            }

            if (chkIgn != null)
            {
                chkIgn.Visible = IsEng;
                chkIgn.Enabled = IsEng;
            }
            if (cbUploadTypes != null)
            {
                cbUploadTypes.Visible = IsEng;
                UpdateEngUploadTypeControl();
            }

            if (treeNCR != null)
                treeNCR.Visible = IsEng && treeNCR.Nodes.Count > 0;
        }


        private void rbNCR_CheckedChanged(object sender, EventArgs e)
        {
            if (rbNCR.Checked)
                Func_rbCheckChanged();
        }

        private void rbPhaseID_CheckedChanged(object sender, EventArgs e)
        {
            if (rbPhaseID.Checked)
                Func_rbCheckChanged();
        }
        private void Func_rbCheckChanged()
        {
            _highlightPhaseId = "";
            _highlightPhaseRev = "";
            _highlightNcrNo = null;
            dgvPhaseData.Invalidate();

            cbNCROptions.Visible = !rbPhaseID.Checked;

            btnClose.Text = rbPhaseID.Checked ? "Save" : "Close";
            IsAddEditClicked = false;
            panel1.Enabled = true;
            btnAdd.Enabled = rbPhaseID.Checked; 
            btnClose.Enabled = false;
            btnSend.Enabled = false;

            if (btnDelete != null)
            {
                btnDelete.Enabled = false;
                btnDelete.Visible = false;
            }

            kgb1.Enabled = false;
            kgb2.Enabled = false;
            kgb3.Enabled = false;
            kgb4.Enabled = false;

            lblNcrNo.Text = "????";
            lbleMailNote.Text = "";
            if (lbelEngMailBox != null) lbelEngMailBox.Text = "";
            dgvFASnewList.Rows.Clear();
            dgvEngList.Rows.Clear();

            if (rbPhaseID.Checked)
            {
                kgbListTaskList.Text = "Phase IDs";

                string txt = tbSearchBox.Text.Trim();

                if (txt.Length >= 3)
                    LoadAllData(txt);
                else
                    LoadAllData("");

                if (txt.Length > 0 && txt.Length < 3)
                {
                    IsDataLoading = true;
                    DataView dv = new DataView(ThePhasaeIDs);
                    dv.RowFilter = "TASKID Like '%" + txt + "%'";
                    dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                    dgvPhaseData.DataSource = dv.ToTable();
                    IsDataLoading = false;
                }

                if (btnDelete != null)
                {
                    btnDelete.Visible = (IsQc || IsPPD);
                    btnDelete.Enabled = false;
                }
            }
            else
            {
                LoadNCROptions();
                ApplyNcrFilter();
            }

            statusLabel.Text = "Ready";

            if (lbleMailNote != null)
            {
                lbleMailNote.Enabled = false;
                var tb = lbleMailNote as TextBoxBase;
                if (tb != null) tb.ReadOnly = true;
            }

            if (lbelEngMailBox != null)
            {
                lbelEngMailBox.Enabled = false;
                var tb = lbelEngMailBox as TextBoxBase;
                if (tb != null) tb.ReadOnly = true;
            }

        }
        private void cbNCROptions_SelectedIndexChanged(object sender, EventArgs e)
        {

            string selected = cbNCROptions.SelectedItem?.ToString() ?.Trim();

            if (string.IsNullOrEmpty(selected))
                return;

            if (selected.ToUpper() == "PENDING" || selected.ToUpper() == "SENT TO ENGG")
            {
                kgbListTaskList.Text = selected + " - NCR list";
                btnClose.Text = "Save";
            }
            else if (selected.ToUpper() == "COMPLETED")
            {
                kgbListTaskList.Text = selected + " - NCR list";
                btnClose.Text = "Close";
            }

            if ((IsQc || IsPPD) == true && selected.ToUpper() == "ENGG RETURN")
            {
                kgbListTaskList.Text = selected + " - NCR list";
            }


            if (IsDataLoading) return;

            ApplyNcrFilter();
           
        }

        private void UpdateEngUploadTypeControl()
        {
            if (cbUploadTypes == null)
                return;

            bool hasTypes = (_dtEngUploadTypes != null && _dtEngUploadTypes.Rows.Count > 0);

            string currentDeptStatus = "";

            if (dgvPhaseData != null &&
                dgvPhaseData.CurrentRow != null &&
                dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
            {
                currentDeptStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value)?.Trim().ToUpperInvariant();
            }

            bool isEngCompleted = currentDeptStatus == "QEC" || currentDeptStatus == "PEC";

            bool showEngPanel = IsEng && IsAddEditClicked && !isEngCompleted;

            if (IsEng)
                tableLayoutPanel1.RowStyles[1].Height = 50;
            else
                tableLayoutPanel1.RowStyles[1].Height = 0;


            kryptonGroupBox10.Enabled = showEngPanel;
            kryptonGroupBox10.Visible = IsEng;

            cbUploadTypes.Visible = showEngPanel;
            cbUploadTypes.Enabled = showEngPanel && hasTypes;

            if (cbFileType != null)
            {
                cbFileType.Visible = showEngPanel;
                cbFileType.Enabled = false;
            }
        }
        private void UpdateSendButtonForPPN()
        {
            string currentStatus = "";

            if (dgvPhaseData.CurrentRow != null &&
                dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
            {
                currentStatus = Convert.ToString(
                    dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
            }

            currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

            if (IsQc)
                btnSend.Enabled = (currentStatus == "QPN");
            else if (IsPPD)
                btnSend.Enabled = (currentStatus == "PPN");
            else
                btnSend.Enabled = false;
        }
        private void tbSearchBox_TextChanged(object sender, EventArgs e)
        {
            if (!rbPhaseID.Checked)
            {
                ApplyNcrFilter();
                return;
            }
            if (tbSearchBox.Text.Length >= 3)
                LoadAllData(tbSearchBox.Text);
            else if (tbSearchBox.Text == "")
            {
                LoadAllData("");
            }
            else
            {
                IsDataLoading = true;
                DataView dv = new DataView(ThePhasaeIDs);
                dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                dgvPhaseData.DataSource = dv.ToTable();
                IsDataLoading = false;
            }

        }
        #endregion

    #region PhaseGrid_Events_And_Loading
        private void LoadAllData(string FilterText)
        {
            ThePhasaeIDs = DBClasses.DBReader.GetAllEngReleasedPhaseData_NCR(FilterText);

            IsDataLoading = true;

            if (tbSearchBox.Text.Trim() != "")
            {
                if (ThePhasaeIDs.Rows.Count > 0)
                {
                    DataView dv = new DataView(ThePhasaeIDs);
                    dv.RowFilter = "TASKID Like '%" + tbSearchBox.Text.Trim() + "%'";
                    dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                    dgvPhaseData.DataSource = dv.ToTable();
                }
                else
                {
                    dgvPhaseData.DataSource = null;
                }
            }
            else
            {
                DataView dv = new DataView(ThePhasaeIDs);
                dv.Sort = "JOBIDKEY DESC, PHASEIDKEY ASC, TASKREVISION DESC";
                dgvPhaseData.DataSource = dv.ToTable();
            }

            IsDataLoading = false;


            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                if (col.Name.ToUpper() == "TASKID" || col.Name.ToUpper() == "TASKREVISION" || col.Name.ToUpper() == "FINANCESTATUS")
                {
                    if (col.Name.ToUpper() == "TASKREVISION")
                    {
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.HeaderText = "Rev";
                        col.Width = 25;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    }
                    else if (col.Name.ToUpper() == "FINANCESTATUS")
                    {
                        col.HeaderText = "AJM sts";
                        col.DefaultCellStyle.BackColor = Color.White;
                        col.Width = 60;
                        col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    }
                    else
                    {
                        col.HeaderText = "Phase ID";
                        //col.DefaultCellStyle.BackColor = Color.Ivory;
                        col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    }
                    continue;
                }
                else
                {
                    col.Visible = false;
                }
            }

        }
        private void ApplyNcrFilter()
        {
            if (IsDataLoading) return;

            string filterText = tbSearchBox.Text.Trim();

            string[] statusCodes;

            string selected = cbNCROptions.SelectedItem?.ToString()
                                                    ?.Trim();

            if (selected.ToUpper() == "ENGG RETURN" && !(IsQc || IsPPD))
            {
                return;
            }

            if (selected.ToUpper() == "PENDING" || selected.ToUpper() == "SENT TO ENGG")
            {
                kgbListTaskList.Text = selected + " - NCR list";

                if (IsQc)
                    statusCodes = new[] { "QRQ" };
                else if (IsPPD)
                    statusCodes = new[] { "PRQ" };
                else if (IsEng)
                    statusCodes = new[] { "QRQ", "PRQ" };
                else
                    statusCodes = new[] { "QPN" };
            }
            else if (selected.ToUpper() == "ENGG RETURN")
            {
                kgbListTaskList.Text = selected + " - NCR list";

                if (IsQc)
                    statusCodes = new[] { "QEC" };
                else if (IsPPD)
                    statusCodes = new[] { "PEC" };
                else
                    statusCodes = new string[] { };
            }
            else
            {
                kgbListTaskList.Text = selected + " - NCR list";

                if (IsQc)
                    statusCodes = new[] { "QPC" };
                else if (IsPPD)
                    statusCodes = new[] { "PPC" };
                else if (IsEng)
                    statusCodes = new[] { "QEC", "PEC", "QPC", "PPC" };
                else
                    statusCodes = new[] { "QPC" };
            }


            DataTable result = null;

            foreach (string sts in statusCodes)
            {
                DataTable tmp = DBClasses.DBReader.GetNCRListByStatus(sts, filterText);

                if (tmp == null)
                    continue;

                if (result == null)
                    result = tmp.Clone();

                result.Merge(tmp);

                //foreach (DataRow r in tmp.Rows)
                //{
                //    result.ImportRow(r);
                //}
            }

            if (result == null)
                result = new DataTable();

            if ((IsEng || IsPPD || IsQc) &&
                (cbNCROptions.SelectedIndex == 0 || cbNCROptions.SelectedIndex == 1 || cbNCROptions.SelectedIndex == 2))
            {
                DataView dv = new DataView(result);
                dv.Sort = "NCRYEAR, NCRNO DESC";

                if (string.IsNullOrEmpty(filterText))
                {
                    DataTable top200 = result.Clone();
                    int count = 0;

                    foreach (DataRowView drv in dv)
                    {
                        top200.ImportRow(drv.Row);
                        count++;
                        if (count >= 200)
                            break;
                    }

                    result = top200;
                }
                else
                {
                    result = dv.ToTable();
                }
            }

            if (!result.Columns.Contains("HASENGFILES"))
            {
                result.Columns.Add("HASENGFILES", typeof(bool));
            }

            foreach (DataRow r in result.Rows)
            {
                int ncrNo = int.Parse(r["NCRNO"].ToString());
                int ncrYear = int.Parse(r["NCRYear"].ToString());

                bool hasEngFiles = false;

                DataTable engFas = DBClasses.DBReader.CheckNCRENGFASData(ncrNo, ncrYear);

                if (engFas != null && engFas.Rows.Count > 0)
                    hasEngFiles = true;


                r["HASENGFILES"] = hasEngFiles;
            }

            ThePhasaeIDs = result;

            IsDataLoading = true;
            dgvPhaseData.DataSource = ThePhasaeIDs;
            IsDataLoading = false;

            foreach (DataGridViewColumn col in dgvPhaseData.Columns)
            {
                col.Visible = false;
            }

            if (dgvPhaseData.Columns.Contains("NCRNO"))
            {
                var c = dgvPhaseData.Columns["NCRNO"];
                c.Visible = true;
                c.HeaderText = "NCR No";
                c.Width = 60;
                c.DisplayIndex = 0;
            }

            if (dgvPhaseData.Columns.Contains("PHASEID"))
            {
                var c = dgvPhaseData.Columns["PHASEID"];
                c.Visible = true;
                c.HeaderText = "Phase ID";
                c.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                c.DisplayIndex = 1;
            }

            if (dgvPhaseData.Columns.Contains("PHASEREV"))
            {
                var c = dgvPhaseData.Columns["PHASEREV"];
                c.Visible = true;
                c.HeaderText = "Rev";
                c.Width = 40;
                c.DisplayIndex = 2;
            }

            if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
            {
                var c = dgvPhaseData.Columns["DEPARTMENT_STATUS"];
                c.Visible = true;
                c.HeaderText = "Status";
                c.Width = 50;
                c.DisplayIndex = 3;
            }

            if (IsQc || IsPPD)
            {
                if (!dgvPhaseData.Columns.Contains("ENG_DOWNLOAD"))
                {
                    var imgCol = new DataGridViewImageColumn();
                    imgCol.Name = "ENG_DOWNLOAD";
                    imgCol.HeaderText = "";
                    imgCol.Width = 30;
                    imgCol.ImageLayout = DataGridViewImageCellLayout.Zoom;
                    imgCol.ToolTipText = "Download Engineering files";
                    imgCol.DefaultCellStyle.NullValue = null;
                    imgCol.DefaultCellStyle.BackColor = Color.White;
                    dgvPhaseData.Columns.Add(imgCol);
                }

                var engDownloadCol = (DataGridViewImageColumn)dgvPhaseData.Columns["ENG_DOWNLOAD"];
                engDownloadCol.Visible = true;
                engDownloadCol.DisplayIndex = 4;

                foreach (DataGridViewRow row in dgvPhaseData.Rows)
                {
                    if (row.IsNewRow)
                        continue;

                    bool hasEngFiles = false;
                    bool IsEngRejected = false;
                    bool IsBOMRev = false;


                    object val = row.Cells["HASENGFILES"].Value;
                    object val1 = row.Cells["ISREJECTED"].Value;
                    object val2 = row.Cells["ISBOMREVISION"].Value;

                    if (val != null && val != DBNull.Value)
                        hasEngFiles = Convert.ToBoolean(val);

                    if (val1 != null && val1 != DBNull.Value)
                        IsEngRejected = Convert.ToBoolean(val1);

                    if (val2 != null && val2 != DBNull.Value)
                        IsBOMRev = Convert.ToBoolean(val2);


                    string deptSts = "";
                    if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS") && row.Cells["DEPARTMENT_STATUS"].Value != null)
                        deptSts = Convert.ToString(row.Cells["DEPARTMENT_STATUS"].Value).Trim().ToUpperInvariant();

                    bool showIcon = hasEngFiles && (deptSts == "QEC" || deptSts == "PEC" || deptSts == "QPC" || deptSts == "PPC");

                    if (showIcon)
                        row.Cells["ENG_DOWNLOAD"].Value = showIcon
                            ? Properties.Resources.attachm
                            : null;

                    else if (IsEngRejected)
                        row.Cells["ENG_DOWNLOAD"].Value = IsEngRejected
                        ? Properties.Resources.Warning
                        : null;

                    else if (IsBOMRev)
                        row.Cells["ENG_DOWNLOAD"].Value = IsBOMRev
                        ? Properties.Resources.BR
                        : null;
                }
            }

            this.BeginInvoke((Action)(() =>
            {
                string opt = (cbNCROptions.SelectedItem?.ToString() ?? "").Trim().ToUpperInvariant();

                bool isNcrMode = rbNCR.Checked;
                bool isPhaseMode = rbPhaseID.Checked;

                if (dgvPhaseData.Rows.Count > 0)
                {
                    dgvPhaseData.ClearSelection();

                    int firstVisibleCol = 0;
                    foreach (DataGridViewColumn c in dgvPhaseData.Columns)
                    {
                        if (c.Visible)
                        {
                            firstVisibleCol = c.Index;
                            break;
                        }
                    }

                    dgvPhaseData.CurrentCell = dgvPhaseData.Rows[0].Cells[firstVisibleCol];
                    dgvPhaseData.Rows[0].Selected = true;
                    if (isPhaseMode)
                        btnAdd.Enabled = true;
                    else if (isNcrMode)
                        btnAdd.Enabled = (IsEng && opt == "PENDING");
                    else
                        btnAdd.Enabled = false;
                }
                else
                {
                    btnAdd.Enabled = false;
                    btnSend.Enabled = false;
                }
            }));

        }
        private void SrchBtn_Click(object sender, EventArgs e)
        {
            if (rbPhaseID.Checked)
                LoadAllData(tbSearchBox.Text);
            else
                ApplyNcrFilter();
        }
        private void tbSearchBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                if (rbPhaseID.Checked)
                    LoadAllData(tbSearchBox.Text);
                else
                    ApplyNcrFilter();

                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void dgvPhaseData_SelectionChanged(object sender, EventArgs e)
        {
            UpdateSendButtonForPPN();
            FileLocationPath = string.Empty;
            statusfolderloc.Visible = false;
            // Reset status message
            statusLabel.Text = string.Empty;

            ClearPreviewWindow();
        }

        #endregion
        private void dgvPhaseData_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                DataGridView.HitTestInfo info = dgvPhaseData.HitTest(e.X, e.Y);

                if (info.RowIndex >= 0)
                {
                    dgvPhaseData.ClearSelection();

                    DataGridViewRow row = dgvPhaseData.Rows[info.RowIndex];
                    row.Selected = true;

                    int colIndex = info.ColumnIndex;

                    if (colIndex < 0 || colIndex >= dgvPhaseData.Columns.Count || !dgvPhaseData.Columns[colIndex].Visible)
                    {
                        colIndex = dgvPhaseData.Columns.GetFirstColumn(DataGridViewElementStates.Visible).Index;
                    }

                    if (colIndex >= 0 && colIndex < row.Cells.Count)
                    {
                        dgvPhaseData.CurrentCell = row.Cells[colIndex];
                    }

                    string currentStatus = "";
                    if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                    {
                        currentStatus = Convert.ToString(row.Cells["DEPARTMENT_STATUS"].Value);
                    }

                    bool canCompleteFromContextMenu =(IsQc && currentStatus == "QEC") || (IsPPD && currentStatus == "PEC");

                    dgvPhaseData.ContextMenuStrip = canCompleteFromContextMenu ? cmsNcrComplete : null;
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
        }

    #region AddEdit_Mode
        private void btnAdd_Click(object sender, EventArgs e)
        {
            IsAddEditClicked = false;

            if (string.IsNullOrWhiteSpace(lblNcrYear.Text) || lblNcrYear.Text.Trim() == "??")
            {
                lblNcrYear.Text = year2Digit.ToString();
            }
            UpdateEngUploadTypeControl();

            _highlightNcrNo = null;

            if (dgvPhaseData.CurrentRow != null)
            {
                if (dgvPhaseData.Columns.Contains("NCRNO"))
                {
                    int n;
                    if (int.TryParse(Convert.ToString(dgvPhaseData.CurrentRow.Cells["NCRNO"].Value), out n))
                        _highlightNcrNo = n;
                }

                if (dgvPhaseData.Columns.Contains("TASKID"))
                    _highlightPhaseId = Convert.ToString(dgvPhaseData.CurrentRow.Cells["TASKID"].Value);
                else if (dgvPhaseData.Columns.Contains("PHASEID"))
                    _highlightPhaseId = Convert.ToString(dgvPhaseData.CurrentRow.Cells["PHASEID"].Value);

                if (dgvPhaseData.Columns.Contains("TASKREVISION"))
                    _highlightPhaseRev = Convert.ToString(dgvPhaseData.CurrentRow.Cells["TASKREVISION"].Value);
                else if (dgvPhaseData.Columns.Contains("PHASEREV"))
                    _highlightPhaseRev = Convert.ToString(dgvPhaseData.CurrentRow.Cells["PHASEREV"].Value);
            }
            else
            {
                _highlightPhaseId = (lblPhaseId.Text ?? "").Trim();
                _highlightPhaseRev = (lblPhRev.Text ?? "").Trim();
            }

            panel1.Enabled = false;
            btnAdd.Enabled = false;
            btnClose.Enabled = true;
            IsAddEditClicked = true;
            UpdateEngUploadTypeControl();

            kgb1.Enabled = true;
            kgb2.Enabled = true;
            kgb3.Enabled = true;
            kgb4.Enabled = true;

            IsAddEditClicked = true;
            this.BeginInvoke((Action)(() => dgvPhaseData.Invalidate()));

            string currentStatus = "";
            if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);

            currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

            bool isLockedStatus =
                currentStatus == "QRQ" || currentStatus == "PRQ" ||
                currentStatus == "QEC" || currentStatus == "PEC" ||
                currentStatus == "QPC" || currentStatus == "PPC";

            if (IsQc || IsPPD)
            {
                bool canEdit = !isLockedStatus;

                if (lbleMailNote != null)
                {
                    lbleMailNote.Enabled = canEdit;
                    var tb = lbleMailNote as TextBoxBase;
                    if (tb != null) tb.ReadOnly = !canEdit;
                }

                if (btnNcrAttach != null)
                    btnNcrAttach.Enabled = canEdit;
            }

            if (IsEng)
            {
                bool engLocked =
                    currentStatus == "QEC" || currentStatus == "PEC" ||
                    currentStatus == "QPC" || currentStatus == "PPC";

                bool canEditEng = !engLocked;

                if (lbelEngMailBox != null)
                {
                    lbelEngMailBox.Enabled = canEditEng;
                    var tb = lbelEngMailBox as TextBoxBase;
                    if (tb != null) tb.ReadOnly = !canEditEng;
                }

                if (btnEngAttach != null)
                    btnEngAttach.Enabled = canEditEng && !(chkIgn?.Checked ?? false);

                UpdateEngUploadTypeControl();

                if (chkbom != null)
                    chkbom.Enabled = canEditEng;

                if (chkIgn != null)
                    chkIgn.Enabled = canEditEng;

            }

            if (btnDelete != null)
            {
                if (IsQc || IsPPD)
                {
                    bool hasRealNcr = int.TryParse((lblNcrNo.Text ?? "").Trim(), out _);
                    btnDelete.Visible = !isLockedStatus && hasRealNcr;
                    btnDelete.Enabled = !isLockedStatus && hasRealNcr;
                }
                else
                {
                    btnDelete.Visible = false;
                    btnDelete.Enabled = false;
                }
            }

            btnSend.Enabled = true;

            if (IsEng && (currentStatus == "QEC" || currentStatus == "PEC" || currentStatus == "QPC" || currentStatus == "PPC"))
                btnSend.Enabled = false;

            if (!IsEng && (currentStatus == "QRQ" || currentStatus == "PRQ" || currentStatus == "QEC" || currentStatus == "PEC" || currentStatus == "QPC" || currentStatus == "PPC"))
                btnSend.Enabled = false;

            if (IsQc || IsPPD)
            {
                if (isLockedStatus && (currentStatus == "QPC" || currentStatus == "PPC"))
                {
                    btnSend.Enabled = false;
                    btnClose.Enabled = false;

                    if (btnNcrAttach != null)
                        btnNcrAttach.Enabled = false;

                    if (lbleMailNote != null)
                    {
                        lbleMailNote.Enabled = false;
                        var tb = lbleMailNote as TextBoxBase;
                        if (tb != null) tb.ReadOnly = true;
                    }

                    statusLabel.Text = "This NCR is already completed (" + currentStatus + "); further changes are not allowed.";
                    IsAddEditClicked = false;
                    UpdateEngUploadTypeControl();
                    return;
                }
            }

            if (IsEng)
            {
                if (!int.TryParse((lblNcrNo.Text ?? "").Trim(), out _))
                {
                    MessageBox.Show("No NCR number is linked with this phase. Please ask QC/PPD to create the NCR before attaching Engineering files.", "NCR not found", MessageBoxButtons.OK, MessageBoxIcon.Warning);


                    panel1.Enabled = true;
                    btnAdd.Enabled = true;
                    btnClose.Enabled = false;

                    kgb1.Enabled = false;
                    kgb2.Enabled = false;
                    kgb3.Enabled = false;
                    kgb4.Enabled = false;

                    btnSend.Enabled = false;

                    IsAddEditClicked = false;
                    _highlightPhaseId = "";
                    _highlightPhaseRev = "";
                    _highlightNcrNo = null;
                    dgvPhaseData.Invalidate();

                    UpdateEngUploadTypeControl();
                    return;
                }

                if (lbelEngMailBox != null && lbelEngMailBox.Enabled)
                    lbelEngMailBox.Focus();

                return;
            }

            if ((IsQc || IsPPD) && rbPhaseID.Checked)
            {
                if (int.TryParse((lblNcrNo.Text ?? "").Trim(), out _))
                {
                    if (lbleMailNote != null && lbleMailNote.Enabled)
                        lbleMailNote.Focus();
                    return;
                }

                int foundNcrNo = 0;
                int foundNcrYr = 0;

                string foundNote = "";

                string[] tryStatuses = IsQc ? new[] { "QPN" } : new[] { "PPN" };

                foreach (string sts in tryStatuses)
                {
                    int tmpNo = 0;
                    int tmpYr = 0;

                    string tmpNote = "";

                    if (DBClasses.DBReader.CheckNCRData(lblPhaseId.Text, lblPhRev.Text, sts, ref tmpNo, ref tmpYr, ref tmpNote))
                    {
                        foundNcrNo = tmpNo;
                        foundNcrYr = tmpYr;
                        foundNote = tmpNote;
                        break;
                    }
                }

                if (foundNcrNo > 0)
                {
                    lblNcrNo.Text = foundNcrNo.ToString();
                    lblNcrYear.Text = foundNcrYr.ToString();

                    lbleMailNote.Text = foundNote;

                    if (lbleMailNote != null && lbleMailNote.Enabled)
                        lbleMailNote.Focus();

                    return;
                }

                string sqlStatement = "";
                string requestedDept = IsQc ? "QC" : "PPD";

                if (DBClasses.DBInsert.Insert_NCRPhaseData(ref sqlStatement, lblPhaseId.Text, lblPhRev.Text, requestedDept))
                {
                    int newNcrNo = DBClasses.SqlServerDB.ExecuteScalarQuery1(sqlStatement);
                    lblNcrNo.Text = newNcrNo.ToString();
                }

                if (lbleMailNote != null && lbleMailNote.Enabled)
                    lbleMailNote.Focus();

                return;
            }

            if (int.TryParse((lblNcrNo.Text ?? "").Trim(), out _))
            {
                if (lbleMailNote != null && lbleMailNote.Enabled)
                    lbleMailNote.Focus();
                return;
            }

            string deptStatus = IsQc ? "QPN" : (IsPPD ? "PPN" : "");
            string theNote = "";
            int theNcrNo = 0;
            int theNcrYr = 0;


            if (DBClasses.DBReader.CheckNCRData(lblPhaseId.Text, lblPhRev.Text, deptStatus, ref theNcrNo, ref theNcrYr, ref theNote))
            {
                lblNcrNo.Text = theNcrNo.ToString();
                lblNcrYear.Text = theNcrYr.ToString();
                lbleMailNote.Text = theNote;
            }
            else
            {
                string sqlStatement = "";
                string requestedDept = IsQc ? "QC" : "PPD";

                if (DBClasses.DBInsert.Insert_NCRPhaseData(ref sqlStatement, lblPhaseId.Text, lblPhRev.Text, requestedDept))
                {
                    theNcrNo = DBClasses.SqlServerDB.ExecuteScalarQuery1(sqlStatement);
                    lblNcrNo.Text = theNcrNo.ToString();
                    lblNcrYear.Text = theNcrYr.ToString();
                }
            }

            if (lbleMailNote != null && lbleMailNote.Enabled)
                lbleMailNote.Focus();
        }
        private void ResetNcrEditScreen()
        {
            IsDataLoading = true;

            ClearPreviewWindow();
            _highlightPhaseId = "";
            _highlightPhaseRev = "";
            _highlightNcrNo = null;
            dgvPhaseData.Invalidate();

            panel1.Enabled = true;
            btnAdd.Enabled = true;

            if (btnDelete != null)
            {
                btnDelete.Enabled = false;
                btnDelete.Visible = false;
            }

            btnClose.Enabled = false;
            btnSend.Enabled = false;

            kgb1.Enabled = false;
            kgb2.Enabled = false;
            kgb3.Enabled = false;
            kgb4.Enabled = false;


            lblNcrNo.Text = "????";
            lbleMailNote.Text = "";
            if (lbelEngMailBox != null)
                lbelEngMailBox.Text = "";

            dgvFASnewList.Rows.Clear();
            dgvEngList.Rows.Clear();

            lblEmailSub.Text = "";
            lblPhaseId.Text = "";
            lblPhRev.Text = "";

            IsDataLoading = false;

            if (rbPhaseID.Checked)
                LoadAllData(tbSearchBox.Text);
            else
                ApplyNcrFilter();

            statusLabel.Text = "Ready";

            chkbom.Checked = false;

            if (treeNCR != null)
            {
                treeNCR.Nodes.Clear();
                treeNCR.Visible = false;
            }
            _currentEngTreeStatus = "";
            _checkedNcrMap.Clear();

            IsAddEditClicked = false;
            btnDelete.Enabled = false;
            btnDelete.Visible = false;

            if (IsEng)
            {
                if (cbUploadTypes != null)
                    cbUploadTypes.SelectedIndex = 0;

                if (cbFileType != null)
                {
                    cbFileType.DataSource = null;
                    cbFileType.Text = string.Empty;
                }
            }
        }

        #endregion

    #region Attachments_QC_PPD
        private void kryptonButton1_Click_1(object sender, EventArgs e)
        {
            try
            {
                BrowseMultipleFiles_NCR();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Please select a correct Upload Type " + ex.Message, "Browse Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void BrowseMultipleFiles_NCR()
        {
            ofd_Browse.Filter = "Drawing Files (*.DWG;*.PDF)|*.DWG;*.PDF;";
            ofd_Browse.InitialDirectory = Properties.Settings.Default.FolderPath;
            ofd_Browse.Multiselect = true;

            DialogResult dr = this.ofd_Browse.ShowDialog();
            string theFolderPath = "";

            if (dr == System.Windows.Forms.DialogResult.OK)
            {
                string currentNcrNo = (lblNcrNo.Text ?? "").Trim();
                string currentNcrYear = (lblNcrYear.Text ?? "").Trim();

                string ncrFolderName = currentNcrYear + "-" + currentNcrNo;
                string serverNcrFolder = System.IO.Path.Combine(Cart.TheNCRUploadPath, ncrFolderName);

                if (!System.IO.Directory.Exists(serverNcrFolder))
                    System.IO.Directory.CreateDirectory(serverNcrFolder);

                foreach (string file in ofd_Browse.FileNames)
                {
                    System.IO.FileInfo Fi = new System.IO.FileInfo(file);
                    string fileName = Fi.Name;
                    theFolderPath = Fi.Directory.FullName;

                    bool alreadyExists = false;
                    foreach (DataGridViewRow r in dgvFASnewList.Rows)
                    {
                        if (r.IsNewRow) continue;

                        string existingNcrNo = Convert.ToString(r.Cells["NCRNo"].Value);
                        string existingNcrYr = Convert.ToString(r.Cells["NCRYear"].Value);
                        string existingName = Convert.ToString(r.Cells["FileName"].Value);
                        string existingPath = Convert.ToString(r.Cells["NcrFilePath"].Value);
                        string existingTrPath = Convert.ToString(r.Cells["TransFilePath"].Value);

                        if (string.Equals(existingNcrNo, currentNcrNo, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(existingNcrYr, currentNcrYear, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(existingName, fileName, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(existingPath, theFolderPath, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(existingTrPath, serverNcrFolder, StringComparison.OrdinalIgnoreCase))
                        {
                            alreadyExists = true;
                            break;
                        }
                    }

                    if (alreadyExists)
                        continue;

                    int i = dgvFASnewList.Rows.Count;
                    dgvFASnewList.Rows.Add();

                    dgvFASnewList.Rows[i].Cells["NCRNo"].Value = currentNcrNo;
                    dgvFASnewList.Rows[i].Cells["NCRYear"].Value = currentNcrYear;
                    dgvFASnewList.Rows[i].Cells["FileName"].Value = fileName;
                    dgvFASnewList.Rows[i].Cells["NcrFilePath"].Value = theFolderPath;
                    dgvFASnewList.Rows[i].Cells["TransFilePath"].Value = serverNcrFolder;

                    dgvFASnewList.Sort(dgvFASnewList.Columns["FileName"],
                                       System.ComponentModel.ListSortDirection.Ascending);

                    try
                    {
                        string sourcePath = System.IO.Path.Combine(theFolderPath, fileName);
                        string destinPath = System.IO.Path.Combine(serverNcrFolder, fileName);

                        System.IO.File.Copy(sourcePath, destinPath, true);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Please select a correct Upload Type " + ex.Message,
                                        "File Coping Error",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Error);
                    }
                }

                dgvFASnewList.ClearSelection();
            }

            Properties.Settings.Default.FolderPath = theFolderPath;
            Properties.Settings.Default.Save();
        }
        private void dgvFASnewList_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Delete)
            {
                if (!(IsQc || IsPPD))
                {
                    MessageBox.Show("You are not allowed to delete NCR files.", "Permission denied",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    e.Handled = true;
                    return;
                }

                string currentStatus = "";
                if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                {
                    currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
                }
                currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

                bool deleteLocked =
                    currentStatus == "PRQ" || currentStatus == "QRQ" ||
                    currentStatus == "PEC" || currentStatus == "QEC" ||
                    currentStatus == "PPC" || currentStatus == "QPC";

                if (deleteLocked)
                {
                    MessageBox.Show(
                        "You cannot delete attachments when NCR is in status: " + currentStatus +
                        "\n(Once sent/returned/completed, attachments must not be modified.)",
                        "Delete not allowed", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                    e.Handled = true;
                    return;
                }

                if (dgvFASnewList.SelectedRows.Count <= 0)
                    return;

                DialogResult Dr = MessageBox.Show("Do you want to delete the selected file(s)?",
                    "Delete..?", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                if (Dr == DialogResult.No)
                    return;

                statusLabel.Text = "Deleting";

                try
                {
                    string theNcrNoText = (lblNcrNo.Text ?? "").Trim();
                    string theNcrYearText = (lblNcrYear.Text ?? "").Trim();

                    int theNcrNoInt = 0;
                    int theNcrYearInt = 0;

                    bool hasRealNcrNo = int.TryParse(theNcrNoText, out theNcrNoInt);
                    bool hasRealNcrYear = int.TryParse(theNcrYearText, out theNcrYearInt);

                    if (!hasRealNcrNo || !hasRealNcrYear)
                    {
                        MessageBox.Show("Invalid NCR No/Year. Cannot delete files.", "Delete Error",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);

                        statusLabel.Text = "Error";
                        e.Handled = true;
                        return;
                    }

                    //string ncrFolderName = theNcrYearInt + "-" + theNcrNoInt;
                    //string theUploadFolder = System.IO.Path.Combine(Cart.TheNCRUploadPath, ncrFolderName);

                    for (int i = dgvFASnewList.SelectedRows.Count - 1; i >= 0; i--)
                    {
                        DataGridViewRow theRow = dgvFASnewList.SelectedRows[i];

                        if (theRow.IsNewRow)
                            continue;

                        string theFileName = "";
                        if (theRow.Cells["FileName"].Value != null)
                            theFileName = Convert.ToString(theRow.Cells["FileName"].Value);

                        theFileName = (theFileName ?? "").Trim();
                        if (string.IsNullOrWhiteSpace(theFileName))
                            continue;

                        string theUploadFolder = "";
                        if (theRow.Cells["TransFilePath"].Value != null)
                            theUploadFolder = Convert.ToString(theRow.Cells["TransFilePath"].Value);

                        bool isThisRowPreviewed =
                            !string.IsNullOrWhiteSpace(_currentPreviewFileName) &&
                            string.Equals((_currentPreviewFileName ?? "").Trim(),
                                          theFileName,
                                          StringComparison.OrdinalIgnoreCase);

                        try
                        {
                            string theUploadFile = System.IO.Path.Combine(theUploadFolder, theFileName);
                            if (System.IO.File.Exists(theUploadFile))
                                System.IO.File.Delete(theUploadFile);

                            DBClasses.DBUpdate.Delete_NCRFAS_File(theNcrNoInt, theNcrYearInt, theFileName);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("File Deleting Error: " + ex.Message,
                                "File Deleting Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }

                        dgvFASnewList.Rows.Remove(theRow);

                        if (isThisRowPreviewed)
                            ClearPreviewWindow();
                    }

                    if (string.IsNullOrWhiteSpace(_currentPreviewFileFullPath))
                    {
                        DataGridViewRow firstRow = null;

                        foreach (DataGridViewRow r in dgvFASnewList.Rows)
                        {
                            if (!r.IsNewRow)
                            {
                                firstRow = r;
                                break;
                            }
                        }

                        if (firstRow != null)
                        {
                            dgvFASnewList.ClearSelection();
                            firstRow.Selected = true;
                            dgvFASnewList.CurrentCell = firstRow.Cells[dgvFASnewList.Columns["FileName"].Index];

                            GridSelectionViewFile(dgvFASnewList);
                        }
                        else
                        {
                            ClearPreviewWindow();
                        }
                    }

                    statusLabel.Text = "Done";
                }
                catch (Exception ex)
                {
                    statusLabel.Text = "Error";
                    MessageBox.Show("File Deleting Error: " + ex.Message,
                        "File Deleting Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }

                e.Handled = true;
            }
        }
        private void dgvFASnewList_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvFASnewList.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvFASnewList.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        #endregion

    #region Attachments_Engineering
        private void btnEngAttach_Click(object sender, EventArgs e)
        {
            try
            {
                BrowseMultipleFiles_ENG();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Please select a correct Upload Type " + ex.Message, "Browse Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void BrowseMultipleFiles_ENG()
        {
            if (!LoadJobAndBuildingFromPhaseId())
            {
                MessageBox.Show("Job / Building not loaded.\nPlease select task details first.", "Upload Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (cbUploadTypes == null || cbUploadTypes.SelectedIndex <= 0 ||
                cbUploadTypes.Text.Trim().Equals("Upload Type", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("Please select an Upload Type.", "Upload Type Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string uploadType = (cbUploadTypes.Text ?? "").Trim();
            foreach (char ch in Path.GetInvalidFileNameChars())
                uploadType = uploadType.Replace(ch.ToString(), "_");
            uploadType = uploadType.Trim();

            string CurrentDateAndTime = DBClasses.DBReader.GetSqlDateTime("dd-MMM-yyyy HH:mm:ss");

            if (uploadType.Length == 0)
            {
                MessageBox.Show("Please select a correct Upload Type.", "Upload Type Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string docExt = (cbFileType != null ? cbFileType.Text : "");
            ofd_Browse.Filter = BuildFileDialogFilter(uploadType, docExt);
            ofd_Browse.Multiselect = true;
            ofd_Browse.InitialDirectory = Properties.Settings.Default.FolderPath;

            if (ofd_Browse.ShowDialog() != DialogResult.OK)
                return;

            string currentNcrNo = lblNcrNo.Text.Trim();
            string currentNcrYear = lblNcrYear.Text.Trim();

            string phase = "";
            string phaseId = lblPhaseId.Text.Trim().ToUpper();
            if (phaseId.Contains("-"))
                phase = phaseId.Split('-').Last();

            string revRaw = lblPhRev.Text.Trim();
            string revDigits = new string(revRaw.Where(char.IsDigit).ToArray());
            string rev = string.IsNullOrWhiteSpace(revDigits) ? "0" : revDigits;

            string enquiryCode = DBReader.GetTheEnquiryNumber(_jobNo);

            int ncrInt = 0;
            int.TryParse(currentNcrNo, out ncrInt);
            int ncrYrInt = 0;
            int.TryParse(currentNcrYear, out ncrYrInt);

            foreach (string file in ofd_Browse.FileNames)
            {
                try
                {
                    FileInfo fi = new FileInfo(file);

                    if (fi.Extension != ".rar" && fi.Extension != ".zip")
                    {
                        if (fi.Name.Contains("_") || fi.Name.Contains(" "))
                        {
                            MessageBox.Show("File name has special characters.\nPlease rename the file.", "Invalid File Name", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            continue;
                        }
                    }

                    string fasMainPath = Path.Combine(
                        Cart.TheBaseFasPath, enquiryCode, _jobNo, _buildingNo, phase, "R" + rev, uploadType);

                    bool overwriteBaseOnly = false;

                    if (ncrInt > 0 && ncrYrInt > 0 &&
                        DBClasses.DBReader.IsEngFileAlreadyExists_InNCR(ncrInt, ncrYrInt, uploadType, fi.Name))
                    {
                        DialogResult drDup = MessageBox.Show(
                            $"This file already exists in this NCR ({currentNcrNo}/{currentNcrYear}).\n" +
                            "Do you want to overwrite the existing file with the new one?",
                            "File Already Exists",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Warning
                        );

                        if (drDup == DialogResult.No)
                            continue;

                        overwriteBaseOnly = true;
                    }

                    string rawName;
                    string engStoredPath;

                    // ✅ Older rev file detection — FAS table check
                    string overrideFolder = "";
                    string currentRevFolder = Path.Combine(
                        Cart.TheEngUploadPath, enquiryCode, _jobNo, _buildingNo,
                        phase, "R" + rev, uploadType);

                    string baseNoExtCheck = Path.GetFileNameWithoutExtension(fi.Name);
                    string extCheck = Path.GetExtension(fi.Name);

                    bool existsInCurrentRev =
                        File.Exists(Path.Combine(currentRevFolder, fi.Name)) ||
                        (Directory.Exists(currentRevFolder) &&
                         Directory.GetFiles(
                             currentRevFolder,
                             $"{baseNoExtCheck}#*{extCheck}",
                             SearchOption.TopDirectoryOnly).Length > 0);

                    if (!existsInCurrentRev)
                    {
                        int fasRev = DBClasses.DBReader.GetLatestRevFromFAS_ForFile(
                            enquiryCode, _jobNo, _buildingNo, phase, uploadType, fi.Name);

                        if (fasRev >= 0)
                        {
                            string olderFolder = Path.Combine(
                                Cart.TheEngUploadPath, enquiryCode, _jobNo, _buildingNo,
                                phase, "R" + fasRev, uploadType);

                            if (Directory.Exists(olderFolder))
                                overrideFolder = olderFolder;
                        }
                    }

                    SaveEngReturnFile_ToNCR_AndFAS(fi.FullName, fasMainPath, uploadType,
                        enquiryCode, _jobNo, _buildingNo, phase, rev,
                        ncrYrInt, overwriteBaseOnly, out rawName, out engStoredPath,
                        overrideFolder); // ✅ override folder 
                    try
                    {
                        if (ncrInt > 0 && ncrYrInt > 0 &&
                            !string.IsNullOrWhiteSpace(rawName) &&
                            !string.IsNullOrWhiteSpace(engStoredPath))
                        {
                            if (DBClasses.DBReader.IsEngFileAlreadyExists_InNCR(ncrInt, ncrYrInt, uploadType, rawName))
                            {
                                DBClasses.DBUpdate.Delete_NCRENG_File(ncrInt, ncrYrInt, rawName, uploadType);
                            }

                            string[] q = new string[0];

                            // You must update this insert to store NCRYEAR too
                            DBClasses.DBInsert.Insert_NCRENGFAS(ref q, currentNcrNo, currentNcrYear, rawName, engStoredPath, uploadType);

                            if (q.Length > 0)
                                DBClasses.SqlServerDB.ExecuteTheQuery1(q);
                        }
                    }
                    catch { }

                    if (!string.IsNullOrWhiteSpace(rawName) && !string.IsNullOrWhiteSpace(engStoredPath))
                    {
                        string key = currentNcrNo.Trim() + "|" + currentNcrYear.Trim() + "|" + rawName.Trim();
                        _engOriginalSourcePathMap[key] = fi.FullName;
                    }

                    if (!string.IsNullOrWhiteSpace(rawName))
                    {
                        int existingRowIndex = -1;

                        for (int r = 0; r < dgvEngList.Rows.Count; r++)
                        {
                            DataGridViewRow rr = dgvEngList.Rows[r];
                            if (rr.IsNewRow) continue;

                            string exNcr = Convert.ToString(rr.Cells["NCRNo1"].Value)?.Trim();
                            string exYr = Convert.ToString(rr.Cells["EngNCRYear"].Value)?.Trim();
                            string exName = Convert.ToString(rr.Cells["EngFileName"].Value)?.Trim();
                            string exUploadType = Convert.ToString(rr.Cells["UPLOADTYPE"].Value)?.Trim();


                            if (!string.Equals(exNcr, currentNcrNo, StringComparison.OrdinalIgnoreCase)) continue;
                            if (!string.Equals(exYr, currentNcrYear, StringComparison.OrdinalIgnoreCase)) continue;
                            if (!string.Equals(exName, rawName, StringComparison.OrdinalIgnoreCase)) continue;


                            if (string.IsNullOrWhiteSpace(exUploadType))
                            {
                                string exPath = Convert.ToString(rr.Cells["EngFilePath"].Value)?.Trim();
                                exUploadType = ResolveUploadTypeFromPath_Inline(exPath);
                            }

                            if (string.Equals(exUploadType ?? "", uploadType, StringComparison.OrdinalIgnoreCase))
                            {
                                existingRowIndex = r;
                                break;
                            }
                        }

                        // ✅ OLD BEHAVIOR REQUIRED:
                        // Remove old row and add new row only (no duplicates)
                        if (existingRowIndex >= 0)
                        {
                            dgvEngList.Rows.RemoveAt(existingRowIndex);
                        }

                        int rowIndex = dgvEngList.Rows.Add();
                        dgvEngList.Rows[rowIndex].Cells["NCRNo1"].Value = currentNcrNo;
                        dgvEngList.Rows[rowIndex].Cells["EngNCRYear"].Value = currentNcrYear;
                        dgvEngList.Rows[rowIndex].Cells["EngFileName"].Value = rawName;
                        dgvEngList.Rows[rowIndex].Cells["EngFilePath"].Value = engStoredPath;
                        dgvEngList.Rows[rowIndex].Cells["UPLOADTYPE"].Value = uploadType;
                        dgvEngList.Rows[rowIndex].Cells["EnUploadedBy"].Value = Cart.CurrentUserIni;
                        dgvEngList.Rows[rowIndex].Cells["EnUploadedOn"].Value = CurrentDateAndTime;

                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "Engineering Upload Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            Properties.Settings.Default.FolderPath = Path.GetDirectoryName(ofd_Browse.FileNames[0]);
            Properties.Settings.Default.Save();
        }
        private bool LoadJobAndBuildingFromPhaseId()
        {
            _jobNo = "";
            _buildingNo = "";

            if (string.IsNullOrWhiteSpace(lblPhaseId.Text))
                return false;

            string[] parts = lblPhaseId.Text.Trim().ToUpper().Split('-');

            if (parts.Length < 4)
                return false;

            _jobNo = parts[1];
            _buildingNo = parts[2];

            return true;
        }
        private void SaveEngReturnFile_ToNCR_AndFAS(string selectedFileFullPath, string fasBaseDestPath, string uploadType, string enquiryCode, string jobNo, string buildingNo, string phaseNo, string phaseRevNo, int ncrYear, bool overwriteBaseOnly, out string rawName, out string engStoredFullPath, string overrideDestFolder = "")
        {
            rawName = "";
            engStoredFullPath = "";

            try
            {
                if (string.IsNullOrWhiteSpace(selectedFileFullPath) || !File.Exists(selectedFileFullPath))
                    return;

                rawName = Path.GetFileName(selectedFileFullPath);

                if (string.IsNullOrWhiteSpace(Cart.TheEngUploadPath))
                {
                    MessageBox.Show("Engg Return path not configured.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                enquiryCode = (enquiryCode ?? "").Trim();
                jobNo = (jobNo ?? "").Trim();
                buildingNo = (buildingNo ?? "").Trim();
                phaseNo = (phaseNo ?? "").Trim();
                phaseRevNo = (phaseRevNo ?? "").Trim();
                uploadType = (uploadType ?? "").Trim();

                if (string.IsNullOrWhiteSpace(enquiryCode) ||
                    string.IsNullOrWhiteSpace(jobNo) ||
                    string.IsNullOrWhiteSpace(buildingNo) ||
                    string.IsNullOrWhiteSpace(phaseNo) ||
                    string.IsNullOrWhiteSpace(phaseRevNo) ||
                    string.IsNullOrWhiteSpace(uploadType))
                {
                    MessageBox.Show(
                        "Task details not loaded properly.\n\nEnquiry/Job/Building/Phase/Rev/UploadType is missing.",
                        "Upload Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                foreach (char ch in Path.GetInvalidFileNameChars())
                    uploadType = uploadType.Replace(ch.ToString(), "_");

                uploadType = uploadType.Trim();
                if (uploadType.Length == 0)
                {
                    MessageBox.Show("Please select a correct Upload Type.", "Upload Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                string engDestFolder;

                if (!string.IsNullOrWhiteSpace(overrideDestFolder) &&
                    Directory.Exists(overrideDestFolder))
                {
                    engDestFolder = overrideDestFolder;
                }
                else
                {
                    engDestFolder = Path.Combine(
                        Cart.TheEngUploadPath, enquiryCode, jobNo, buildingNo,
                        phaseNo, "R" + phaseRevNo, uploadType);
                    Directory.CreateDirectory(engDestFolder);
                }
                string baseNoExt = Path.GetFileNameWithoutExtension(rawName);
                string ext = Path.GetExtension(rawName);

                string BuildHashName(int idx) => $"{baseNoExt}#{idx}{ext}";

                bool TryParseHashIndex(string fileName, out int idx)
                {
                    idx = -1;
                    if (string.IsNullOrWhiteSpace(fileName)) return false;
                    if (!fileName.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) return false;

                    string noExt = Path.GetFileNameWithoutExtension(fileName);
                    if (!noExt.StartsWith(baseNoExt + "#", StringComparison.OrdinalIgnoreCase)) return false;

                    string part = noExt.Substring((baseNoExt + "#").Length);
                    return int.TryParse(part, out idx) && idx >= 0;
                }

                int maxHash = -1;
                try
                {
                    foreach (string f in Directory.GetFiles(engDestFolder, "*", SearchOption.TopDirectoryOnly))
                    {
                        string fn = Path.GetFileName(f);
                        if (TryParseHashIndex(fn, out int idx))
                        {
                            if (idx > maxHash) maxHash = idx;
                        }
                    }
                }
                catch { }

                string basePath = Path.Combine(engDestFolder, rawName);

                if (File.Exists(basePath))
                {
                    if (!overwriteBaseOnly)
                    {
                        int nextIdx = maxHash + 1;
                        string oldPath = Path.Combine(engDestFolder, BuildHashName(nextIdx));

                        while (File.Exists(oldPath))
                        {
                            nextIdx++;
                            oldPath = Path.Combine(engDestFolder, BuildHashName(nextIdx));
                        }

                        try { File.SetAttributes(basePath, FileAttributes.Normal); } catch { }
                        File.Move(basePath, oldPath);
                    }
                    else
                    {
                        try { File.SetAttributes(basePath, FileAttributes.Normal); } catch { }
                        try { File.Delete(basePath); } catch { }
                    }
                }

                if (File.Exists(basePath))
                {
                    try { File.SetAttributes(basePath, FileAttributes.Normal); } catch { }
                    try { File.Delete(basePath); } catch { }
                }

                File.Copy(selectedFileFullPath, basePath, false);
                engStoredFullPath = basePath;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error while uploading file:\n\n" + ex.Message, "Upload Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string ExtractRevFromFolder(string folderPath, string fallbackRev)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(folderPath))
                    return fallbackRev;

                DirectoryInfo di = new DirectoryInfo(folderPath);

                while (di != null)
                {
                    string name = di.Name.Trim();

                    if (name.StartsWith("R", StringComparison.OrdinalIgnoreCase))
                    {
                        string digits = new string(name.Skip(1).Where(char.IsDigit).ToArray());

                        if (!string.IsNullOrWhiteSpace(digits))
                            return digits;
                    }

                    di = di.Parent;
                }
            }
            catch { }

            return fallbackRev;
        }
        private void ArchiveEngFilesToFAS_OnSend(ref string[] queries, int ncrNo)
        {
            if (!LoadJobAndBuildingFromPhaseId())
                return;

            string phase = "";
            string phaseId = (lblPhaseId.Text ?? "").Trim().ToUpperInvariant();
            if (phaseId.Contains("-"))
                phase = phaseId.Split('-').Last();

            string revRaw = (lblPhRev.Text ?? "").Trim();
            string revDigits = new string(revRaw.Where(char.IsDigit).ToArray());
            string rev = string.IsNullOrWhiteSpace(revDigits) ? "0" : revDigits;

            string enquiryCode = DBReader.GetTheEnquiryNumber(_jobNo);
            if (string.IsNullOrWhiteSpace(enquiryCode))
                return;

            string ResolveUploadTypeFromPath(string engFilePath)
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(engFilePath))
                        return "";

                    engFilePath = engFilePath.Trim();

                    // OLD format support (if any old rows still store "UploadType|Path")
                    int bar = engFilePath.IndexOf('|');
                    if (bar > 0)
                        return engFilePath.Substring(0, bar).Trim();

                    string dir = File.Exists(engFilePath)
                        ? Path.GetDirectoryName(engFilePath)
                        : (Directory.Exists(engFilePath) ? engFilePath : Path.GetDirectoryName(engFilePath));

                    if (string.IsNullOrWhiteSpace(dir))
                        return "";

                    return new DirectoryInfo(dir).Name.Trim();
                }
                catch { return ""; }
            }

            string GetLatestFileForRaw(string folder, string rawFileName)
            {
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                    return "";

                rawFileName = (rawFileName ?? "").Trim();
                if (rawFileName.Length == 0)
                    return "";

                string basePath = Path.Combine(folder, rawFileName);

                if (File.Exists(basePath))
                    return basePath;

                string baseNoExt = Path.GetFileNameWithoutExtension(rawFileName);
                string ext = Path.GetExtension(rawFileName);

                bool TryParseHash(string fileName, out int idx)
                {
                    idx = -1;

                    if (string.IsNullOrWhiteSpace(fileName))
                        return false;

                    if (!fileName.EndsWith(ext, StringComparison.OrdinalIgnoreCase))
                        return false;

                    string noExt = Path.GetFileNameWithoutExtension(fileName);
                    if (!noExt.StartsWith(baseNoExt + "#", StringComparison.OrdinalIgnoreCase))
                        return false;

                    string part = noExt.Substring((baseNoExt + "#").Length);
                    return int.TryParse(part, out idx) && idx >= 0;
                }

                int bestHash = -1;
                string bestHashFile = "";

                foreach (string f in Directory.GetFiles(folder, "*", SearchOption.TopDirectoryOnly))
                {
                    string fn = Path.GetFileName(f);

                    if (TryParseHash(fn, out int h))
                    {
                        if (h > bestHash)
                        {
                            bestHash = h;
                            bestHashFile = f;
                        }
                    }
                }

                return bestHashFile;
            }

            bool PathsEqual(string a, string b)
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(a) || string.IsNullOrWhiteSpace(b))
                        return false;

                    string pa = Path.GetFullPath(a).TrimEnd('\\');
                    string pb = Path.GetFullPath(b).TrimEnd('\\');

                    return string.Equals(pa, pb, StringComparison.OrdinalIgnoreCase);
                }
                catch { return false; }
            }

            void CopyFileSafe(string src, string dest, bool overwrite)
            {
                if (string.IsNullOrWhiteSpace(src) || string.IsNullOrWhiteSpace(dest))
                    return;

                // If same path, do nothing
                if (PathsEqual(src, dest))
                    return;

                string dir = Path.GetDirectoryName(dest);
                if (!string.IsNullOrWhiteSpace(dir))
                    Directory.CreateDirectory(dir);

                File.Copy(src, dest, overwrite);
            }

            var done = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            APM.Impersonation.Start();
            try
            {
                foreach (DataGridViewRow row in dgvEngList.Rows)
                {
                    if (row.IsNewRow) continue;

                    string rawName = Convert.ToString(row.Cells["EngFileName"].Value)?.Trim();
                    if (string.IsNullOrWhiteSpace(rawName))
                        continue;

                    string engPath = Convert.ToString(row.Cells["EngFilePath"].Value)?.Trim();

                    string uploadType = "";
                    if (dgvEngList.Columns.Contains("UPLOADTYPE"))
                        uploadType = Convert.ToString(row.Cells["UPLOADTYPE"].Value)?.Trim();

                    if (string.IsNullOrWhiteSpace(uploadType))
                        uploadType = ResolveUploadTypeFromPath(engPath);

                    if (string.IsNullOrWhiteSpace(uploadType))
                        continue;

                    string doneKey = uploadType + "|" + rawName;
                    if (!done.Add(doneKey))
                        continue;

                    string engUploadTypeFolder = Path.Combine(Cart.TheEngUploadPath, enquiryCode, _jobNo, _buildingNo, phase, "R" + rev, uploadType);
                    if (!string.IsNullOrWhiteSpace(engPath))
                    {
                        string savedFolder = "";
                        try
                        {
                            if (File.Exists(engPath))
                                savedFolder = Path.GetDirectoryName(engPath);
                            else if (Directory.Exists(engPath))
                                savedFolder = engPath;
                            else
                            {
                                string d = Path.GetDirectoryName(engPath);
                                if (!string.IsNullOrWhiteSpace(d) && Directory.Exists(d))
                                    savedFolder = d;
                            }
                        }
                        catch { }

                        if (!string.IsNullOrWhiteSpace(savedFolder) && Directory.Exists(savedFolder))
                            engUploadTypeFolder = savedFolder;
                    }

                    string bestSourceFile = GetLatestFileForRaw(engUploadTypeFolder, rawName);
                    if (string.IsNullOrWhiteSpace(bestSourceFile) || !File.Exists(bestSourceFile))
                        continue;

                    string srcKey = ncrNo.ToString() + "|" + Convert.ToString(lblNcrYear.Text).Trim() + "|" + rawName.Trim();
                    string sourcePathForFas = bestSourceFile;

                    if (_engOriginalSourcePathMap.TryGetValue(srcKey, out string originalSrc) &&
                        !string.IsNullOrWhiteSpace(originalSrc) &&
                        File.Exists(originalSrc))
                    {
                        sourcePathForFas = originalSrc;
                    }

                    // IMPORTANT: actual rev from saved/source folder
                    string actualTargetRev = ExtractRevFromFolder(engUploadTypeFolder, rev);

                    string fasMainPath = Path.Combine(
                        Cart.TheBaseFasPath,
                        enquiryCode,
                        _jobNo,
                        _buildingNo,
                        phase,
                        "R" + actualTargetRev,
                        uploadType);
                    string fasBridgePath = fasMainPath.Replace(Cart.TheBaseFasPath, Cart.TheEngUploadPath);

                    string destBaseMain = Path.Combine(fasMainPath, rawName);
                    string destBaseBridge = Path.Combine(fasBridgePath, rawName);

                    Directory.CreateDirectory(fasMainPath);

                    string baseNoExt = Path.GetFileNameWithoutExtension(rawName);
                    string ext = Path.GetExtension(rawName);

                    string srcBase = Path.Combine(engUploadTypeFolder, rawName);
                    string destBase = Path.Combine(fasMainPath, rawName);
                    CopyFileSafe(srcBase, destBase, true);

                    foreach (string hashFile in Directory.GetFiles(
                        engUploadTypeFolder, $"{baseNoExt}#*{ext}", SearchOption.TopDirectoryOnly))
                    {
                        string hashFileName = Path.GetFileName(hashFile);
                        string destHash = Path.Combine(fasMainPath, hashFileName);
                        CopyFileSafe(hashFile, destHash, true);
                    }

                    int ComputeDocRevFromFolder(string folder, string rawFileName)
                    {
                        try
                        {
                            if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                                return 0;

                            rawFileName = (rawFileName ?? "").Trim();
                            if (rawFileName.Length == 0)
                                return 0;

                            string baseNoExt2 = Path.GetFileNameWithoutExtension(rawFileName);
                            string ext2 = Path.GetExtension(rawFileName);

                            int maxHash = -1;

                            string pattern = $"{baseNoExt2}#*{ext2}";

                            foreach (string f in Directory.GetFiles(folder, pattern, SearchOption.TopDirectoryOnly))
                            {
                                string fnNoExt = Path.GetFileNameWithoutExtension(f);

                                if (!fnNoExt.StartsWith(baseNoExt2 + "#", StringComparison.OrdinalIgnoreCase))
                                    continue;

                                string numPart = fnNoExt.Substring((baseNoExt2 + "#").Length);

                                if (int.TryParse(numPart, out int idx) && idx >= 0)
                                {
                                    if (idx > maxHash) maxHash = idx;
                                }
                            }

                            return Math.Max(0, maxHash + 1);
                        }
                        catch
                        {
                            return 0;
                        }
                    }

                    int docRev = ComputeDocRevFromFolder(engUploadTypeFolder, rawName);
                    string actionTag = (docRev == 0) ? "NEW" : "MODIFIED";

                    string fileSizeKB = ((double)new FileInfo(bestSourceFile).Length / 1024).ToString("N0");

                    DBClasses.DBInsert.Insert_FAS_FromNCR_ReturnFile(ref queries,
                        enquiryCode, _jobNo, _buildingNo, phase, actualTargetRev, uploadType,
                        docRev, sourcePathForFas, fasMainPath, rawName, fileSizeKB, actionTag);
                }
            }
            finally
            {
                APM.Impersonation.Stop();
            }
        }
        private void LoadEngUploadTypesDropdown()
        {
            if (!IsEng || cbUploadTypes == null || cbFileType == null)
                return;

            _dtEngUploadTypes = DBClasses.DBReader.GetNCR_UploadTypes_ForEngineer();

            if (_dtEngUploadTypes == null || _dtEngUploadTypes.Rows.Count == 0)
            {
                cbUploadTypes.DataSource = null;
                cbFileType.DataSource = null;
                return;
            }

            DataTable dt = _dtEngUploadTypes.Copy();

            DataRow heading = dt.NewRow();
            heading["UPLOADTYPE"] = "";
            heading["DOCEXTENSIONS"] = "";
            dt.Rows.InsertAt(heading, 0);

            cbUploadTypes.DataSource = dt;
            cbUploadTypes.DisplayMember = "UPLOADTYPE";
            cbUploadTypes.ValueMember = "UPLOADTYPE";

            cbFileType.DataSource = dt;
            cbFileType.DisplayMember = "DOCEXTENSIONS";
            cbUploadTypes.SelectedIndex = 0;

        }
        private string BuildFileDialogFilter(string uploadType, string docExtensions)
        {
            string typeName = string.IsNullOrWhiteSpace(uploadType) ? "Files" : uploadType.Trim();
            string ext = string.IsNullOrWhiteSpace(docExtensions) ? "*.*" : docExtensions.Trim();

            // DB: "*.zip, *.rar"  ->  "*.zip;*.rar"
            ext = ext.Replace(",", ";").Replace(" ", "").Trim().TrimEnd(';');

            if (ext.Length == 0) ext = "*.*";


            return $"{typeName} ({ext})|{ext}";
        }
        private string ResolveUploadTypeFromPath_Inline(string engFilePath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(engFilePath))
                    return "";

                engFilePath = engFilePath.Trim();

                int bar = engFilePath.IndexOf('|');
                if (bar > 0)
                    return engFilePath.Substring(0, bar).Trim();

                string dir = File.Exists(engFilePath) ? Path.GetDirectoryName(engFilePath) : Path.GetDirectoryName(engFilePath);

                if (string.IsNullOrWhiteSpace(dir) && Directory.Exists(engFilePath))
                    dir = engFilePath;

                if (string.IsNullOrWhiteSpace(dir))
                    return "";

                return new DirectoryInfo(dir).Name.Trim();
            }
            catch { return ""; }
        }
        private string NormalizePathForDb(string engFilePath, string uploadType)
        {
            engFilePath = (engFilePath ?? "").Trim();
            uploadType = (uploadType ?? "").Trim();

            if (engFilePath.Length == 0)
                return "";

            int bar = engFilePath.IndexOf('|');
            if (bar > 0)
            {
                string left = engFilePath.Substring(0, bar).Trim();
                string right = engFilePath.Substring(bar + 1).Trim();

                if (!string.IsNullOrWhiteSpace(right) && left.Equals(uploadType, StringComparison.OrdinalIgnoreCase))
                    return right;
            }

            return engFilePath;
        }

        #endregion

    #region Save_Close_Send_Flow

        private void btnClose_Click(object sender, EventArgs e)
        {
            UpdateEngUploadTypeControl();

            string statusForSave;


            if (IsEng) statusForSave = ResolveRequesterStatus();
            else if (IsQc) statusForSave = "QPN";
            else if (IsPPD) statusForSave = "PPN";
            else return;


            if (!SaveByRole(statusForSave)) return;


            wbPDFViewer.Hide();
            kgbPreview.Text = "Preview Window";

            IsAddEditClicked = false;
            IsDataLoading = true;

            panel1.Enabled = true;
            btnAdd.Enabled = true;
            btnClose.Enabled = false;

            kgb1.Enabled = false;
            kgb2.Enabled = false;
            kgb3.Enabled = false;
            kgb4.Enabled = false;

            btnSend.Enabled = false;
            btnDelete.Enabled = false;

            IsDataLoading = false;

            _highlightPhaseId = "";
            _highlightPhaseRev = "";
            _highlightNcrNo = null;
            dgvPhaseData.Invalidate();
        }

        private bool SaveByRole(string statusToSave)
        {
            UpdateEngUploadTypeControl();

            if (IsEng)
            {
                int ncrNo = int.Parse(lblNcrNo.Text);
                int ncrYr = int.Parse(lblNcrYear.Text);

                return Eng_Save_Fnl(ncrNo, ncrYr, statusToSave);
            }

            if (IsQc || IsPPD)
            {
                return NCR_RequesterSave(statusToSave);
            }

            return false;
        }

        private void btnSend_Click(object sender, EventArgs e)
        {
            string ncrNoText = (lblNcrNo.Text ?? "").Trim();
            string ncrYearText = (lblNcrYear.Text ?? "").Trim();

            if (!int.TryParse(ncrNoText, out int ncrNo) || !int.TryParse(ncrYearText, out int ncrYr))
            {
                MessageBox.Show("Please select a valid NCR before sending.", "NCR",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string currentStatus = "";
            if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
            {
                currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
                currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();
            }

            string newStatus = "";
            string title = "";
            string question = "";
            string successMessage = "";
            string statusText = "";

            if (!GetAllAlertMessageNotes(ncrYearText + "-" + ncrNoText, currentStatus,
                ref newStatus, ref title, ref question, ref successMessage, ref statusText))
            {
                return;
            }

            DialogResult dr = MessageBox.Show(question, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (dr == DialogResult.No) return;

            try
            {
                if (!ValidateTheData(ncrNoText, out ncrNo))
                    return;

                if (!SaveByRole(newStatus))
                    return;

                if (IsEng)
                {
                    SendNcrCompletionEmailToRequester(ref ncrNoText, saveAsDraftOnly: true);
                }
                else if (IsQc || IsPPD)
                {
                    if (newStatus == "QRQ" || newStatus == "PRQ")
                        SendNcrEmailToEngineer(ncrNoText, ncrYearText, saveAsDraftOnly: true);
                }

                statusLabel.Text = successMessage;
                ClearPreviewWindow();
                ResetNcrEditScreen();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error while sending/completing NCR: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        #endregion

        private string ResolveRequesterStatus()
        {
            try
            {
                if (dgvPhaseData != null && dgvPhaseData.CurrentRow != null)
                {
                    if (dgvPhaseData.Columns.Contains("REQUESTEDDEPT"))
                    {
                        string dept = Convert.ToString(dgvPhaseData.CurrentRow.Cells["REQUESTEDDEPT"].Value);
                        dept = (dept ?? "").Trim().ToUpperInvariant();

                        if (dept == "QC") return "QRQ";
                        if (dept == "PPD") return "PRQ";
                    }

                    if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                    {
                        string sts = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
                        sts = (sts ?? "").Trim().ToUpperInvariant();

                        if (sts.StartsWith("P")) return "PRQ";
                        if (sts.StartsWith("Q")) return "QRQ";
                    }
                }
            }
            catch { }

            try
            {
                if (lbelDept != null)
                {
                    string dept = (lbelDept.Text ?? "").Trim().ToUpperInvariant();
                    if (dept.Contains("QC")) return "QRQ";
                    if (dept.Contains("PPD")) return "PRQ";
                }
            }
            catch { }

            return "QRQ";
        }
        private bool Eng_Save_Fnl(int ncrNo, int ncrYr, string newStatus)
        {
            string phaseId = (lblPhaseId.Text ?? "").Trim();
            string phaseRevRaw = (lblPhRev.Text ?? "0").Trim();
            string phaseRev = new string(phaseRevRaw.Where(char.IsDigit).ToArray());
            
            if (string.IsNullOrWhiteSpace(phaseRev)) phaseRev = "0"; bool isSuccess = false;

            string[] queries = new string[0];

            HashSet<string> existingEng = GetExistingEngFiles(ncrNo, ncrYr);
            HashSet<string> seenInGrid = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            string MakeKey(string fn, string ut)
            {
                return (fn ?? "").Trim() + "|" + (ut ?? "").Trim().ToUpperInvariant();
            }

            foreach (DataGridViewRow row in dgvEngList.Rows)
            {
                if (row.IsNewRow) continue;

                string ncrNumber = Convert.ToString(row.Cells["NCRNo1"].Value)?.Trim();
                string ncrYear = Convert.ToString(row.Cells["EngNCRYear"].Value)?.Trim();
                string fileName = Convert.ToString(row.Cells["EngFileName"].Value)?.Trim();
                string filePath = Convert.ToString(row.Cells["EngFilePath"].Value)?.Trim();

                if (string.IsNullOrWhiteSpace(ncrNumber) ||
                    string.IsNullOrWhiteSpace(ncrYear) ||
                    string.IsNullOrWhiteSpace(fileName))
                {
                    continue;
                }

                string uploadType = ResolveUploadTypeFromPath_Inline(filePath);
                string dbFilePath = NormalizePathForDb(filePath, uploadType);

                string key = MakeKey(fileName, uploadType);

                if (existingEng.Contains(key) || seenInGrid.Contains(key))
                    continue;

                DBClasses.DBInsert.Insert_NCRENGFAS(ref queries, ncrNumber, ncrYear, fileName, dbFilePath, uploadType);

                existingEng.Add(key);
                seenInGrid.Add(key);
            }

            string originalEngNote = (lbelEngMailBox.Text ?? "").Trim();

            var selectedPairs = GetCheckedNcrNumbersFromTree();

            if (selectedPairs.Count == 0)
            {
                selectedPairs.Add(System.Tuple.Create(ncrYr, ncrNo));
            }
            else
            {
                bool hasCurrent = selectedPairs.Any(x => x.Item1 == ncrYr && x.Item2 == ncrNo);
                if (!hasCurrent)
                    selectedPairs.Add(System.Tuple.Create(ncrYr, ncrNo));
            }

            foreach (var pair in selectedPairs)
            {
                int targetYearInt = pair.Item1;
                int targetNoInt = pair.Item2;

                string noteToSave = (targetYearInt == ncrYr && targetNoInt == ncrNo)
                    ? originalEngNote
                    : BuildLinkedNcrInfoNote(ncrNo);

                DBClasses.DBUpdate.Update_NCRStatus(ref queries, phaseId,phaseRev,targetNoInt.ToString(),targetYearInt.ToString(),noteToSave,newStatus,chkbom.Checked,chkIgn.Checked);
            }
            if (newStatus == "QEC" || newStatus == "PEC")
            {
                ArchiveEngFilesToFAS_OnSend(ref queries, ncrNo);
            }
            if (queries.Length > 0 && DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
            {
                isSuccess = true;

                if (dgvPhaseData.CurrentRow != null)
                {
                    if (dgvPhaseData.Columns.Contains("ENGEMAILNOTE"))
                        dgvPhaseData.CurrentRow.Cells["ENGEMAILNOTE"].Value = originalEngNote;

                    if (dgvPhaseData.Columns.Contains("ISBOMREVISION"))
                        dgvPhaseData.CurrentRow.Cells["ISBOMREVISION"].Value = chkbom.Checked;

                    if (dgvPhaseData.Columns.Contains("ISREJECTED"))
                        dgvPhaseData.CurrentRow.Cells["ISREJECTED"].Value = chkIgn.Checked;
                }
            }
            else
            {
                isSuccess = false;
                MessageBox.Show(
                    "Failed to save Engineering data / update status in database.",
                    "Database Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }

            return isSuccess;
        }
        private bool NCR_RequesterSave(string deptStatus)
        {
            bool isSuccess = false;
            string[] queries = new string[0];

            bool hasAnyFile =
                dgvFASnewList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow &&
                              !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

            if (!hasAnyFile)
            {
                if (DBUpdate.Delete_NCRNo(ref queries,lblPhaseId.Text,lblPhRev.Text,lblNcrNo.Text.Trim(),lblNcrYear.Text.Trim()))
                {
                    if (DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
                    {
                        lblNcrNo.Text = "????";
                        lblNcrYear.Text = "??";
                        lbleMailNote.Text = "";
                        dgvFASnewList.Rows.Clear();

                        return true;   
                    }
                }

                return false;
            }

            int currentNcrNoInt = int.Parse(lblNcrNo.Text.Trim());
            int currentNcrYrInt = int.Parse(lblNcrYear.Text.Trim());

            HashSet<string> existingNcr = currentNcrNoInt > 0 ? GetExistingNcrFasFiles(currentNcrNoInt, currentNcrYrInt)
                                                              : new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (DataGridViewRow row in dgvFASnewList.Rows)
            {
                if (row.IsNewRow) continue;

                string ncrNumber = row.Cells["NCRNo"].Value?.ToString();
                string ncrYear = row.Cells["NCRYEAR"].Value?.ToString();
                string fileName = row.Cells["FileName"].Value?.ToString();
                string ncrfilePath = row.Cells["NcrFilePath"].Value?.ToString();
                string desfilePath = row.Cells["TransFilePath"].Value?.ToString();


                if (string.IsNullOrWhiteSpace(ncrNumber) || string.IsNullOrWhiteSpace(fileName))
                    continue;

                if (currentNcrNoInt > 0 && existingNcr.Contains(fileName.Trim()))
                    continue;

                DBClasses.DBInsert.Insert_NCRFAS(ref queries, ncrNumber, ncrYear, fileName, ncrfilePath, desfilePath);

                if (currentNcrNoInt > 0)
                    existingNcr.Add(fileName.Trim());
            }

            if (DBUpdate.Update_NCRDataRelease(ref queries, lblPhaseId.Text, lblPhRev.Text,
                lblNcrNo.Text, lblNcrYear.Text, deptStatus, lbleMailNote.Text))
            {
                if (DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
                    isSuccess = true;
                else
                    lblNcrNo.Text = "#.#";
            }

            return isSuccess;
        }
        private void IgnoreTheNcr()
        {
            if (dgvFASnewList.Rows.Count == 0)
            {
                string[] queries = new string[0];

                if (DBUpdate.Delete_NCRNo(ref queries, lblPhaseId.Text, lblPhRev.Text, lblNcrNo.Text.Trim(), lblNcrYear.Text.Trim()))
                {
                    if (DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
                    {
                        lblNcrNo.Text = "????";
                    }
                }
            }
        }
        private bool GetAllAlertMessageNotes(string ncrNoText, string currentStatus, ref string newStatus, ref string title, ref string question, ref string successMessage, ref string statusText)
        {
            if (IsEng)
            {
                newStatus = "QEC";

                if (currentStatus == "PRQ")
                    newStatus = "PEC";

                if (chkbom.Checked || chkIgn.Checked)
                {
                    title = "REJECT NCR";
                    question = "Do you want to mark the NCR " + ncrNoText + " as REJECTED by Engineering?";
                    successMessage = "NCR " + ncrNoText + " has been REJECTED by Engineering.";
                    statusText = "NCR " + ncrNoText + " REJECTED by ENG (" + newStatus + ")";
                }
                else
                {
                    title = "COMPLETE NCR";
                    question = "Do you want to mark the NCR " + ncrNoText + " as COMPLETED by Engineering?";
                    successMessage = "NCR " + ncrNoText + " has been COMPLETED by Engineering.";
                    statusText = "NCR " + ncrNoText + " COMPLETED by ENG (" + newStatus + ")";
                }
            }
            else if (IsQc)
            {
                if (currentStatus == "QEC")
                {
                    newStatus = "QPC";
                    title = "COMPLETE NCR";
                    question = "Do you want to mark the NCR " + ncrNoText + " as COMPLETED by QC?";
                    successMessage = "NCR " + ncrNoText + " has been COMPLETED by QC.";
                    statusText = "NCR " + ncrNoText + " COMPLETED by QC (QPC)";
                }
                else
                {
                    newStatus = "QRQ";
                    title = "Send NCR";
                    question = "Do you want to send the NCR " + ncrNoText + " to Engineering?";
                    successMessage = "NCR " + ncrNoText + " has been sent to Engineering.";
                    statusText = "NCR " + ncrNoText + " sent to ENG (QRQ)";
                }
            }
            else if (IsPPD)
            {
                if (currentStatus == "PEC")
                {
                    newStatus = "PPC";
                    title = "COMPLETE NCR";
                    question = "Do you want to mark the NCR " + ncrNoText + " as COMPLETED by PPD?";
                    successMessage = "NCR " + ncrNoText + " has been COMPLETED by PPD.";
                    statusText = "NCR " + ncrNoText + " COMPLETED by PPD (PPC)";
                }
                else
                {
                    newStatus = "PRQ";
                    title = "Send NCR";
                    question = "Do you want to send the NCR " + ncrNoText + " to Engineering?";
                    successMessage = "NCR " + ncrNoText + " has been sent to Engineering.";
                    statusText = "NCR " + ncrNoText + " sent to ENG (PRQ)";
                }
            }
            else
            {
                MessageBox.Show("Role is not defined properly for this NCR action.", "NCR", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            return true;
        }
        private bool ValidateTheData(string ncrNoText, out int ncrNo)
        {
            ncrNo = int.Parse(ncrNoText);

            if ((IsQc || IsPPD))
            {
                bool hasAnyFile = dgvFASnewList.Rows.Cast<DataGridViewRow>().Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

                if (!hasAnyFile)
                {
                    MessageBox.Show("Please attach at least one file before sending the NCR.", "Attachment Required", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                    return false;
                }
            }

            if (IsEng && chkIgn != null && chkIgn.Checked)
            {
                if (lbelEngMailBox != null)
                {
                    string engMsg = lbelEngMailBox.Text?.Trim() ?? "";

                    if (engMsg.Length < 10)
                    {
                        ComponentFactory.Krypton.Toolkit.KryptonMessageBox.Show(
                            this,
                            "📝 Please provide a proper reason for ignoring this NCR.\n\nMinimum required: 10 characters.",
                            "Engineering Note Required",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning
                        );

                        lbelEngMailBox.Focus();
                        return false;
                    }
                }
            }
            return true;
        }
        private void miCompleteNcr_Click(object sender, EventArgs e)
        {
            CompleteSelectedNcrFromContextMenu();
        }
        private void CompleteSelectedNcrFromContextMenu()
        {
            if (dgvPhaseData == null || dgvPhaseData.CurrentRow == null)
                return;

            string currentStatus = "";
            if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);

            currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

            bool isValidForCompletion =
                (IsQc && currentStatus == "QEC") ||
                (IsPPD && currentStatus == "PEC");

            if (!isValidForCompletion)
                return;

            int ncrNo = 0;
            int ncrYear = 0;

            try
            {
                if (dgvPhaseData.Columns.Contains("NCRNO") && dgvPhaseData.CurrentRow.Cells["NCRNO"].Value != null)
                    ncrNo = Convert.ToInt32(dgvPhaseData.CurrentRow.Cells["NCRNO"].Value);
                else
                    ncrNo = int.Parse((lblNcrNo.Text ?? "").Trim());

                if (dgvPhaseData.Columns.Contains("NCRYEAR") && dgvPhaseData.CurrentRow.Cells["NCRYEAR"].Value != null)
                    ncrYear = Convert.ToInt32(dgvPhaseData.CurrentRow.Cells["NCRYEAR"].Value);
                else
                    ncrYear = int.Parse((lblNcrYear.Text ?? "").Trim());
            }
            catch
            {
                return;
            }

            string newStatus = IsQc ? "QPC" : "PPC";
            string deptName = IsQc ? "QC" : "PPD";

            var targetNcrs = new List<(int No, int Year)>{(ncrNo, ncrYear)};

            try
            {
                string phaseId = (lblPhaseId.Text ?? "").Trim();
                string sts = currentStatus;

                DataTable dt = DBClasses.DBReader.GetEngTreeSelectedNcrsForDeptCompletion(phaseId, sts);

                if (dt != null && dt.Rows.Count > 0 &&
                    dt.Columns.Contains("NCRNO") &&
                    dt.Columns.Contains("ISENGTREESELECTED"))
                {
                    bool hasYearCol = dt.Columns.Contains("NCRYEAR");

                    foreach (DataRow r in dt.Rows)
                    {
                        bool isSelected = false;
                        object selObj = r["ISENGTREESELECTED"];

                        if (selObj != DBNull.Value)
                        {
                            if (selObj is bool b) isSelected = b;
                            else isSelected = Convert.ToInt32(selObj) == 1;
                        }

                        if (!isSelected)
                            continue;

                        object ncrObj = r["NCRNO"];
                        if (ncrObj == DBNull.Value)
                            continue;

                        int otherNo = Convert.ToInt32(ncrObj);

                        // NCRYEAR (fallback to current row year if missing)
                        int otherYear = ncrYear;
                        if (hasYearCol)
                        {
                            object yrObj = r["NCRYEAR"];
                            if (yrObj != DBNull.Value)
                                otherYear = Convert.ToInt32(yrObj);
                        }

                        targetNcrs.Add((otherNo, otherYear));
                    }
                }
            }
            catch
            {
                // keep silent, still complete the selected NCR only
            }

            targetNcrs = targetNcrs.Distinct().ToList();

            string confirmList = string.Join(", ",targetNcrs.OrderByDescending(x => x.Year).ThenByDescending(x => x.No).Select(x => $"{x.No}/{x.Year}"));

            string confirmText = (targetNcrs.Count > 1)
                ? $"Do you want to mark these NCRs as COMPLETED by {deptName}?\n\n{confirmList}"
                : $"Do you want to mark the NCR {ncrNo}/{ncrYear} as COMPLETED by {deptName}?";

            DialogResult dr = MessageBox.Show(confirmText, "COMPLETE NCR",MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (dr != DialogResult.Yes)
                return;

            try
            {
                string[] queries = new string[0];

                foreach (var grp in targetNcrs.GroupBy(x => x.Year))
                {
                    string joinedNosForYear = string.Join(",", grp.Select(x => x.No).Distinct());

                    DBClasses.DBUpdate.Update_NCRStatus(ref queries, joinedNosForYear, grp.Key.ToString(), newStatus);

                    DBClasses.DBUpdate.Update_NCREngTreeSelected(ref queries, joinedNosForYear, grp.Key.ToString(), false);
                }

                if (queries == null || queries.Length == 0)
                {
                    MessageBox.Show("No query generated for status update.", "NCR",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
                {
                    statusLabel.Text = $"Completed {targetNcrs.Count} NCR(s) ({newStatus})";

                    if (rbNCR.Checked)
                        ApplyNcrFilter();
                    else
                        LoadAllData(tbSearchBox.Text);
                }
                else
                {
                    MessageBox.Show("Failed to update NCR status in database.", "Database Error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error while completing NCR: " + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

    #region NCR_TreeView_Engineering
        private void LoadEngineerTreeView(string selectedPhaseId, string deptStatus)
        {
            if (treeNCR == null)
                return;

            treeNCR.Nodes.Clear();
            treeNCR.Visible = false;

            if (!IsEng)
                return;

            if (string.IsNullOrWhiteSpace(selectedPhaseId))
                return;

            selectedPhaseId = selectedPhaseId.Trim();

            _currentEngTreeStatus = (deptStatus ?? "").Trim().ToUpperInvariant();

            DataTable dt = DBClasses.DBReader.GetEngineerPendingNCRsByPhase(selectedPhaseId, _currentEngTreeStatus);

            if (dt == null || dt.Rows.Count <= 1)
            {
                treeNCR.Visible = false;
                return;
            }

            TreeNode phaseNode = new TreeNode(selectedPhaseId)
            {
                NodeFont = new Font(treeNCR.Font, FontStyle.Bold),
                Tag = selectedPhaseId
            };

            TreeNode dummy = new TreeNode("loading...")
            {
                Tag = "DUMMY"
            };
            phaseNode.Nodes.Add(dummy);

            treeNCR.Nodes.Add(phaseNode);

            treeNCR.Visible = true;

            phaseNode.Expand();
            ResizeTreeViewToContent();
        }
        private void treeNCR_BeforeExpand(object sender, TreeViewCancelEventArgs e)
        {
            if (e.Node.Level != 0)
                return;

            TreeNode phaseNode = e.Node;

            if (phaseNode.Nodes.Count > 0 && (phaseNode.Nodes[0].Tag as string) != "DUMMY")
                return;

            phaseNode.Nodes.Clear();

            string phaseId = Convert.ToString(phaseNode.Tag);

            string selectedStatus = _currentEngTreeStatus;

            DataTable dt = DBClasses.DBReader.GetEngineerPendingNCRsByPhase(phaseId, selectedStatus);

            if (dt == null || dt.Rows.Count == 0)
                return;

            dt.DefaultView.Sort = "NCRYEAR DESC, NCRNO DESC";
            DataTable sortedDt = dt.DefaultView.ToTable();

            bool allChecked = true;

            foreach (DataRow row in sortedDt.Rows)
            {
                int ncrNo = Convert.ToInt32(row["NCRNO"]);
                int ncrYear = Convert.ToInt32(row["NCRYEAR"]);
                string status = Convert.ToString(row["DEPARTMENT_STATUS"]);

                TreeNode ncrNode = new TreeNode($"NCR {ncrYear}-{ncrNo} ({status})")
                {
                    Tag = $"{ncrYear}|{ncrNo}"
                };


                bool isChecked = false;
                if (sortedDt.Columns.Contains("ISENGTREESELECTED"))
                {
                    var v = row["ISENGTREESELECTED"];
                    if (v != DBNull.Value)
                        isChecked = Convert.ToInt32(v) == 1;
                }

                ncrNode.Checked = isChecked;
                phaseNode.Nodes.Add(ncrNode);

                if (!isChecked)
                    allChecked = false;
            }

            phaseNode.Checked = allChecked;
            ResizeTreeViewToContent();
        }
        private void treeNCR_AfterCheck(object sender, TreeViewEventArgs e)
        {
            if (_handlingCheck)
                return;

            try
            {
                _handlingCheck = true;


                if (e.Node.Level == 0)
                {
                    foreach (TreeNode child in e.Node.Nodes)
                        child.Checked = e.Node.Checked;
                }

                SaveCheckedNcrState();
            }
            finally
            {
                _handlingCheck = false;
            }
        }
        private void SaveCheckedNcrState()
        {
            if (treeNCR == null || treeNCR.Nodes.Count == 0) return;

            var phaseNode = treeNCR.Nodes[0];
            string phaseId = phaseNode.Text;

            var list = new List<int>();

            foreach (TreeNode n in phaseNode.Nodes)
            {
                if (n.Tag == null) continue;

                int ncrNo = 0;
                int ncrYear = 0;

                string tagText = Convert.ToString(n.Tag);
                if (!string.IsNullOrWhiteSpace(tagText) && tagText.Contains("|"))
                {
                    var parts = tagText.Split('|');
                    if (parts.Length == 2)
                    {
                        int.TryParse(parts[0], out ncrYear);
                        int.TryParse(parts[1], out ncrNo);
                    }
                }
                else
                {
                    int.TryParse(tagText, out ncrNo);

                    int.TryParse(lblNcrYear.Text.Trim(), out ncrYear);
                }

                if (ncrNo <= 0) continue;

                bool isChecked = n.Checked;
                if (isChecked) list.Add(ncrNo);

                string[] queries = new string[0];

                DBClasses.DBUpdate.Update_NCREngTreeSelected(ref queries, ncrNo.ToString(), ncrYear.ToString(), isChecked);

                if (queries.Length > 0)
                    DBClasses.SqlServerDB.ExecuteTheQuery1(queries);
            }

            _checkedNcrMap[phaseId] = list;
        }
        private System.Collections.Generic.List<System.Tuple<int, int>> GetCheckedNcrNumbersFromTree()
        {
            var result = new System.Collections.Generic.List<System.Tuple<int, int>>();

            if (treeNCR == null)
                return result;

            foreach (TreeNode phaseNode in treeNCR.Nodes)
            {
                foreach (TreeNode ncrNode in phaseNode.Nodes)
                {
                    if (!ncrNode.Checked)
                        continue;

                    string tagText = Convert.ToString(ncrNode.Tag);

                    int yr = 0, no = 0;

                    if (!string.IsNullOrWhiteSpace(tagText) && tagText.Contains("|"))
                    {
                        var parts = tagText.Split('|');
                        if (parts.Length == 2)
                        {
                            int.TryParse(parts[0], out yr);
                            int.TryParse(parts[1], out no);
                        }
                    }
                    else
                    {
                        // fallback old format: only no
                        int.TryParse(tagText, out no);
                        int.TryParse((lblNcrYear.Text ?? "").Trim(), out yr);
                    }

                    if (no > 0 && yr > 0)
                        result.Add(System.Tuple.Create(yr, no));
                }
            }

            return result.GroupBy(x => x.Item1.ToString() + "|" + x.Item2.ToString()).Select(g => g.First()).ToList();
        }
        private void MeasureNodeWidth(TreeNode node, Graphics g, ref int maxWidth)
        {
            int indent = node.Level * 20;

            int checkboxWidth = 21;   
            int expandIconWidth = 16;
            int padding = 12;

            int textWidth = (int)g.MeasureString(node.Text, treeNCR.Font).Width;

            int w = indent + checkboxWidth + expandIconWidth + textWidth + padding;

            if (w > maxWidth)
                maxWidth = w;

            foreach (TreeNode child in node.Nodes)
            {
                MeasureNodeWidth(child, g, ref maxWidth);
            }
        }
        private void ResizeTreeViewToContent()
        {
            if (treeNCR == null || treeNCR.Nodes.Count == 0)
                return;

            int maxWidth = 0;

            using (Graphics g = treeNCR.CreateGraphics())
            {
                foreach (TreeNode root in treeNCR.Nodes)
                {
                    MeasureNodeWidth(root, g, ref maxWidth);
                }
            }

            int padding = SystemInformation.VerticalScrollBarWidth + 20;

            int minWidth = 150;
            treeNCR.Width = Math.Max(minWidth, maxWidth + padding);
        }

        #endregion

        #region Download_Files
        private void btnEngDownload_Click(object sender, EventArgs e)
        {
            FileLocationPath = string.Empty;
            statusfolderloc.Visible = false;

            bool hasAnyRow = false;
            foreach (DataGridViewRow r in dgvEngList.Rows)
            {
                if (!r.IsNewRow) { hasAnyRow = true; break; }
            }

            if (!hasAnyRow)
            {
                MessageBox.Show("There are no Engineering files to download.",
                    "No files", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            statusLabel.Text = "Downloading Engg files...";
            Application.DoEvents();

            string ncrText = lblNcrYear.Text.Trim() + "-" + lblNcrNo.Text.Trim();

            string inHouseRoot = @"C:\InHouseApps";
            if (!Directory.Exists(inHouseRoot)) Directory.CreateDirectory(inHouseRoot);
            if (!Directory.Exists(Cart.TheNCRDownloadPath))
                Directory.CreateDirectory(Cart.TheNCRDownloadPath);

            string engRootFolder = Path.Combine(Cart.TheNCRDownloadPath, ncrText);
            if (!Directory.Exists(engRootFolder)) Directory.CreateDirectory(engRootFolder);

            string downloadFolder = Path.Combine(engRootFolder, "ENGG");
            if (!Directory.Exists(downloadFolder)) Directory.CreateDirectory(downloadFolder);

            try
            {
                foreach (DataGridViewRow row in dgvEngList.Rows)
                {
                    if (row.IsNewRow) continue;

                    string fileName = row.Cells["EngFileName"].Value?.ToString()?.Trim();
                    string savedPath = row.Cells["EngFilePath"].Value?.ToString()?.Trim();
                    string uploadedOn = row.Cells["EnUploadedOn"].Value?.ToString()?.Trim();

                    if (string.IsNullOrWhiteSpace(fileName)) continue;

                    // ✅ Get folder from saved path
                    string folder = "";
                    if (!string.IsNullOrWhiteSpace(savedPath))
                        folder = Path.GetDirectoryName(savedPath);

                    // ✅ Timestamp match cheythu correct version find cheyyum
                    string actualSourceFile = "";

                    if (!string.IsNullOrWhiteSpace(folder) && Directory.Exists(folder))
                        actualSourceFile = FindEngFileByUploadTime(folder, fileName, uploadedOn);

                    // ✅ Fallback — timestamp match fail aayaal saved path use cheyyum
                    if (string.IsNullOrWhiteSpace(actualSourceFile) || !File.Exists(actualSourceFile))
                    {
                        if (File.Exists(savedPath))
                            actualSourceFile = savedPath;
                        else
                        {
                            statusLabel.Text = $"File not found: {fileName}";
                            continue;
                        }
                    }

                    string targetFile = Path.Combine(downloadFolder, fileName);
                    File.Copy(actualSourceFile, targetFile, true);
                }

                statusLabel.Text = "Engg file(s) Download completed";
                FileLocationPath = downloadFolder;
                statusfolderloc.Visible = true;
            }
            catch (Exception ex)
            {
                statusLabel.Text = "Error";
                MessageBox.Show("Error while downloading Engineering file(s): " + ex.Message,
                    "Download Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void btnNcrDownload_Click(object sender, EventArgs e)
        {
            FileLocationPath = string.Empty;
            statusfolderloc.Visible = false;

            // Any rows?
            bool hasAnyRow = dgvFASnewList.Rows.Cast<DataGridViewRow>()
                .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

            if (!hasAnyRow)
            {
                MessageBox.Show("There are no NCR files to download.", "No files",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            statusLabel.Text = "Downloading NCR files...";
            Application.DoEvents();
            string ncrText = lblNcrYear.Text.Trim() + "-" + lblNcrNo.Text.Trim();


            string inHouseRoot = @"C:\InHouseApps";
            if (!Directory.Exists(inHouseRoot))
                Directory.CreateDirectory(inHouseRoot);

            if (!Directory.Exists(Cart.TheNCRDownloadPath))
                Directory.CreateDirectory(Cart.TheNCRDownloadPath);

            string ncrRootFolder = Path.Combine(Cart.TheNCRDownloadPath, ncrText);
            if (!Directory.Exists(ncrRootFolder))
                Directory.CreateDirectory(ncrRootFolder);

            string downloadFolder = Path.Combine(ncrRootFolder, "NCR");
            if (!Directory.Exists(downloadFolder))
                Directory.CreateDirectory(downloadFolder);


            try
            {
                foreach (DataGridViewRow row in dgvFASnewList.Rows)
                {
                    if (!row.IsNewRow)
                    {
                        string fileName = row.Cells["FileName"].Value?.ToString().Trim();
                        string savedPath = row.Cells["TransFilePath"].Value?.ToString().Trim();

                        string targetFile = Path.Combine(downloadFolder, fileName);
                        string sourceFile = Path.Combine(savedPath, fileName);

                        File.Copy(sourceFile, targetFile, true);
                    }
                }

                statusLabel.Text = "NCR file(s) Download completed";
                FileLocationPath = downloadFolder;
                statusfolderloc.Visible = true;

            }
            catch (Exception ex)
            {
                statusLabel.Text = "Error";
                MessageBox.Show("Error while downloading NCR file(s): " + ex.Message,
                    "Download Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void statusfolderloc_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe", FileLocationPath);
        }

        #endregion

    #region Delete_Files
        private void btnDelete_Click(object sender, EventArgs e)
        {
            if (IsEng) return;

            string mainNcrNo = lblNcrNo.Text.Trim();
            string mainNcrYear = (lblNcrYear.Text).Trim();
            DialogResult Dr = MessageBox.Show($"Do you want to delete the NCR {mainNcrYear} - {mainNcrNo}?", "Delete..?", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (Dr == DialogResult.Yes)
            {
                string[] queries = new string[0];

                if (DBUpdate.Delete_NCRNo(ref queries, lblPhaseId.Text, lblPhRev.Text, mainNcrNo, mainNcrYear))
                {
                    if (DBClasses.SqlServerDB.ExecuteTheQuery1(queries))
                    {
                        try
                        {
                            string path = Cart.TheNCRUploadPath + "\\" + mainNcrYear + "-" + lblNcrNo.Text;
                            if (Directory.Exists(path))
                                Directory.Delete(path, true);
                        }
                        catch (Exception ex)
                        {
                            MessageBox.Show("File delete error: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }

                lblNcrNo.Text = "????";
                lbleMailNote.Text = "";
                if (lbelEngMailBox != null)
                    lbelEngMailBox.Text = "";

                dgvFASnewList.Rows.Clear();
                dgvEngList.Rows.Clear();
            }

            IsAddEditClicked = false;
            panel1.Enabled = true;
            btnAdd.Enabled = true;
            btnClose.Enabled = false;
            btnSend.Enabled = false;

            if (btnDelete != null)
            {
                btnDelete.Enabled = false;
                btnDelete.Visible = false;
            }

            kgb1.Enabled = false;
            kgb2.Enabled = false;
            kgb3.Enabled = false;
            kgb4.Enabled = false;

            dgvPhaseData.Enabled = true;

            if (rbPhaseID.Checked)
                LoadAllData(tbSearchBox.Text);
            else
                ApplyNcrFilter();

            statusLabel.Text = "Ready";
        }
        private void dgvEngList_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Delete)
                return;

            e.Handled = true;
            e.SuppressKeyPress = true;

            if (!IsEng)
            {
                MessageBox.Show("You are not allowed to delete Engineering files.", "Permission denied",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string currentStatus = "";
            if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);

            currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

            bool deleteLocked =
                currentStatus == "PEC" || currentStatus == "QEC" ||
                currentStatus == "PPC" || currentStatus == "QPC";

            if (deleteLocked)
            {
                MessageBox.Show("You cannot delete Engineering files once NCR is completed.", "Delete not allowed",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (dgvEngList.SelectedRows.Count == 0)
                return;

            DialogResult dr = MessageBox.Show("Do you want to delete the selected Engineering file(s)?", "Delete?",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (dr != DialogResult.Yes)
                return;

            if (!int.TryParse(lblNcrNo.Text.Trim(), out int ncrNo))
                return;

            // ✅ ResolveUploadType — same as before, no change
            string ResolveUploadTypeFromPath_Inline(string engFilePath)
            {
                try
                {
                    if (string.IsNullOrWhiteSpace(engFilePath))
                        return "";

                    engFilePath = engFilePath.Trim();

                    int bar = engFilePath.IndexOf('|');
                    if (bar > 0)
                        return engFilePath.Substring(0, bar).Trim();

                    string dir = File.Exists(engFilePath)
                        ? Path.GetDirectoryName(engFilePath)
                        : (Directory.Exists(engFilePath) ? engFilePath : Path.GetDirectoryName(engFilePath));

                    if (string.IsNullOrWhiteSpace(dir))
                        return "";

                    return new DirectoryInfo(dir).Name.Trim();
                }
                catch { return ""; }
            }


            string engRootRRev = "";
            try
            {
                if (LoadJobAndBuildingFromPhaseId())
                {
                    string phase = "";
                    string phaseId = (lblPhaseId.Text ?? "").Trim().ToUpperInvariant();
                    if (phaseId.Contains("-"))
                        phase = phaseId.Split('-').Last();

                    string revRaw = (lblPhRev.Text ?? "").Trim();
                    string revDigits = new string(revRaw.Where(char.IsDigit).ToArray());
                    string rev = string.IsNullOrWhiteSpace(revDigits) ? "0" : revDigits;

                    string enquiryCode = DBReader.GetTheEnquiryNumber(_jobNo);
                    enquiryCode = (enquiryCode ?? "").Trim();

                    if (!string.IsNullOrWhiteSpace(enquiryCode) &&
                        !string.IsNullOrWhiteSpace(_jobNo) &&
                        !string.IsNullOrWhiteSpace(_buildingNo) &&
                        !string.IsNullOrWhiteSpace(phase))
                    {
                        engRootRRev = Path.Combine(Cart.TheEngUploadPath, enquiryCode, _jobNo, _buildingNo, phase, "R" + rev);
                    }
                }
            }
            catch { engRootRRev = ""; }

            try
            {
                bool previewCleared = false;

                for (int i = dgvEngList.SelectedRows.Count - 1; i >= 0; i--)
                {
                    DataGridViewRow row = dgvEngList.SelectedRows[i];
                    if (row.IsNewRow) continue;

                    string fileName = row.Cells["EngFileName"].Value?.ToString()?.Trim();
                    if (string.IsNullOrWhiteSpace(fileName))
                        continue;

                    bool isThisRowPreviewed =
                        !string.IsNullOrWhiteSpace(_currentPreviewFileName) &&
                        string.Equals(_currentPreviewFileName.Trim(), fileName.Trim(), StringComparison.OrdinalIgnoreCase);

                    string savedPath = row.Cells["EngFilePath"].Value?.ToString();
                    savedPath = (savedPath ?? "").Trim();

                    string uploadedOn = row.Cells["EnUploadedOn"].Value?.ToString()?.Trim();

                    string uploadType = "";
                    if (dgvEngList.Columns.Contains("UPLOADTYPE"))
                        uploadType = Convert.ToString(row.Cells["UPLOADTYPE"].Value)?.Trim();

                    if (string.IsNullOrWhiteSpace(uploadType))
                        uploadType = ResolveUploadTypeFromPath_Inline(savedPath);

                    string folderToWorkIn = "";

                    if (!string.IsNullOrWhiteSpace(savedPath))
                    {
                        if (File.Exists(savedPath))
                            folderToWorkIn = Path.GetDirectoryName(savedPath);
                        else if (Directory.Exists(savedPath))
                            folderToWorkIn = savedPath;
                        else
                        {
                            try
                            {
                                string f = Path.GetDirectoryName(savedPath);
                                if (!string.IsNullOrWhiteSpace(f) && Directory.Exists(f))
                                    folderToWorkIn = f;
                            }
                            catch { }
                        }
                    }

                    if (string.IsNullOrWhiteSpace(folderToWorkIn) && !string.IsNullOrWhiteSpace(engRootRRev))
                    {
                        if (!string.IsNullOrWhiteSpace(uploadType))
                        {
                            string ut = Path.Combine(engRootRRev, uploadType);
                            if (Directory.Exists(ut))
                                folderToWorkIn = ut;
                        }

                        if (string.IsNullOrWhiteSpace(folderToWorkIn) && Directory.Exists(engRootRRev))
                            folderToWorkIn = engRootRRev;
                    }

                    if (!string.IsNullOrWhiteSpace(folderToWorkIn) && Directory.Exists(folderToWorkIn))
                    {
                        string fileToDelete = FindEngFileByUploadTime(folderToWorkIn, fileName, uploadedOn);

                        if (string.IsNullOrWhiteSpace(fileToDelete) || !File.Exists(fileToDelete))
                        {
                            if (File.Exists(savedPath))
                                fileToDelete = savedPath;
                        }

                        if (!string.IsNullOrWhiteSpace(fileToDelete) && File.Exists(fileToDelete))
                            DeleteSpecificFileAndRestore(folderToWorkIn, fileName, fileToDelete);
                    }

                    int ncrYear = int.Parse(lblNcrYear.Text.Trim());
                    DBClasses.DBUpdate.Delete_NCRENG_File(ncrNo, ncrYear, fileName, uploadType);
                    dgvEngList.Rows.Remove(row);

                    if (isThisRowPreviewed)
                    {
                        ClearPreviewWindow();
                        previewCleared = true;
                    }
                }

                if (previewCleared && string.IsNullOrWhiteSpace(_currentPreviewFileFullPath))
                {
                    DataGridViewRow firstRow = null;
                    foreach (DataGridViewRow r in dgvEngList.Rows)
                    {
                        if (!r.IsNewRow) { firstRow = r; break; }
                    }

                    if (firstRow != null)
                    {
                        dgvEngList.ClearSelection();
                        firstRow.Selected = true;

                        int colIndex = dgvEngList.Columns.Contains("EngFileName")
                            ? dgvEngList.Columns["EngFileName"].Index
                            : 0;

                        dgvEngList.CurrentCell = firstRow.Cells[colIndex];
                        GridSelectionViewEngFile(dgvEngList);
                    }
                    else ClearPreviewWindow();
                }

                statusLabel.Text = "Done";
            }
            catch (Exception ex)
            {
                statusLabel.Text = "Error";
                MessageBox.Show(ex.Message, "Engineering File Delete Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSpecificFileAndRestore(string folder, string rawName, string fileToDelete)
        {
            try
            {
                if (!File.Exists(fileToDelete)) return;

                string basePath = Path.Combine(folder, rawName);
                string baseNoExt = Path.GetFileNameWithoutExtension(rawName);
                string ext = Path.GetExtension(rawName);

                bool TryParseHash(string fn, out int idx)
                {
                    idx = -1;
                    if (string.IsNullOrWhiteSpace(fn)) return false;
                    if (!fn.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) return false;
                    string noExt = Path.GetFileNameWithoutExtension(fn);
                    if (!noExt.StartsWith(baseNoExt + "#", StringComparison.OrdinalIgnoreCase)) return false;
                    string part = noExt.Substring((baseNoExt + "#").Length);
                    return int.TryParse(part, out idx) && idx >= 0;
                }

                string BuildHashPath(int idx) =>
                    Path.Combine(folder, $"{baseNoExt}#{idx}{ext}");

                void SafeMove(string src, string dest)
                {
                    try { File.SetAttributes(src, FileAttributes.Normal); } catch { }
                    try { File.Move(src, dest); }
                    catch
                    {
                        try { File.Copy(src, dest, true); File.Delete(src); } catch { }
                    }
                }

                bool isDeletingBaseFile = false;
                try
                {
                    isDeletingBaseFile = string.Equals(
                        Path.GetFullPath(fileToDelete),
                        Path.GetFullPath(basePath),
                        StringComparison.OrdinalIgnoreCase);
                }
                catch { }

                try { File.SetAttributes(fileToDelete, FileAttributes.Normal); } catch { }
                File.Delete(fileToDelete);

                if (isDeletingBaseFile)
                {
                    // ✅ Base delete → highest hash promote to base
                    // HJ004#0, HJ004#1, HJ004#2, HJ004#3 → HJ004#3 becomes HJ004.pdf
                    var hashes = new List<Tuple<int, string>>();

                    foreach (string f in Directory.GetFiles(
                        folder, $"{baseNoExt}#*{ext}", SearchOption.TopDirectoryOnly))
                    {
                        if (TryParseHash(Path.GetFileName(f), out int idx))
                            hashes.Add(Tuple.Create(idx, f));
                    }

                    if (hashes.Count > 0)
                    {
                        // Highest hash → base
                        var highest = hashes.OrderByDescending(x => x.Item1).First();
                        SafeMove(highest.Item2, basePath);
                    }
                }
                else
                {
                    // ✅ Hash delete → higher hashes renumber down
                    // Delete #2 → #3 becomes #2, #4 becomes #3 etc (no gap)
                    int deletedIdx = -1;
                    TryParseHash(Path.GetFileName(fileToDelete), out deletedIdx);

                    if (deletedIdx >= 0)
                    {
                        // Find all hashes higher than deleted one
                        var higherHashes = new List<Tuple<int, string>>();

                        foreach (string f in Directory.GetFiles(
                            folder, $"{baseNoExt}#*{ext}", SearchOption.TopDirectoryOnly))
                        {
                            if (TryParseHash(Path.GetFileName(f), out int idx) && idx > deletedIdx)
                                higherHashes.Add(Tuple.Create(idx, f));
                        }

                        // ✅ Ascending order sort — lowest first rename (conflict avoid cheyyum)
                        // #3→#2, #4→#3 (if #4 exists)
                        foreach (var h in higherHashes.OrderBy(x => x.Item1))
                        {
                            string newPath = BuildHashPath(h.Item1 - 1);
                            SafeMove(h.Item2, newPath);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"DeleteSpecificFileAndRestore: {ex.Message}");
            }
        }
        private void NormalizeHashSequence(string folder, string rawName)
        {
            string baseNoExt = Path.GetFileNameWithoutExtension(rawName);
            string ext = Path.GetExtension(rawName);

            string BuildHashName(int idx) => $"{baseNoExt}#{idx}{ext}";

            bool TryParseHash(string fn, out int idx)
            {
                idx = -1;
                if (string.IsNullOrWhiteSpace(fn)) return false;
                if (!fn.EndsWith(ext, StringComparison.OrdinalIgnoreCase)) return false;

                string noExt = Path.GetFileNameWithoutExtension(fn);
                if (!noExt.StartsWith(baseNoExt + "#", StringComparison.OrdinalIgnoreCase)) return false;

                string part = noExt.Substring((baseNoExt + "#").Length);
                return int.TryParse(part, out idx) && idx >= 0;
            }

            var hashes = new List<Tuple<int, string>>();

            foreach (string f in Directory.GetFiles(folder, $"{baseNoExt}#*{ext}", SearchOption.TopDirectoryOnly))
            {
                string fn = Path.GetFileName(f);
                if (TryParseHash(fn, out int idx))
                    hashes.Add(Tuple.Create(idx, f));
            }

            hashes = hashes.OrderBy(x => x.Item1).ToList();

            // temp rename to avoid name collision
            var staged = new List<Tuple<string, string>>();
            int expected = 0;

            foreach (var item in hashes)
            {
                string currentPath = item.Item2;
                string finalPath = Path.Combine(folder, BuildHashName(expected));

                if (!string.Equals(
                        Path.GetFullPath(currentPath),
                        Path.GetFullPath(finalPath),
                        StringComparison.OrdinalIgnoreCase))
                {
                    string tempPath = currentPath + ".tmp_" + Guid.NewGuid().ToString("N");

                    try { File.SetAttributes(currentPath, FileAttributes.Normal); } catch { }
                    File.Move(currentPath, tempPath);

                    staged.Add(Tuple.Create(tempPath, finalPath));
                }

                expected++;
            }

            foreach (var item in staged)
            {
                if (File.Exists(item.Item1))
                {
                    try { File.SetAttributes(item.Item1, FileAttributes.Normal); } catch { }
                    File.Move(item.Item1, item.Item2);
                }
            }
        }
        private bool HasExistingEngFiles()
        {
            return dgvEngList.Rows.Cast<DataGridViewRow>().Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));
        }
        private void DeleteAllEngFilesForCurrentNcr()
        {
            int ncrNo = int.Parse(lblNcrNo.Text.Trim());
            int ncrYear = int.Parse(lblNcrYear.Text.Trim());


            try
            {
                string rootFolder = "";

                if (LoadJobAndBuildingFromPhaseId())
                {
                    string phase = "";
                    string phaseId = (lblPhaseId.Text ?? "").Trim().ToUpperInvariant();
                    if (phaseId.Contains("-"))
                        phase = phaseId.Split('-').Last();

                    string revRaw = (lblPhRev.Text ?? "").Trim();
                    string revDigits = new string(revRaw.Where(char.IsDigit).ToArray());
                    string rev = string.IsNullOrWhiteSpace(revDigits) ? "0" : revDigits;

                    string enquiryCode = DBReader.GetTheEnquiryNumber(_jobNo);
                    enquiryCode = (enquiryCode ?? "").Trim();

                    if (!string.IsNullOrWhiteSpace(enquiryCode) &&
                        !string.IsNullOrWhiteSpace(_jobNo) &&
                        !string.IsNullOrWhiteSpace(_buildingNo) &&
                        !string.IsNullOrWhiteSpace(phase))
                    {
                        rootFolder = Path.Combine(Cart.TheEngUploadPath, enquiryCode, _jobNo, _buildingNo, phase, "R" + rev);
                    }
                }

                if (!string.IsNullOrWhiteSpace(rootFolder) && Directory.Exists(rootFolder))
                {
                    try
                    {
                        Directory.Delete(rootFolder, true);
                    }
                    catch
                    {
                        try
                        {
                            foreach (string f in Directory.GetFiles(rootFolder, "*", SearchOption.AllDirectories))
                            {
                                try
                                {
                                    File.SetAttributes(f, FileAttributes.Normal);
                                    File.Delete(f);
                                }
                                catch { }
                            }

                            foreach (string d in Directory.GetDirectories(rootFolder, "*", SearchOption.AllDirectories)
                                                         .OrderByDescending(x => x.Length))
                            {
                                try { Directory.Delete(d, true); } catch { }
                            }

                            try { Directory.Delete(rootFolder, true); } catch { }
                        }
                        catch { }
                    }

                    try { Directory.CreateDirectory(rootFolder); } catch { }
                }
                else
                {
                    foreach (DataGridViewRow row in dgvEngList.Rows)
                    {
                        if (row.IsNewRow) continue;

                        string p = Convert.ToString(row.Cells["EngFilePath"].Value);
                        p = (p ?? "").Trim();

                        if (File.Exists(p))
                        {
                            try { File.Delete(p); } catch { }
                        }
                    }
                }

                var deletedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (DataGridViewRow row in dgvEngList.Rows)
                {
                    if (row.IsNewRow) continue;

                    string fileName = row.Cells["EngFileName"].Value?.ToString()?.Trim();
                    if (string.IsNullOrWhiteSpace(fileName))
                        continue;

                    string uploadType = "";

                    if (dgvEngList.Columns.Contains("UPLOADTYPE"))
                        uploadType = Convert.ToString(row.Cells["UPLOADTYPE"].Value)?.Trim();

                    if (string.IsNullOrWhiteSpace(uploadType))
                    {
                        string p = row.Cells["EngFilePath"].Value?.ToString();
                        p = (p ?? "").Trim();

                        int bar = p.IndexOf('|');
                        if (bar > 0)
                            uploadType = p.Substring(0, bar).Trim();
                        else
                        {
                            try
                            {
                                string dir = File.Exists(p) ? Path.GetDirectoryName(p) : Path.GetDirectoryName(p);
                                if (string.IsNullOrWhiteSpace(dir) && Directory.Exists(p))
                                    dir = p;

                                if (!string.IsNullOrWhiteSpace(dir))
                                    uploadType = new DirectoryInfo(dir).Name.Trim();
                            }
                            catch { uploadType = ""; }
                        }
                    }

                    string key = fileName + "|" + (uploadType ?? "").Trim().ToUpperInvariant();

                    if (deletedKeys.Add(key))
                    {
                        DBClasses.DBUpdate.Delete_NCRENG_File(ncrNo, ncrYear, fileName, uploadType);
                    }
                }

                dgvEngList.Rows.Clear();

                statusLabel.Text = "Existing Engineering files deleted for BOM revision";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error while deleting Engineering files:\n" + ex.Message, "Delete Error", MessageBoxButtons.OK, MessageBoxIcon.Error);

                chkbom.CheckedChanged -= chkbom_CheckedChanged;
                chkbom.Checked = false;
                chkbom.CheckedChanged += chkbom_CheckedChanged;
            }
        }
        #endregion

    #region Email_Flow
        private void SendNcrEmailToEngineer(string ncrNoText, string ncrYearText, bool saveAsDraftOnly)
        {
            try
            {
                string engInitial = "", engineerEmail = "", engineerName = "", engineerGroup = "", managerEmail = "", pmdEmail = "";

                if (!GetTheEmailIDsOf_Eng_Man_PMD_Users(ref engInitial, ref engineerEmail, ref engineerName, ref engineerGroup, ref managerEmail, ref pmdEmail))
                {
                    return;
                }

                string phaseId = lblPhaseId.Text.Trim();
                string phaseRev = lblPhRev.Text.Trim();
                string ncrTitle = lblEmailSub.Text.Trim();
                string currentDate = DateTime.Now.ToString("dd-MMM-yyyy");

                string deptNote = (lbleMailNote != null ? lbleMailNote.Text.Trim() : "");
                string deptLabel;

                if (IsQc)
                    deptLabel = "QC Note";
                else if (IsPPD)
                    deptLabel = "PPD Note";
                else
                    deptLabel = "Department Note";

                string configTo = "";
                string configCc = "";

                Cart.GetNcrRequestEmailIDs(IsQc, IsPPD, ref configTo, ref configCc);

                var oldCursor = this.Cursor;

                this.Cursor = Cursors.WaitCursor;
                btnSend.Enabled = false;
                statusLabel.Text = "Preparing Outlook email...";


                Thread t = new Thread(() =>
                {
                    try
                    {
                        // Assign to email sender
                        APM.emailSender.toMailids = configTo + ";" + engineerEmail;
                        APM.emailSender.ccMailids = pmdEmail + ";" + managerEmail + configCc;

                        APM.emailSender.mailSubject = $"NCR#{ncrYearText}-{ncrNoText}  [{phaseId}, R{phaseRev}]";
                        APM.emailSender.MailHeader = $"NCR#{ncrYearText}-{ncrNoText}";
                        APM.emailSender.IsRevision = false;

                        APM.emailSender.MailRecipient = "Dear All";
                        APM.emailSender.MailBody = "An NCR has been raised and assigned to Engineering for review and action." +
                                                    "<br><br>NCR No:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + ncrYearText + "-" + ncrNoText +
                                                    "<br>Phase ID:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + phaseId +
                                                    "<br>Phase Rev:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + phaseRev +
                                                    "<br>Date of issue:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + currentDate +
                                                    "<br><br>_______________________________________________________________________________ <br>" + deptLabel + ": <br><span style=\"color:red;\">" +
                                                    deptNote +
                                                    "</span><br>_______________________________________________________________________________";


                        APM.emailSender.sendbyOutlook();

                        this.BeginInvoke((Action)(() =>
                        {
                            this.Cursor = oldCursor;
                            btnSend.Enabled = true;
                            statusLabel.Text = "Ready";

                            MessageBox.Show("Email sent to Engineering: [ " + engineerName + " ]",
                                "Email Sent",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }));
                    }
                    catch (Exception ex)
                    {
                        this.BeginInvoke((Action)(() =>
                        {
                            this.Cursor = oldCursor;
                            btnSend.Enabled = true;
                            statusLabel.Text = "Ready";

                            MessageBox.Show("NCR status updated, but email could not be created/sent.\n\n" + ex.Message, "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }));
                    }
                });

                t.IsBackground = true;
                t.SetApartmentState(ApartmentState.STA);
                t.Start();
            }
            catch (Exception ex)
            {
                MessageBox.Show("NCR status updated, but email could not be created/sent.\n\n" + ex.Message, "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        private void SendNcrCompletionEmailToRequester(ref string ncrNoText, bool saveAsDraftOnly)
        {
            try
            {
                int ncrNo = int.Parse(ncrNoText);

                var selectedPairs = new List<System.Tuple<int, int>>();

                if (IsEng)
                    selectedPairs = GetCheckedNcrNumbersFromTree();

                bool hasCurrent = selectedPairs.Any(x => x.Item1 == int.Parse(lblNcrYear.Text.Trim()) && x.Item2 == ncrNo);
                if (!hasCurrent)
                    selectedPairs.Add(System.Tuple.Create(int.Parse(lblNcrYear.Text.Trim()), ncrNo));

                var selectedNcrText = string.Join(", ",
                    selectedPairs
                        .OrderByDescending(x => x.Item1)
                        .ThenByDescending(x => x.Item2)
                        .Select(x => $"{x.Item1}-{x.Item2}")
                );

                ncrNoText = selectedNcrText;


                string requesterAlias = DBClasses.DBReader.GetNcrRequesterAlias(ncrNo);

                if (string.IsNullOrWhiteSpace(requesterAlias))
                {
                    MessageBox.Show("Requester alias not found for NCR No: " + ncrNo, "Requester Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DataTable empDt = DBClasses.DBReader.GetEmployeeDetails(requesterAlias);
                if (empDt == null || empDt.Rows.Count == 0)
                {
                    MessageBox.Show("No active employee found for alias: " + requesterAlias, "Requester Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                DataRow empRow = empDt.Rows[0];
                string requesterEmail = empRow["EmailId"].ToString().Trim();
                string firstName = empRow["FirstName"].ToString().Trim();
                string lastName = empRow["LastName"].ToString().Trim();
                string empName = empRow["EmpName"].ToString().Trim();
                string requesterInitial = Convert.ToString(empRow["EmpInitial"]).Trim();

                string requesterName;
                if (!string.IsNullOrEmpty(firstName) || !string.IsNullOrEmpty(lastName))
                    requesterName = (firstName + " " + lastName).Trim();
                else
                    requesterName = empName;

                if (string.IsNullOrWhiteSpace(requesterEmail))
                {
                    MessageBox.Show("Requester email is empty for alias: " + requesterAlias, "Missing Email", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                string engInitial = "", engineerEmail = "", engineerName = "", engineerGroup = "", managerEmail = "", pmdEmail = "";

                if (!GetTheEmailIDsOf_Eng_Man_PMD_Users(ref engInitial, ref engineerEmail, ref engineerName, ref engineerGroup, ref managerEmail, ref pmdEmail))
                {
                    return;
                }

                string requestedDept = DBClasses.DBReader.GetNcrRequestedDept(ncrNo);
                requestedDept = (requestedDept ?? "").Trim().ToUpper();

                string groupTo = "";
                string groupCc = "";

                Cart.GetEngineerNcrReleaseRecipientsByRegion(engineerGroup, requestedDept, ref groupTo, ref groupCc);

                string phaseId = lblPhaseId.Text.Trim();
                string phaseRev = lblPhRev.Text.Trim();

                string engNote = (lbelEngMailBox != null ? lbelEngMailBox.Text.Trim() : "");

                DateTime issueDateTime = DateTime.Now;
                string issueDateString = issueDateTime.ToString("dd-MMM-yyyy HH:mm:ss, dddd");

                var oldCursor = this.Cursor;
                this.Cursor = Cursors.WaitCursor;
                btnSend.Enabled = false;
                statusLabel.Text = "Preparing Outlook email...";

                Thread t = new Thread(() =>
                {
                    try
                    {
                        string theActionNote = "COMPLETED";

                        APM.emailSender.mailSubject = $"RE: NCR#{selectedNcrText}  [{phaseId}, R{phaseRev}]";

                        APM.emailSender.toMailids = requesterEmail + ";" + groupTo;
                        APM.emailSender.ccMailids = managerEmail + ";" + groupCc;

                        APM.emailSender.mailSubject = $"RE: NCR#{selectedNcrText}  [{phaseId}, R{phaseRev}]";
                        APM.emailSender.MailHeader = $"NCR#{selectedNcrText}";
                        APM.emailSender.IsRevision = false;

                        if (chkbom.Checked || chkIgn.Checked)
                        {
                            APM.emailSender.mailSubject = $"RE: NCR#{selectedNcrText}  [{phaseId}, R{phaseRev}] - REJECTED";
                            theActionNote = "REJECTED";
                        }

                        APM.emailSender.MailRecipient = "Dear All";
                        APM.emailSender.MailBody = $"Engineering has {theActionNote} the action on the NCR#{selectedNcrText}, please refer to NCR system" +
                                                    "<br><br>NCR No(s):&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + selectedNcrText +
                                                    "<br>Phase ID:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + phaseId +
                                                    "<br>Phase Rev:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + phaseRev +
                                                    "<br>Date of issue:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;" + issueDateString +
                                                    "<br><br>_______________________________________________________________________________ <br>Engineering Comments: <br><span style=\"color:red;\">" +
                                                    engNote +
                                                    "</span><br>_______________________________________________________________________________";

                        APM.emailSender.sendbyOutlook();

                        this.BeginInvoke((Action)(() =>
                        {
                            this.Cursor = oldCursor;
                            btnSend.Enabled = true;
                            statusLabel.Text = "Ready";

                            MessageBox.Show($"Email replied to: " + requesterEmail.ToUpper() + " [" +  lbelDept.Text +  "]", $"NCR#{selectedNcrText} Email Sent", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }));
                    }
                    catch (Exception ex)
                    {
                        this.BeginInvoke((Action)(() =>
                        {
                            this.Cursor = oldCursor;
                            btnSend.Enabled = true;
                            statusLabel.Text = "Ready";

                            MessageBox.Show("NCR status updated, but completion email could not be created/sent.\n\n" + ex.Message, "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }));
                    }
                });

                t.IsBackground = true;
                t.SetApartmentState(ApartmentState.STA);
                t.Start();

            }
            catch (Exception ex)
            {
                MessageBox.Show("NCR status updated, but completion email could not be created/sent.\n\n" + ex.Message, "Email Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        private bool GetTheEmailIDsOf_Eng_Man_PMD_Users(ref string engInitial, ref string engineerEmail, ref string engineerName, ref string engineerGroup, ref string theReportingTeam, ref string pmdEmail)
        {
            string rawEngText = lblDet.Text.Trim();

            if (string.IsNullOrWhiteSpace(rawEngText))
            {
                MessageBox.Show("Engineer initial is not specified. Email cannot be created.", "Missing Engineer Initial", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            char[] separators = { ' ', ':', '-', '(', '[' };
            string[] tokens = rawEngText.Split(separators, StringSplitOptions.RemoveEmptyEntries);

            if (tokens.Length == 0)
            {
                MessageBox.Show("Unable to read engineer initial from: " + rawEngText, "Engineer Initial Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            engInitial = tokens[0].Trim();
            engineerGroup = tokens[1].Trim();
            DataTable engDt = DBClasses.DBReader.GetTheEmpDetails(engInitial);
            if (engDt == null || engDt.Rows.Count == 0)
            {
                MessageBox.Show("No active employee found for engineer initial: " + engInitial, "Engineer Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            DataRow engRow = engDt.Rows[0];
            engineerEmail = Convert.ToString(engRow["EmailId"]).Trim();
            engineerName = Convert.ToString(engRow["EmpName"]).Trim();
            if (string.IsNullOrWhiteSpace(engineerEmail))
            {
                MessageBox.Show("Engineer email is empty for initial: " + engInitial, "Engineer Email Not Found", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }


            theReportingTeam = "";
            //string theReportingTeam = "";

            DataTable mgrDt = DBClasses.DBReader.GetTheEmpReporting(engineerGroup);
            if (mgrDt != null && mgrDt.Rows.Count > 0)
            {
                foreach (DataRow row in mgrDt.Rows)
                {
                    theReportingTeam = Convert.ToString(row["EmailId"]).Trim() + ";" + theReportingTeam;
                }
            }

            string rawPmdText = (lblPMDEng != null ? lblPMDEng.Text.Trim() : string.Empty);
            string pmdInitial = string.Empty;
            pmdEmail = string.Empty;

            if (!string.IsNullOrWhiteSpace(rawPmdText))
            {
                string[] pmdTokens = rawPmdText.Split(separators, StringSplitOptions.RemoveEmptyEntries);
                if (pmdTokens.Length > 0)
                {
                    pmdInitial = pmdTokens[0].Trim();
                }
            }

            if (!string.IsNullOrWhiteSpace(pmdInitial))
            {
                DataTable pmdengDt = DBClasses.DBReader.GetTheEmpDetails(pmdInitial);

                DataRow pmdRow = pmdengDt.Rows[0];
                pmdEmail = Convert.ToString(pmdRow["EmailId"]).Trim();
            }

            return true;
        }

        #endregion

    #region Utility_Helpers
        private string BuildLinkedNcrInfoNote(int mainNcrNo)
        {
            return $"Engineering response and files are attached to NCR {mainNcrNo}. " + $"Please refer to NCR {mainNcrNo} for details.";
        }
        #endregion

    #region Cleanup_And_FormClosed
        private void NCRSys_FormClosed(object sender, FormClosedEventArgs e)
        {
            string[] queries = new string[0];

            if (DBUpdate.Delete_AllUnusedNCRNo(ref queries))
            {
                DBClasses.SqlServerDB.ExecuteTheQuery1(queries);
            }
        }

        #endregion
        private void dgvPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }
        private void kryptonButton2_Click(object sender, EventArgs e)
        {
            ADDtheSelectedPhaseIds();
        }
        private void tsmAdd_Click(object sender, EventArgs e)
        {
            ADDtheSelectedPhaseIds();
        }

        private void dgvPhaseData_CellMouseDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (rbPhaseID.Checked)
            {
                ADDtheSelectedPhaseIds();
            }
            else
            {
                // In NCR mode (Pending/Completed NCR list) do nothing on double-click
            }
        }
        private void ADDtheSelectedPhaseIds()
        {
            if (dgvPhaseData.SelectedRows.Count > 0)
            {
                statusLabel.Text = "Adding";

                for (int i = 0; i < dgvPhaseData.SelectedRows.Count; i++)
                {

                    if (!dgvPhaseData.Columns.Contains("PMDEngName"))
                        continue;

                    var cell = dgvPhaseData.SelectedRows[i].Cells["PMDEngName"].Value;
                    string cellText = cell == null ? string.Empty : cell.ToString();

                    if (cellText != "Selected")
                    {
                    }
                }

                statusLabel.Text = "Done";
            }
        }
        private void dgvSelectedPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
        }

        private void lblReleaseRevNote_TextChanged(object sender, EventArgs e)
        {

        }
        private void dgvPhaseData_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            errorProvider1.SetError(kgb3, "");

            if (IsDataLoading) return;
            if (e.RowIndex < 0) return;
            if (lbelEngMailBox != null)
                lbelEngMailBox.Text = string.Empty;

            DataGridViewRow row = dgvPhaseData.Rows[e.RowIndex];
            lblEmailSub.Text = "";

            string phaseId = "";
            string phaseRev = "";

            int theNcrNo = 0;
            int theNcrYr = 0;

            string theNote = "";

            string currentDeptStatus = "";
            if (dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
            {
                currentDeptStatus = Convert.ToString(row.Cells["DEPARTMENT_STATUS"].Value);
            }
            currentDeptStatus = (currentDeptStatus ?? "").Trim().ToUpperInvariant();

            if (dgvPhaseData.Columns.Contains("TASKID") && dgvPhaseData.Columns.Contains("TASKREVISION"))
            {
                phaseId = Convert.ToString(row.Cells["TASKID"].Value);
                phaseRev = Convert.ToString(row.Cells["TASKREVISION"].Value);

                lblPMDEng.Text = Convert.ToString(row.Cells["PMDEngName"].Value);
                lblDet.Text = Convert.ToString(row.Cells["Det"].Value) + " : " +
                              Convert.ToString(row.Cells["DetGrp"].Value);
                lblChk.Text = Convert.ToString(row.Cells["Chk"].Value) + " : " +
                              Convert.ToString(row.Cells["ChkGrp"].Value);


                if (rbPhaseID.Checked && (IsQc || IsPPD))
                {
                    int foundNcrNo = 0;
                    int foundNcrYear = 0;

                    string foundNote = "";
                    string foundStatus = "";

                    string[] tryStatuses = IsQc
                        ? new[] { "QPN" }
                        : new[] { "PPN" };

                    foreach (string sts in tryStatuses)
                    {
                        int tmpNo = 0;
                        int tmpYr = 0;

                        string tmpNote = "";

                        if (DBClasses.DBReader.CheckNCRData(phaseId, phaseRev, sts, ref tmpNo, ref tmpYr, ref tmpNote))
                        {
                            foundNcrNo = tmpNo;
                            foundNcrYear = tmpYr;
                            foundNote = tmpNote;
                            foundStatus = sts;
                            break;
                        }
                    }

                    if (foundNcrNo > 0)
                    {
                        theNcrNo = foundNcrNo;
                        theNcrYr = foundNcrYear;
                        theNote = foundNote;

                        lblNcrNo.Text = foundNcrNo.ToString();
                        lblNcrYear.Text = foundNcrYear.ToString();
                        lbleMailNote.Text = foundNote;

                        currentDeptStatus = (foundStatus ?? "").Trim().ToUpperInvariant();
                    }
                    else
                    {
                        lblNcrNo.Text = "????";
                        lblNcrYear.Text = "??";
                        lbleMailNote.Text = "";
                        theNcrNo = 0;
                        theNcrYr = 0;
                        dgvFASnewList.Rows.Clear();
                    }



                    if (lbelEngMailBox != null) lbelEngMailBox.Text = "";
                    chkbom.Checked = false;
                    chkIgn.Checked = false;

                    if (btnDelete != null)
                    {
                        bool allowedRole = rbPhaseID.Checked && (IsQc || IsPPD);

                        bool hasRealNcr = !string.IsNullOrWhiteSpace(lblNcrNo.Text) && lblNcrNo.Text != "????";

                        bool isCompletedForThisRole =
                            (IsQc && currentDeptStatus == "QPC") ||
                            (IsPPD && currentDeptStatus == "PPC");

                        bool noDeleteStatus =
                            currentDeptStatus == "QRQ" || currentDeptStatus == "PRQ" ||
                            currentDeptStatus == "QEC" || currentDeptStatus == "PEC" ||
                            currentDeptStatus == "QPC" || currentDeptStatus == "PPC";

                        btnDelete.Visible = allowedRole && !noDeleteStatus;
                        btnDelete.Enabled = btnDelete.Visible && allowedRole && hasRealNcr && !isCompletedForThisRole && IsAddEditClicked;

                    }
                }
                else
                {
                    lblNcrNo.Text = "????";
                    lblNcrYear.Text = "??";
                    lbleMailNote.Text = "";
                }
            }
            else if (dgvPhaseData.Columns.Contains("PHASEID") && dgvPhaseData.Columns.Contains("PHASEREV"))
            {
                phaseId = Convert.ToString(row.Cells["PHASEID"].Value);
                phaseRev = Convert.ToString(row.Cells["PHASEREV"].Value);

                DataTable dtPhase = DBClasses.DBReader.GetAllEngReleasedPhaseData_NCR(phaseId);
                if (dgvPhaseData.Columns.Contains("REQUESTEDDEPT") && lbelDept != null)
                {
                    string requestedDept = Convert.ToString(row.Cells["REQUESTEDDEPT"].Value);
                    lbelDept.Text = requestedDept;
                }
                else if (lbelDept != null)
                {
                    lbelDept.Text = "";
                }
                if (dtPhase.Rows.Count > 0)
                {
                    DataRow r = dtPhase.Rows[0];
                    lblPMDEng.Text = Convert.ToString(r["PMDEngName"]);
                    lblDet.Text = Convert.ToString(r["Det"]) + " : " + Convert.ToString(r["DetGrp"]);
                    lblChk.Text = Convert.ToString(r["Chk"]) + " : " + Convert.ToString(r["ChkGrp"]);
                }
                else
                {
                    lblPMDEng.Text = "";
                    lblDet.Text = "";
                    lblChk.Text = "";
                }

                if (dgvPhaseData.Columns.Contains("NCRNO"))
                {

                    lblNcrNo.Text = Convert.ToString(row.Cells["NCRNO"].Value);
                    lblNcrYear.Text = Convert.ToString(row.Cells["NCRYear"].Value);

                    int.TryParse(Convert.ToString(row.Cells["NCRNO"].Value), out theNcrNo);
                    int.TryParse(Convert.ToString(row.Cells["NCRYear"].Value), out theNcrYr);

                    if (dgvPhaseData.Columns.Contains("NCREMAILNOTE"))
                    {
                        theNote = Convert.ToString(row.Cells["NCREMAILNOTE"].Value);
                        lbleMailNote.Text = theNote;
                    }
                    if (dgvPhaseData.Columns.Contains("ENGEMAILNOTE"))
                    {
                        string engNote = Convert.ToString(row.Cells["ENGEMAILNOTE"].Value);
                        lbelEngMailBox.Text = engNote;
                    }
                    else
                    {
                        lbelEngMailBox.Text = "";
                    }
                    if (dgvPhaseData.Columns.Contains("ISBOMREVISION"))
                    {
                        object bomValue = row.Cells["ISBOMREVISION"].Value;
                        bool bomChecked = false;

                        if (bomValue != null && bomValue != DBNull.Value)
                        {
                            if (bomValue is bool)
                            {
                                bomChecked = (bool)bomValue;
                            }
                            else if (bomValue is int)
                            {
                                bomChecked = ((int)bomValue) != 0;
                            }
                            else
                            {
                                bool.TryParse(bomValue.ToString(), out bomChecked);
                                if (!bomChecked && bomValue.ToString() == "1")
                                    bomChecked = true;
                            }
                        }

                        chkbom.Checked = bomChecked;

                        if (Convert.ToBoolean(bomChecked))
                            errorProvider1.SetError(kgb3, "BOM REVISION");
                    }
                    else
                    {
                        chkbom.Checked = false;
                    }

                    if (dgvPhaseData.Columns.Contains("ISREJECTED"))
                    {
                        object rejValue = row.Cells["ISREJECTED"].Value;
                        bool isRejected = false;

                        if (rejValue != null && rejValue != DBNull.Value)
                        {
                            if (rejValue is bool)
                            {
                                isRejected = (bool)rejValue;
                            }
                            else if (rejValue is int)
                            {
                                isRejected = ((int)rejValue) != 0;
                            }
                            else
                            {
                                bool.TryParse(rejValue.ToString(), out isRejected);
                                if (!isRejected && rejValue.ToString() == "1")
                                    isRejected = true;
                            }
                        }

                        chkIgn.Checked = isRejected;

                        if (Convert.ToBoolean(isRejected))
                            errorProvider1.SetError(kgb3, "ENGG REJECTED");
                    }
                    else
                    {
                        chkIgn.Checked = false;
                    }

                    if (btnDelete != null)
                    {
                        bool allowedRole = rbPhaseID.Checked && (IsQc || IsPPD);

                        bool hasRealNcr = int.TryParse(lblNcrNo.Text.Trim(), out int _);

                        bool isCompletedForThisRole =
                            (IsQc && currentDeptStatus == "QPC") ||
                            (IsPPD && currentDeptStatus == "PPC");

                        bool noDeleteStatus =
                            currentDeptStatus == "QRQ" || currentDeptStatus == "PRQ" ||
                            currentDeptStatus == "QEC" || currentDeptStatus == "PEC" ||
                            currentDeptStatus == "QPC" || currentDeptStatus == "PPC";

                        btnDelete.Visible = allowedRole && !noDeleteStatus;

                        btnDelete.Enabled = btnDelete.Visible && allowedRole && hasRealNcr && !isCompletedForThisRole;
                    }
                }
            }

            lblPhaseId.Text = phaseId;
            lblPhRev.Text = phaseRev;

            if (!string.IsNullOrEmpty(phaseId) && !string.IsNullOrEmpty(phaseRev))
            {
                lblEmailSub.Text = "NCR : " + phaseId + ", R" + phaseRev + " [Engineering Verification Required]";
            }

            if (theNcrNo > 0)
            {
                // QC files
                DataTable theFasFiles = DBClasses.DBReader.CheckNCRFASData(theNcrNo, theNcrYr);
                dgvFASnewList.Rows.Clear();
                foreach (DataRow r in theFasFiles.Rows)
                {
                    dgvFASnewList.Rows.Add();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["NCRNo"].Value = r["NCRNO"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["NCRYear"].Value = r["NCRYear"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["FileName"].Value = r["FILENAME"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["NcrFilePath"].Value = r["NCRFILEPATH"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["TransFilePath"].Value = r["DESFILEPATH"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["UploadedBy"].Value = r["UploadedBy"].ToString();
                    dgvFASnewList.Rows[dgvFASnewList.Rows.Count - 1].Cells["UploadedOn"].Value = r["UploadedOn"].ToString();
                }
                dgvFASnewList.ClearSelection();

                // Eng files
                DataTable theEngFiles = DBClasses.DBReader.CheckNCRENGFASData(theNcrNo, theNcrYr);
                dgvEngList.Rows.Clear();
                foreach (DataRow r in theEngFiles.Rows)
                {
                    object uploadedOnVal = r["UploadedOn"];
                    string uploadedOnStr = "";

                    if (uploadedOnVal != null && uploadedOnVal != DBNull.Value)
                    {
                        if (uploadedOnVal is DateTime dt)
                            uploadedOnStr = dt.ToString("yyyy-MM-dd HH:mm:ss.fff");
                        else
                            uploadedOnStr = uploadedOnVal.ToString();
                    }

                    dgvEngList.Rows.Add();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["NCRNo1"].Value = r["NCRNO"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["EngNCRYear"].Value = r["NCRYear"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["EngFileName"].Value = r["ENGFILENAME"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["EngFilePath"].Value = r["ENGFILEPATH"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["UPLOADTYPE"].Value = r["UPLOADTYPE"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["EnUploadedBy"].Value = r["UploadedBy"].ToString();
                    dgvEngList.Rows[dgvEngList.Rows.Count - 1].Cells["EnUploadedOn"].Value = uploadedOnStr;
                }
                dgvEngList.ClearSelection();
            }
            else
            {
                dgvFASnewList.Rows.Clear();
                dgvEngList.Rows.Clear();
            }

            bool isSentToEng = (currentDeptStatus == "QRQ" || currentDeptStatus == "PRQ");
            bool isEngReturn = (currentDeptStatus == "QEC" || currentDeptStatus == "PEC");
            bool isCompleted = (currentDeptStatus == "QPC" || currentDeptStatus == "PPC");


            if (IsEng)
            {
                bool lockEngFlags = (isEngReturn || isCompleted);

                if (chkbom != null)
                    chkbom.Enabled = !lockEngFlags;

                if (chkIgn != null)
                    chkIgn.Enabled = !lockEngFlags;
            }

            if (btnDelete != null && (isSentToEng || isEngReturn || isCompleted))
            {
                btnDelete.Enabled = false;
                btnDelete.Visible = false;
            }

            if (IsEng)
            {
                if (currentDeptStatus == "QEC" || currentDeptStatus == "PEC")
                {
                    btnEngAttach.Enabled = false;
                    btnEngAttach.Visible = true;

                    if (lbelEngMailBox != null)
                        lbelEngMailBox.Enabled = false;
                }
                else
                {
                    btnEngAttach.Visible = true;
                    btnEngAttach.Enabled = true;

                    if (lbelEngMailBox != null)
                        lbelEngMailBox.Enabled = true;
                }
                this.BeginInvoke((Action)(() =>
                {
                    UpdateEngUploadTypeControl();
                }));
            }

            if (IsEng)
            {
                string selectedPhaseId = lblPhaseId.Text.Trim();
                LoadEngineerTreeView(selectedPhaseId, currentDeptStatus);
            }

            if (btnSend != null)
            {
                btnSend.Text = "Send";
            }

            if ((IsQc || IsPPD) && btnNcrAttach != null)
            {
                if (currentDeptStatus == "QEC" || currentDeptStatus == "PEC" ||
                    currentDeptStatus == "QPC" || currentDeptStatus == "PPC")
                {
                    btnNcrAttach.Enabled = false;

                    if (currentDeptStatus == "QEC" || currentDeptStatus == "PEC")
                        statusLabel.Text = "ENG completed this NCR; NCR attachments cannot be modified.";
                    else
                        statusLabel.Text = "This NCR is completed (" + currentDeptStatus + "); attachments cannot be modified.";
                }
                else
                {
                    btnNcrAttach.Enabled = true;
                }
            }

            if (isCompleted)
            {
                if (btnAdd != null) btnAdd.Enabled = false;
                if (btnSend != null) btnSend.Enabled = false;

                if (btnNcrAttach != null) btnNcrAttach.Enabled = false;
                if (btnEngAttach != null) btnEngAttach.Enabled = false;

                if (lbleMailNote != null) lbleMailNote.Enabled = false;
                if (lbelEngMailBox != null) lbelEngMailBox.Enabled = false;

                if (kgb1 != null) kgb1.Enabled = true;
                if (kgb2 != null) kgb2.Enabled = true;
                if (kgb3 != null) kgb3.Enabled = true;
                if (kgb4 != null) kgb4.Enabled = true;

                bool hasNcrFiles = dgvFASnewList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

                bool hasEngFiles = dgvEngList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));

                if (btnNcrDownload != null)
                {
                    btnNcrDownload.Visible = true;
                    btnNcrDownload.Parent.Enabled = true;
                    btnNcrDownload.Enabled = hasNcrFiles;
                }

                if (btnEngDownload != null)
                {
                    btnEngDownload.Visible = true;
                    btnEngDownload.Parent.Enabled = true;
                    btnEngDownload.Enabled = hasEngFiles;
                }

                statusLabel.Text = "Downloads available for completed NCR (" + currentDeptStatus + ")";
            }

            if (IsEng && isEngReturn)
            {
                if (btnAdd != null) btnAdd.Enabled = false;
                if (btnSend != null) btnSend.Enabled = false;

                if (btnNcrAttach != null) btnNcrAttach.Enabled = false;
                if (btnEngAttach != null) btnEngAttach.Enabled = false;

                if (lbleMailNote != null) lbleMailNote.Enabled = false;
                if (lbelEngMailBox != null) lbelEngMailBox.Enabled = false;

                if (kgb1 != null) kgb1.Enabled = true;
                if (kgb2 != null) kgb2.Enabled = true;
                if (kgb3 != null) kgb3.Enabled = true;
                if (kgb4 != null) kgb4.Enabled = true;

                bool hasNcrFiles = dgvFASnewList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

                bool hasEngFiles = dgvEngList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));

                if (btnNcrDownload != null)
                {
                    btnNcrDownload.Visible = true;
                    if (btnNcrDownload.Parent != null) btnNcrDownload.Parent.Enabled = true;
                    btnNcrDownload.Enabled = hasNcrFiles;
                }

                if (btnEngDownload != null)
                {
                    btnEngDownload.Visible = true;
                    if (btnEngDownload.Parent != null) btnEngDownload.Parent.Enabled = true;
                    btnEngDownload.Enabled = hasEngFiles;
                }

                statusLabel.Text = "Downloads available (Engineering completed NCR: " + currentDeptStatus + ")";
            }


            if ((IsQc || IsPPD) && isSentToEng)
            {
                if (btnAdd != null) btnAdd.Enabled = false;
                if (btnSend != null) btnSend.Enabled = false;

                if (btnDelete != null)
                {
                    btnDelete.Enabled = false; if (btnDelete.Parent != null)
                    btnDelete.Visible = false;
                }

                if (btnNcrAttach != null) btnNcrAttach.Enabled = false;
                if (lbleMailNote != null) lbleMailNote.Enabled = false;

                if (kgb1 != null) kgb1.Enabled = true;
                if (kgb2 != null) kgb2.Enabled = true;
                if (kgb3 != null) kgb3.Enabled = true;
                if (kgb4 != null) kgb4.Enabled = true;

                if (btnNcrDownload != null)
                {
                    btnNcrDownload.Visible = true;
                    btnNcrDownload.Parent.Enabled = true;
                    btnNcrDownload.Enabled = true;
                }

                if (btnEngDownload != null)
                {
                    bool hasEngFiles = dgvEngList.Rows.Cast<DataGridViewRow>()
                        .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));

                    btnEngDownload.Visible = true;
                    btnEngDownload.Parent.Enabled = true;
                    btnEngDownload.Enabled = hasEngFiles;
                }
            }

            if ((IsQc || IsPPD) && isEngReturn)
            {
                if (btnAdd != null) btnAdd.Enabled = false;
                if (btnSend != null) btnSend.Enabled = false;

                if (btnDelete != null)
                {
                    btnDelete.Enabled = false;
                    btnDelete.Visible = false;
                }

                if (btnNcrAttach != null) btnNcrAttach.Enabled = false;
                if (lbleMailNote != null) lbleMailNote.Enabled = false;

                if (kgb1 != null) kgb1.Enabled = true;
                if (kgb2 != null) kgb2.Enabled = true;
                if (kgb3 != null) kgb3.Enabled = true;
                if (kgb4 != null) kgb4.Enabled = true;

                bool hasNcrFiles = dgvFASnewList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

                bool hasEngFilesNow = dgvEngList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));

                if (btnNcrDownload != null)
                {
                    btnNcrDownload.Visible = true;
                    if (btnNcrDownload.Parent != null) btnNcrDownload.Parent.Enabled = true;
                    btnNcrDownload.Enabled = hasNcrFiles;
                }

                if (btnEngDownload != null)
                {
                    btnEngDownload.Visible = true;
                    if (btnEngDownload.Parent != null) btnEngDownload.Parent.Enabled = true;
                    btnEngDownload.Enabled = hasEngFilesNow;  
                }

                statusLabel.Text = "Engineering returned NCR (" + currentDeptStatus + ") - Downloads available.";
            }
            if ((IsQc || IsPPD) && rbNCR.Checked)
            {
                bool allowNcrDownload = (isEngReturn || isCompleted || isSentToEng);
                bool allowEngDownload = (isEngReturn || isCompleted);

                bool hasNcrFiles = dgvFASnewList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["FileName"].Value)));

                bool hasEngFilesNow = dgvEngList.Rows.Cast<DataGridViewRow>()
                    .Any(r => !r.IsNewRow && !string.IsNullOrWhiteSpace(Convert.ToString(r.Cells["EngFileName"].Value)));

                if (btnNcrDownload != null)
                {
                    btnNcrDownload.Visible = true;
                    if (btnNcrDownload.Parent != null) btnNcrDownload.Parent.Enabled = true;
                    btnNcrDownload.Enabled = allowNcrDownload && hasNcrFiles;
                }

                if (btnEngDownload != null)
                {
                    btnEngDownload.Visible = true;
                    if (btnEngDownload.Parent != null) btnEngDownload.Parent.Enabled = true;

                    btnEngDownload.Enabled = allowEngDownload && hasEngFilesNow;
                }
            }

        }
        private void dgvEngList_SelectionChanged(object sender, EventArgs e)
        {
            FileLocationPath = string.Empty;
            statusfolderloc.Visible = false;

            statusLabel.Text = string.Empty;
        }
        private void chkbom_CheckedChanged(object sender, EventArgs e)
        {
            if (!IsEng) return;
            if (lbelEngMailBox == null) return;

            var rtb = lbelEngMailBox as RichTextBox;

            string currentStatus = "";
            if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
            currentStatus = (currentStatus ?? "").Trim().ToUpperInvariant();

            bool lockAttach = (currentStatus == "QEC" || currentStatus == "PEC" || currentStatus == "QPC" || currentStatus == "PPC");

            if (chkbom.Checked)
            {
                if (chkIgn != null && chkIgn.Checked)
                {
                    chkIgn.CheckedChanged -= chkIgn_CheckedChanged;
                    chkIgn.Checked = false;
                    chkIgn.CheckedChanged += chkIgn_CheckedChanged;
                }

                if (!lockAttach && HasExistingEngFiles())
                {
                    DialogResult dr = MessageBox.Show(
                        "Engineering files already exist.\n\nDo you want to delete existing Engineering files?",
                        "BOM Revision Confirmation",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning
                    );

                    if (dr == DialogResult.No)
                    {
                        chkbom.CheckedChanged -= chkbom_CheckedChanged;
                        chkbom.Checked = false;
                        chkbom.CheckedChanged += chkbom_CheckedChanged;
                        return;
                    }

                    DeleteAllEngFilesForCurrentNcr();
                }

                if (chkIgn != null) chkIgn.Enabled = false;

                if (btnEngAttach != null)
                    btnEngAttach.Enabled = !lockAttach;   

                if (rtb != null)
                {
                    if (!rtb.Text.Contains(BomAutoText))
                    {
                        if (rtb.TextLength > 0) rtb.AppendText(Environment.NewLine);

                        int start = rtb.TextLength;
                        rtb.SelectionStart = start;
                        rtb.SelectionLength = 0;
                        rtb.SelectionColor = Color.Red;
                        rtb.AppendText(BomAutoText);
                        rtb.SelectionStart = rtb.TextLength;
                        rtb.SelectionLength = 0;
                        rtb.SelectionColor = Color.Black;
                    }

                    rtb.Focus();
                    rtb.ScrollToCaret();
                }
                else
                {
                    if (!lbelEngMailBox.Text.Contains(BomAutoText))
                    {
                        if (lbelEngMailBox.TextLength > 0)
                            lbelEngMailBox.Text += Environment.NewLine;

                        lbelEngMailBox.Text += BomAutoText;
                    }
                }
            }
            else
            {
                if (chkIgn != null) chkIgn.Enabled = true;

                if (btnEngAttach != null)
                    btnEngAttach.Enabled = !lockAttach && !(chkIgn?.Checked ?? false);

                if (rtb != null)
                {
                    int idx = rtb.Text.IndexOf(BomAutoText);
                    if (idx >= 0)
                    {
                        rtb.Select(idx, BomAutoText.Length);
                        rtb.SelectedText = "";
                    }
                    rtb.SelectionStart = rtb.TextLength;
                    rtb.SelectionLength = 0;
                    rtb.SelectionColor = Color.Black;
                }
                else
                {
                    if (!string.IsNullOrEmpty(lbelEngMailBox.Text))
                        lbelEngMailBox.Text = lbelEngMailBox.Text.Replace(BomAutoText, "").Trim();
                }
            }


            UpdateEngUploadTypeControl();
        }
        private void chkIgn_CheckedChanged(object sender, EventArgs e)
        {
            if (!IsEng)
                return;

            if (btnEngAttach != null)
            {
                if (chkIgn.Checked)
                {
                    chkbom.Enabled = false;
                    btnEngAttach.Enabled = false;
                }
                else
                {
                    chkbom.Enabled = true;

                    string currentStatus = "";

                    if (dgvPhaseData.CurrentRow != null && dgvPhaseData.Columns.Contains("DEPARTMENT_STATUS"))
                    {
                        currentStatus = Convert.ToString(dgvPhaseData.CurrentRow.Cells["DEPARTMENT_STATUS"].Value);
                    }

                    if (currentStatus != "QEC" && currentStatus != "PEC")
                    {
                        btnEngAttach.Enabled = true;
                    }
                }
            }

            if (lbelEngMailBox != null)
            {
                lbelEngMailBox.Enabled = true;

                if (chkIgn.Checked)
                {
                    lbelEngMailBox.Focus();
                }
            }
            UpdateEngUploadTypeControl();
        }
        private void dgvPhaseData_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
                return;

            var col = dgvPhaseData.Columns[e.ColumnIndex];
            if (col == null)
                return;

            if (col.Name == "ENG_DOWNLOAD")
            {
                object val1 = dgvPhaseData.Rows[e.RowIndex].Cells["ISREJECTED"].Value;
                object val2 = dgvPhaseData.Rows[e.RowIndex].Cells["ISBOMREVISION"].Value;
                if (Convert.ToBoolean(val1))
                {
                    MessageBox.Show("! Engg REJECTED this NCR", "REJECTED", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (Convert.ToBoolean(val2))
                {
                    MessageBox.Show("! Engg will issue it in a BOM Revision","BOM Revision", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    var cellValue = dgvPhaseData.Rows[e.RowIndex].Cells[e.ColumnIndex].Value;
                    if (cellValue == null || cellValue == DBNull.Value)
                        return;

                    if (dgvPhaseData.CurrentCell == null || dgvPhaseData.CurrentCell.RowIndex != e.RowIndex)
                    {
                        int anyColIndex = 0;
                        for (int i = 0; i < dgvPhaseData.Columns.Count; i++)
                        {
                            if (dgvPhaseData.Columns[i].Visible)
                            {
                                anyColIndex = i;
                                break;
                            }
                        }

                        dgvPhaseData.CurrentCell = dgvPhaseData.Rows[e.RowIndex].Cells[anyColIndex];
                    }

                    btnEngDownload_Click(btnEngDownload, EventArgs.Empty);

                    MessageBox.Show("All Files downloaded successfully.", "Download", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        private void dgvPhaseData_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            // Ensure highlight redraw after rebinding
            if (IsAddEditClicked && !string.IsNullOrWhiteSpace(_highlightPhaseId))
                dgvPhaseData.Invalidate();
        }
        private void dgvPhaseData_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            if (!IsAddEditClicked) return;

            var row = dgvPhaseData.Rows[e.RowIndex];

            if (_highlightNcrNo.HasValue && dgvPhaseData.Columns.Contains("NCRNO"))
            {
                int rowNcr;
                if (!int.TryParse(Convert.ToString(row.Cells["NCRNO"].Value), out rowNcr))
                    return;

                if (rowNcr != _highlightNcrNo.Value)
                    return;
            }
            else
            {
                string pid = "";
                string prev = "";

                if (dgvPhaseData.Columns.Contains("TASKID"))
                    pid = Convert.ToString(row.Cells["TASKID"].Value);
                else if (dgvPhaseData.Columns.Contains("PHASEID"))
                    pid = Convert.ToString(row.Cells["PHASEID"].Value);

                if (dgvPhaseData.Columns.Contains("TASKREVISION"))
                    prev = Convert.ToString(row.Cells["TASKREVISION"].Value);
                else if (dgvPhaseData.Columns.Contains("PHASEREV"))
                    prev = Convert.ToString(row.Cells["PHASEREV"].Value);

                pid = (pid ?? "").Trim();
                prev = (prev ?? "").Trim();

                if (!pid.Equals((_highlightPhaseId ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return;
                if (!prev.Equals((_highlightPhaseRev ?? "").Trim(), StringComparison.OrdinalIgnoreCase)) return;
            }

            e.Handled = true;

            using (var b = new SolidBrush(Color.LavenderBlush))
                e.Graphics.FillRectangle(b, e.CellBounds);

            e.Paint(e.CellBounds, DataGridViewPaintParts.Border | DataGridViewPaintParts.ContentForeground);
        }
        private HashSet<string> GetExistingNcrFasFiles(int ncrNo, int ncrYear)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                DataTable dt = DBClasses.DBReader.CheckNCRFASData(ncrNo, ncrYear);
                if (dt == null) return set;

                foreach (DataRow r in dt.Rows)
                {
                    string fn = Convert.ToString(r["FILENAME"])?.Trim();
                    if (!string.IsNullOrWhiteSpace(fn))
                        set.Add(fn);
                }
            }
            catch
            {
                /* keep silent - do not break save */
            }

            return set;
        }
        private HashSet<string> GetExistingEngFiles(int ncrNo, int ncrYearText)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                DataTable dt = DBClasses.DBReader.CheckNCRENGFASData(ncrNo, ncrYearText);
                if (dt == null) return set;

                bool hasUploadTypeCol = dt.Columns.Contains("UPLOADTYPE");

                foreach (DataRow r in dt.Rows)
                {
                    string fn = Convert.ToString(r["ENGFILENAME"])?.Trim();
                    if (string.IsNullOrWhiteSpace(fn))
                        continue;

                    string ut = "";
                    if (hasUploadTypeCol)
                        ut = Convert.ToString(r["UPLOADTYPE"])?.Trim();

                    if (string.IsNullOrWhiteSpace(ut))
                    {
                        string p = Convert.ToString(r["ENGFILEPATH"])?.Trim();

                        int bar = string.IsNullOrWhiteSpace(p) ? -1 : p.IndexOf('|');
                        if (bar > 0)
                            ut = p.Substring(0, bar).Trim();
                        else
                        {
                            try
                            {
                                string dir = File.Exists(p) ? Path.GetDirectoryName(p) : Path.GetDirectoryName(p);
                                if (string.IsNullOrWhiteSpace(dir) && Directory.Exists(p))
                                    dir = p;

                                if (!string.IsNullOrWhiteSpace(dir))
                                    ut = new DirectoryInfo(dir).Name.Trim();
                            }
                            catch { ut = ""; }
                        }
                    }

                    string key = fn + "|" + (ut ?? "").Trim().ToUpperInvariant();
                    set.Add(key);
                }
            }
            catch
            {
                // keep silent
            }

            return set;
        }
        private void GridSelectionViewEngFile(KryptonDataGridView thegrv)
        {
            if (thegrv.SelectedRows.Count > 0)
            {
                DataGridViewRow theRow = thegrv.SelectedRows[0];

                string fileuploadedby = Convert.ToString(theRow.Cells["EnUploadedBy"].Value);
                string fileName = Convert.ToString(theRow.Cells["EngFileName"].Value);
                string savedPath = Convert.ToString(theRow.Cells["EngFilePath"].Value);
                string uploadedOn = Convert.ToString(theRow.Cells["EnUploadedOn"].Value)?.Trim();

                kgbPreview.Text = "Preview - Engg File:      Uploaded By:" + fileuploadedby;

                if (!string.IsNullOrWhiteSpace(fileName))
                {
                    _currentPreviewFileName = fileName.Trim();
                    _currentPreviewFileFullPath = (savedPath ?? "").Trim();
                }
                else
                {
                    _currentPreviewFileName = "";
                    _currentPreviewFileFullPath = "";
                    ClearPreviewWindow();
                    return;
                }

                string folder = "";
                if (!string.IsNullOrWhiteSpace(savedPath))
                    folder = Path.GetDirectoryName(savedPath);

                string actualFile = "";

                if (!string.IsNullOrWhiteSpace(folder) && Directory.Exists(folder))
                    actualFile = FindEngFileByUploadTime(folder, fileName, uploadedOn);

                if (string.IsNullOrWhiteSpace(actualFile) || !File.Exists(actualFile))
                {
                    if (File.Exists(savedPath))
                        actualFile = savedPath;
                }

                if (!string.IsNullOrWhiteSpace(actualFile) && File.Exists(actualFile))
                {
                    _currentPreviewFileFullPath = actualFile;
                    kgbPreview.Enabled = true;
                    PreviewTheFile(actualFile);
                }
                else
                {
                    ClearPreviewWindow();
                }
            }
        }
        private void GridSelectionViewFile(KryptonDataGridView thegrv)
        {
            if (thegrv.SelectedRows.Count <= 0)
                return;

            kgbPreview.Text = "Preview - NCR File";

            DataGridViewRow theRow = thegrv.SelectedRows[0];

            string theFileName = Convert.ToString(theRow.Cells["FileName"].Value)?.Trim();
            if (string.IsNullOrWhiteSpace(theFileName))
                return;

            string ncrNoText = (lblNcrNo.Text ?? "").Trim();
            string ncrYearText = (lblNcrYear.Text ?? "").Trim();

            string ncrDoneBy = Convert.ToString(theRow.Cells["UploadedBy"].Value)?.Trim();
            string ncrDoneOn = Convert.ToString(theRow.Cells["UploadedOn"].Value)?.Trim();

            kgbPreview.Text = "Preview - NCR File:      Uploaded By:" + ncrDoneBy;


            if (string.IsNullOrWhiteSpace(ncrNoText) || ncrNoText == "????")
                ncrNoText = Convert.ToString(theRow.Cells["NCRNo"].Value)?.Trim();

            if (string.IsNullOrWhiteSpace(ncrYearText) || ncrYearText == "??")
                ncrYearText = Convert.ToString(theRow.Cells["NCRYear"].Value)?.Trim();

            if (string.IsNullOrWhiteSpace(ncrNoText) || string.IsNullOrWhiteSpace(ncrYearText))
            {
                ClearPreviewWindow();
                return;
            }

            string folderNew = Path.Combine(Cart.TheNCRUploadPath, ncrYearText + "-" + ncrNoText);
            string folderOld = Path.Combine(Cart.TheNCRUploadPath, ncrNoText);

            string theUploadFolder = Directory.Exists(folderNew) ? folderNew :
                                     Directory.Exists(folderOld) ? folderOld : "";

            if (string.IsNullOrWhiteSpace(theUploadFolder))
            {
                ClearPreviewWindow();
                return;
            }

            string fullPath = Path.Combine(theUploadFolder, theFileName);

            _currentPreviewFileName = theFileName;
            _currentPreviewFileFullPath = fullPath;

            if (File.Exists(fullPath))
            {
                kgbPreview.Enabled = true;
                PreviewTheFile(fullPath);
                kgbPreview.Enabled = true;
            }
            else
            {
                ClearPreviewWindow();
            }

        }
        private void ClearPreviewWindow()
        {
            try
            {
                _currentPreviewFileFullPath = "";
                _currentPreviewFileName = "";

                kgbPreview.Text = "Preview Window";

                wbPDFViewer.Hide();

                if (wbPDFViewer.CoreWebView2 != null)
                {
                    wbPDFViewer.CoreWebView2.Navigate("about:blank");
                }
                else
                {
                    wbPDFViewer.Source = new Uri("about:blank");
                }
            }
            catch
            {
                // keep silent
            }
        }
        private void PreviewTheFile(string theUploadFile)
        {
            try
            {
                if (File.Exists(theUploadFile))
                {
                    wbPDFViewer.Source = new Uri(theUploadFile);
                    wbPDFViewer.Dock = DockStyle.Fill;
                    PnlCadViewer.Controls.Add(wbPDFViewer);
                    wbPDFViewer.Show();
                }

            }
            catch (Exception ex)
            {
                wbPDFViewer.Hide();
                MessageBox.Show("Please select a correct Upload Type " + ex.Message, "File view Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void dgvEngList_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            //if (!isFileClickedEngViewed)
            GridSelectionViewEngFile(dgvEngList);

            //isFileClickedEngViewed = false;
        }
        private void dgvEngList_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            GridSelectionViewEngFile(dgvEngList);
            //isFileClickedEngViewed = true;
        }
        bool isFileClickedViewed = false;
        private void dgvFASnewList_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            GridSelectionViewFile(dgvFASnewList);

            //isFileClickedViewed = false;
        }
        private void dgvFASnewList_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            GridSelectionViewFile(dgvFASnewList);
            //isFileClickedViewed = true;
        }
        private string FindEngFileByUploadTime(string folder, string rawFileName, string uploadedOnStr)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                    return "";

                if (string.IsNullOrWhiteSpace(rawFileName))
                    return "";

                DateTime uploadedOn;
                bool parsed = DateTime.TryParseExact(
                    uploadedOnStr?.Trim(),
                    new[]
                    {
                "yyyy-MM-dd HH:mm:ss.fff",  
                "yyyy-MM-dd HH:mm:ss",       
                "dd-MMM-yyyy HH:mm:ss",      
                "dd-MMM-yyyy hh:mm:ss tt"  
                    },
                    System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None,
                    out uploadedOn);

                if (!parsed)
                {
                    // Parse fail → base file return cheyyum
                    string fallback = Path.Combine(folder, rawFileName);
                    return File.Exists(fallback) ? fallback : "";
                }

                string baseNoExt = Path.GetFileNameWithoutExtension(rawFileName);
                string ext = Path.GetExtension(rawFileName);
                string basePath = Path.Combine(folder, rawFileName);

                var candidates = new List<string>();

                if (File.Exists(basePath))
                    candidates.Add(basePath);

                foreach (string f in Directory.GetFiles(
                    folder, $"{baseNoExt}#*{ext}", SearchOption.TopDirectoryOnly))
                {
                    candidates.Add(f);
                }

                if (candidates.Count == 0)
                    return "";

                string bestMatch = "";
                TimeSpan bestDiff = TimeSpan.MaxValue;

                foreach (string candidate in candidates)
                {
                    DateTime createTime = File.GetCreationTime(candidate);
                    DateTime writeTime = File.GetLastWriteTime(candidate);

                    TimeSpan diffCreate = (createTime - uploadedOn).Duration();
                    TimeSpan diffWrite = (writeTime - uploadedOn).Duration();

                    TimeSpan minDiff = diffCreate < diffWrite ? diffCreate : diffWrite;

                    if (minDiff < bestDiff)
                    {
                        bestDiff = minDiff;
                        bestMatch = candidate;
                    }
                }

                TimeSpan tolerance = TimeSpan.FromMinutes(10);

                if (bestDiff <= tolerance)
                    return bestMatch;

                return File.Exists(basePath) ? basePath : (candidates.FirstOrDefault() ?? "");
            }
            catch
            {
                return Path.Combine(folder, rawFileName);
            }
        }
    }
}
