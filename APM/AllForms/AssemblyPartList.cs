using AppCode;
using ICSharpCode.SharpZipLib.Zip;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices.WindowsRuntime;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM
{
    public partial class AssemblyPartList : Form
    {
        public bool IsEngineeringAccess = false;
        public bool IsReleasedPhase = false;

        public bool isLoading = false;
        public bool IsVerified = false;

        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;
        public string MainPhaseRevId = string.Empty;

        string BOMTyp = string.Empty;

        public bool IsAssmMain = true;

        public static event PrmDelegates.ePrmCustomHandler AssmPassStringArray;

        public AssemblyPartList()
        {
            InitializeComponent();
        }

        private void ShowTheTableData_Load(object sender, EventArgs e)
        {
            

        }

        public void AfterLoading(string BOMType)
        {
            // Check if any AssemblyLength > 12000 mm
            bool hasLongItem = Cart.AllAssemblyData.AsEnumerable()
                                 .Any(row => Convert.ToDouble(row["ASSMLENGTH"]) > 12000);

            if (hasLongItem)
                { lblIdentical.Visible = true; }
            else
                { lblIdentical.Visible = false; }


            BOMTyp = BOMType;
            dgvAssmTableData.DataSource = null;
            dgvAssmTableData.DataSource = Cart.AllAssemblyData;
            AssmTableFormating();

            dgvPartTableData.DataSource = null;
            dgvPartTableData.DataSource = Cart.AllAssemblyPartData;
            PartTableFormating();

            dgvBuyOutTableData.DataSource = null;
            dgvBuyOutTableData.DataSource = Cart.AllBuyoutData;
            BOTableFormating();

            SetTheFormAccordingToTheBOMType(BOMType);
        }

        private void SetTheFormAccordingToTheBOMType(string TheBOMType)
        {
            kryptonGroupBox1.Visible = TheBOMType != "0.Revision Report";
            kryptonGroupBox2.Visible = TheBOMType != "0.Revision Report";

            krpBtnBO.Visible = TheBOMType == "0.Revision Report";
            dgvBuyOutTableData.Visible = TheBOMType == "0.Revision Report";

            if (TheBOMType == "0.Revision Report")
                dgvAssmTableData.MultiSelect = false;


            if (TheBOMType == "1.Assembly Shipping List" || TheBOMType == "5.ColdForm List")
            {
                if (!IsReleasedPhase && IsEngineeringAccess && TheBOMType == "1.Assembly Shipping List")
                    dgvAssmTableData.MultiSelect = true;

                dgvAssmTableData.Visible = true;
                dgvAssmTableData.Location = new System.Drawing.Point(dgvAssmTableData.Location.X, krpBtnAssm.Location.Y);
                dgvAssmTableData.Height = this.Height - 64;
                dgvPartTableData.Visible = false;

                krpBtnPart.Visible = false;
                krpBtnAssm.Visible = true;

                krpBtnBO.Visible = false;
                dgvBuyOutTableData.Visible = false;

                krpBtnAssm.Text = "ASSEMBLY LIST";

            }
            else if (TheBOMType == "2.Assembly Part List" || TheBOMType == "0.Revision Report" || TheBOMType == "6.Louver BOM"
                || TheBOMType == "6.300 RV BOM" || TheBOMType == "6.600 RV BOM")
            {
                dgvAssmTableData.Visible = true;
                dgvAssmTableData.Location = new System.Drawing.Point(dgvAssmTableData.Location.X, krpBtnAssm.Location.Y);
                dgvAssmTableData.Height = krpBtnPart.Location.Y - krpBtnAssm.Location.Y - 16;
                dgvAssmTableData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)
                            | System.Windows.Forms.AnchorStyles.Left)
                            | System.Windows.Forms.AnchorStyles.Right)));


                dgvPartTableData.Visible = true;
                dgvPartTableData.Location = new System.Drawing.Point(dgvPartTableData.Location.X, krpBtnPart.Location.Y);

                if (!IsReleasedPhase && IsEngineeringAccess && TheBOMType == "0.Revision Report")
                    dgvAssmTableData.MultiSelect = true;

                //dgvPartTableData.Height = (this.Height - krpBtnPart.Location.Y) - 6;
                //dgvPartTableData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Bottom)
                //                            | System.Windows.Forms.AnchorStyles.Left)
                //                            | System.Windows.Forms.AnchorStyles.Right)));


                krpBtnPart.Visible = true;
                krpBtnPart.Text = "PARTS LIST";
                krpBtnAssm.Visible = true;
                krpBtnAssm.Text = "ASSEMBLY LIST";

                IsAssmMain = true;
                //show the selected assembly's part data
                ShowSelectedAssemblyRelatedPartData();
            }
            else if (TheBOMType == "3.Part List")
            {
                DataTable TheResultData = OnlyPartData();
                dgvPartTableData.DataSource = TheResultData;

                dgvPartTableData.Visible = true;
                dgvPartTableData.Location = new System.Drawing.Point(dgvAssmTableData.Location.X, krpBtnAssm.Location.Y);
                dgvPartTableData.Height = this.Height - 64;
                dgvAssmTableData.Visible = false;

                krpBtnPart.Visible = false;
                krpBtnAssm.Visible = true;
                krpBtnAssm.BackgroundImage = global::APM.Properties.Resources.PartT;

                string sumQt = TheResultData.Compute("Sum(PARTQTY)", "").ToString();
                string sumWt = TheResultData.Compute("Sum(PARTTOTWEIGHT)", "").ToString();
                lblPhaseQt.Text = sumQt;
                lblPhaseWt.Text = sumWt;

            }
            else if (TheBOMType == "4.Part Assembly List")
            {
                dgvAssmTableData.Visible = true;
                dgvAssmTableData.Location = new System.Drawing.Point(dgvAssmTableData.Location.X, krpBtnPart.Location.Y);
                dgvAssmTableData.Height = (this.Height - krpBtnPart.Location.Y) - 6;
                dgvAssmTableData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Bottom)
                            | System.Windows.Forms.AnchorStyles.Left)
                            | System.Windows.Forms.AnchorStyles.Right)));

                DataTable TheResultData = OnlyPartData();
                dgvPartTableData.DataSource = TheResultData;
                dgvPartTableData.Visible = true;
                dgvPartTableData.Location = new System.Drawing.Point(dgvPartTableData.Location.X, krpBtnAssm.Location.Y);
                dgvPartTableData.Height = krpBtnPart.Location.Y - krpBtnAssm.Location.Y - 16;
                dgvPartTableData.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom)
                                            | System.Windows.Forms.AnchorStyles.Left)
                                            | System.Windows.Forms.AnchorStyles.Right)));

                krpBtnPart.Visible = true;
                krpBtnPart.Text = "ASSEMBLY LIST";
                krpBtnAssm.Visible = true;
                krpBtnAssm.Text = "PARTS LIST";

                IsAssmMain = false;

                //show the selected assembly's part data
                ShowSelectedPartRelatedAssmblyData();
            }

        }

        private DataTable OnlyPartData()
        {
            DataTable Result = new DataTable();

            DataTable PartsTable = new DataTable();
            PartsTable.Columns.Add("PARTPOS");
            PartsTable.Columns.Add("PARTREVNO");
            PartsTable.Columns.Add("PARTQTY", typeof(decimal));
            PartsTable.Columns.Add("PARTNAME");
            PartsTable.Columns.Add("PARTTOTWEIGHT", typeof(decimal));

            DataView Pdv = new DataView(Cart.AllAssemblyPartData);
            DataTable distinctValues = Pdv.ToTable(true, "PARTPOS");

            foreach (DataRow row in distinctValues.Rows)
            {
                object[] theRowVal = row.ItemArray;
                string PartPos = theRowVal[0].ToString();

                Pdv.RowFilter = "PARTPOS Like '" + PartPos + "'";

                DataTable PartCollectionToSum = Pdv.ToTable();

                decimal TotQty = decimal.Parse(PartCollectionToSum.Compute("Sum(PARTTOTQTY)", "").ToString());
                decimal TotWt = decimal.Parse(PartCollectionToSum.Rows[0]["PARTUNITWEIGHT"].ToString()) * TotQty;

                PartsTable.Rows.Add(PartPos, PartCollectionToSum.Rows[0]["PARTREVNO"].ToString(), TotQty, PartCollectionToSum.Rows[0]["PARTNAME"].ToString(), TotWt);
            }



            PartsTable.DefaultView.Sort = "PARTPOS ASC";
            Result = PartsTable.DefaultView.ToTable();

            return Result;
        }

        private void AssmTableFormating()
        {
            //dgvAssmTableData.Columns["ASSMPOS"].DefaultCellStyle.BackColor = Color.FromArgb(255, 224, 192);
            //dgvAssmTableData.Columns["ASSMREVNO"].DefaultCellStyle.BackColor = Color.FromArgb(255, 224, 192);
            dgvAssmTableData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvAssmTableData.Columns)
            {
                if (dc.Name == "ASSMPOS")
                {
                    dc.Width = 120;
                    dc.HeaderText = "Assm. Pos";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMREVNO")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Rev.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMQTY")
                {
                    dc.Width = 60;
                    dc.HeaderText = "Qty.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMNAME")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Name";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMPROFILE")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Profile";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMLENGTH")
                {
                    dc.Width = 75;
                    dc.HeaderText = "Length";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMTOTWEIGHT")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Tot.Wt";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMSTATUS")
                {
                    dc.Width = 75;
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "ASSMREMARKS")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Remark";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }

            string sumQt = Cart.AllAssemblyData.Compute("Sum(ASSMQTY)", "").ToString();
            string sumWt = Cart.AllAssemblyData.Compute("Sum(ASSMTOTWEIGHT)", "").ToString();
            lblPhaseQt.Text = sumQt;
            lblPhaseWt.Text = sumWt;
        }
        private void PartTableFormating()
        {
            //dgvPartTableData.Columns["PARTPOS"].DefaultCellStyle.BackColor = Color.FromArgb(255, 224, 192);
            //dgvPartTableData.Columns["PARTREVNO"].DefaultCellStyle.BackColor = Color.FromArgb(255, 224, 192);

            dgvPartTableData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvPartTableData.Columns)
            {
                if (dc.Name == "PARTPOS")
                {
                    dc.Width = 120;
                    dc.HeaderText = "Part. Pos";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTREVNO")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Rev.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTQTY")
                {
                    dc.Width = 60;
                    dc.HeaderText = "Qty.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTNAME")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Name";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTPROFILE")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Profile";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTLENGTH")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Length";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTTOTWEIGHT")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Tot.Wt";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "PARTSTATUS")
                {
                    dc.Width = 200;
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }
        }
        private void BOTableFormating()
        {
            dgvBuyOutTableData.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

            foreach (DataGridViewColumn dc in dgvBuyOutTableData.Columns)
            {
                if (dc.Name == "BOPOS")
                {
                    dc.Width = 120;
                    dc.HeaderText = "BO. Pos";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOREVNO")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Rev.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOQTY")
                {
                    dc.Width = 50;
                    dc.HeaderText = "Qty.";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                    dc.Visible = true;
                }
                else if (dc.Name == "BODESCRIPTION")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "Description";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOITEMCODE")
                {
                    dc.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dc.HeaderText = "ItemCode";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOTOTALWT")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Tot.Wt";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomRight;
                    dc.Visible = true;
                }
                else if (dc.Name == "BOSTATUS")
                {
                    dc.Width = 100;
                    dc.HeaderText = "Status";
                    dc.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                    dc.Visible = true;
                }
                else
                    dc.Visible = false;
            }
        }

        private void dgvAssmTableData_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (isLoading)
                return;

            if (IsAssmMain)
                ShowSelectedAssemblyRelatedPartData();
        }
        private void dgvAssmTableData_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (IsAssmMain)
                ShowSelectedAssemblyRelatedPartData();
        }

        private void dgvPartTableData_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (!IsAssmMain)
                ShowSelectedPartRelatedAssmblyData();
        }
        private void dgvPartTableData_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (!IsAssmMain)
                ShowSelectedPartRelatedAssmblyData();
        }

        private void ShowSelectedAssemblyRelatedPartData()
        {
            try
            {
                if (dgvAssmTableData.SelectedRows.Count > 0)
                {
                    DataView pDV = new DataView(Cart.AllAssemblyPartData);

                    string FilterString = "";

                    for (int i = 0; dgvAssmTableData.SelectedRows.Count > i; i++)
                    {
                        if (dgvAssmTableData.SelectedRows[i].Cells[0].Value != null)
                        {
                            string assmPosSelected = dgvAssmTableData.SelectedRows[i].Cells[1].Value.ToString();

                            if (FilterString == "")
                                FilterString = "(PARTASSMPOS LIKE '" + assmPosSelected + "'";
                            else
                                FilterString = FilterString + " OR PARTASSMPOS LIKE '" + assmPosSelected + "'";
                        }
                    }

                    pDV.RowFilter = FilterString + ")";
                    pDV.Sort = "PARTASSMPOS, PARTPOS ASC";
                    dgvPartTableData.DataSource = null;
                    dgvPartTableData.DataSource = pDV.ToTable();
                    PartTableFormating();

                }

            }
            catch (Exception exp)
            {
                MessageBox.Show("Error in ShowSelectedAssemblyRelatedPartData " + exp.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void ShowSelectedPartRelatedAssmblyData()
        {
            try
            {
                DataTable AssmTable = new DataTable();
                AssmTable.Columns.Add("ASSMPOS");
                AssmTable.Columns.Add("ASSMQTY", typeof(decimal));
                AssmTable.Columns.Add("NAME");
                AssmTable.Columns.Add("ASSMREVNO");
                AssmTable.Columns.Add("ASSMSTATUS");
                AssmTable.Columns.Add("ASSMREMARKS");

                DataTable dt = (DataTable)dgvPartTableData.DataSource;
                DataView pDV = new DataView(dt);

                if (dgvPartTableData.SelectedRows.Count > 0)
                {
                    string PartPos = dgvPartTableData.SelectedRows[0].Cells["PARTPOS"].Value.ToString();
                    DataView Pdv = new DataView(Cart.AllAssemblyPartData);
                    Pdv.RowFilter = "PARTPOS Like '" + PartPos + "'";

                    DataTable AssmCollectionToSum = Pdv.ToTable();

                    foreach (DataRow row in AssmCollectionToSum.Rows)
                    {
                        object[] AllAssmDataRow = row.ItemArray;

                        string AssmPos = AllAssmDataRow[1].ToString();

                        DataView Adv = new DataView(Cart.AllAssemblyData);
                        Adv.RowFilter = "ASSMPOS Like '" + AssmPos + "'";

                        DataTable AssmCollections = Adv.ToTable();

                        if (AssmCollections.Rows.Count > 0)
                            AssmTable.Rows.Add(AssmCollections.Rows[0]["ASSMPOS"].ToString(), AllAssmDataRow[5].ToString(), AssmCollections.Rows[0]["ASSMNAME"].ToString(),
                                AssmCollections.Rows[0]["ASSMREVNO"].ToString(), AssmCollections.Rows[0]["ASSMSTATUS"].ToString(), AssmCollections.Rows[0]["ASSMREMARKS"].ToString());
                    }

                    dgvAssmTableData.DataSource = AssmTable;
                    dgvAssmTableData.Columns["NAME"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

                }

            }
            catch (Exception exp)
            {
                MessageBox.Show("Error in ShowSelectedPartRelatedAssmblyData " + exp.Message, "Error::Contact PD_SupportDesk", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void dgvAssmTableData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            if (int.Parse(ThePhaseRev) > 0 && dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMREVNO"].Value.ToString().Trim() == ThePhaseRev)
            {
                dgvAssmTableData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.Beige;

                if (dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMSTATUS"].Value.ToString() == "NEW")
                    dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMSTATUS"].Style.ForeColor = Color.Blue;
                else if (dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMSTATUS"].Value.ToString() == "MODIFIED")
                    dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMSTATUS"].Style.ForeColor = Color.Green;
                else
                    dgvAssmTableData.Rows[e.RowIndex].Cells["ASSMSTATUS"].Style.ForeColor = Color.Red;
            }

            string strRowNumber = (e.RowIndex + 1).ToString();            

            while (strRowNumber.Length < dgvAssmTableData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvAssmTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvAssmTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvAssmTableData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }
        private void dgvPartTableData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            if (int.Parse(ThePhaseRev) > 0 && dgvPartTableData.Rows[e.RowIndex].Cells["PARTREVNO"].Value.ToString().Trim() == ThePhaseRev)
            {
                dgvPartTableData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.Beige;
                
                if (dgvPartTableData.Rows[e.RowIndex].Cells["PARTSTATUS"].Value.ToString() == "NEW")
                    dgvPartTableData.Rows[e.RowIndex].Cells["PARTSTATUS"].Style.ForeColor = Color.Blue;
                else if (dgvPartTableData.Rows[e.RowIndex].Cells["PARTSTATUS"].Value.ToString() == "MODIFIED")
                    dgvPartTableData.Rows[e.RowIndex].Cells["PARTSTATUS"].Style.ForeColor = Color.Green;
                else
                    dgvPartTableData.Rows[e.RowIndex].Cells["PARTSTATUS"].Style.ForeColor = Color.Red;
            }

            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPartTableData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvPartTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvPartTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPartTableData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }

        private void dgvAssmTableData_MouseDown(object sender, MouseEventArgs e)
        {
            dgvAssmTableData.ContextMenuStrip = null;

            if (e.Button == MouseButtons.Right)
            {
                DataGridView.HitTestInfo info = dgvAssmTableData.HitTest(e.X, e.Y);

                if (info.RowIndex != -1)
                {
                    dgvAssmTableData.Rows[info.RowIndex].Selected = true;

                    //-------------------//
                    if (IsReleasedPhase)
                        return;

                    if (!IsEngineeringAccess)
                        return;

                    if (ThePhaseRev != MainPhaseRevId)
                        return;


                    //-------------------//
                    if (int.Parse(ThePhaseRev) > 0)
                    {
                        if (BOMTyp == "0.Revision Report")
                        {
                            cmsForceRevision.Items[0].Enabled = true;
                            dgvAssmTableData.ContextMenuStrip = cmsForceRevision;
                            try
                            {
                                tsSpecialRemark.Text = dgvAssmTableData.SelectedRows[0].Cells["ASSMREMARKS"].Value.ToString();
                            }
                            catch
                            {

                            }
                        }
                        else if (BOMTyp == "2.Assembly Part List" || BOMTyp == "1.Assembly Shipping List")
                        {
                            cmsForceRevision.Items[0].Enabled = false;
                            dgvAssmTableData.ContextMenuStrip = cmsForceRevision;

                            try
                            {
                                tsSpecialRemark.Text = dgvAssmTableData.SelectedRows[0].Cells["ASSMREMARKS"].Value.ToString();
                            }
                            catch
                            {

                            }
                        }
                        else
                            dgvAssmTableData.ContextMenuStrip = null;
                    }
                }
            }
        }

        private void ForceRevision(string theRemark)
        {
            if (dgvAssmTableData.SelectedRows.Count > 0)
            {
                Int32 selectedRowCount = dgvAssmTableData.Rows.GetRowCount(DataGridViewElementStates.Selected);

                if (selectedRowCount > 0)
                {
                    int b = 0;

                    for (int i = 0; i < selectedRowCount; i++)
                    {
                        string AssmPosi = dgvAssmTableData.SelectedRows[b].Cells["ASSMPOS"].Value.ToString();
                        string AssmRevision = dgvAssmTableData.SelectedRows[b].Cells["ASSMREVNO"].Value.ToString();

                        if (AssmRevision != ThePhaseRev)
                        {
                            if (ForceTheSelectedAssmData(ThePhaseId, int.Parse(ThePhaseRev), int.Parse(AssmRevision), AssmPosi, theRemark))
                            {
                                //isLoading = true;
                                dgvAssmTableData.SelectedRows[b].Cells["ASSMREVNO"].Value = ThePhaseRev;
                                dgvAssmTableData.SelectedRows[b].Cells["ASSMSTATUS"].Value = "MODIFIED";
                                dgvAssmTableData.SelectedRows[b].Cells["ASSMREMARKS"].Value = theRemark;
                                //isLoading = false;
                            }
                            else
                            {
                                MessageBox.Show("ForceTheSelectedAssmData Error !", "Force AssmData Revision !", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                        else
                        {
                            if (ForceTheSelectedAssmData_Remark(ThePhaseId, int.Parse(ThePhaseRev), AssmPosi, theRemark))
                            {
                                dgvAssmTableData.SelectedRows[b].Cells["ASSMREMARKS"].Value = theRemark;
                            }
                            else
                            {
                                MessageBox.Show("ForceTheSelectedAssmRemarkData Error !", "Force AssmDataRemark Revision !", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                        b = b + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("ForceTheSelectedAssmData Error !", "Force AssmData Revision!", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void tsmIgnRev_Click(object sender, EventArgs e)
        {
            if (dgvAssmTableData.SelectedRows.Count > 0)
            {
                Int32 selectedRowCount = dgvAssmTableData.Rows.GetRowCount(DataGridViewElementStates.Selected);

                if (selectedRowCount > 0)
                {
                    int b = 0;

                    for (int i = 0; i < selectedRowCount; i++)
                    {
                        string AssmPosi = dgvAssmTableData.SelectedRows[b].Cells["ASSMPOS"].Value.ToString();

                        if (IgnoreTheSelectedAssmData(ThePhaseId, int.Parse(ThePhaseRev), AssmPosi))
                        {
                            isLoading = true;
                            dgvAssmTableData.Rows.Remove(dgvAssmTableData.SelectedRows[b]);
                            b = b - 1;
                            isLoading = false;
                        }
                        else
                        {
                            MessageBox.Show("IgnoreTheSelectedAssmData Error !", "Ignore AssmData Revision !", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }

                        b = b + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("IgnoreTheSelectedAssmData Error !", "Ignore AssmData Revision !", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool IgnoreTheSelectedAssmData(string ThePhaseId, int ThePhaseRev, string AssmPosi)
        {
            bool isSuccess = false;

            string[] sqlQueries = new string[0];


            if (DBClasses.DBUpdate.Ignore_AssmData_Rev(ref sqlQueries, ThePhaseId, ThePhaseRev, AssmPosi))
            {
                if (DBClasses.DBUpdate.Ignore_PartData_Rev(ref sqlQueries, ThePhaseId, ThePhaseRev, AssmPosi))
                {
                    if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
                    {
                        isSuccess = true;
                    }
                    else
                    {
                        isSuccess = false;
                    }
                }
            }

            return isSuccess;
        }

        private bool ForceTheSelectedAssmData(string ThePhaseId, int ThePhaseRev, int TheOldPhaseRev, string AssmPosi, string theRemark)
        {
            bool isSuccess = false;

            string[] sqlQueries = new string[0];


            if (DBClasses.DBInsert.Insert_DuplicateData_asRevision(ref sqlQueries, ThePhaseId, ThePhaseRev, TheOldPhaseRev, AssmPosi, theRemark))
            {
                if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
                {
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                }
            }

            return isSuccess;
        }

        private bool ForceTheSelectedAssmData_Remark(string ThePhaseId, int ThePhaseRev, string AssmPosi, string theRemark)
        {
            bool isSuccess = false;

            string[] sqlQueries = new string[0];


            if (DBClasses.DBUpdate.Update_AssmData_Revision_Remark(ref sqlQueries, ThePhaseId, ThePhaseRev, AssmPosi, theRemark))
            {
                if (DBClasses.SqlServerDB.ExecuteTheQuery1(sqlQueries))
                {
                    isSuccess = true;
                }
                else
                {
                    isSuccess = false;
                }
            }

            return isSuccess;
        }

        private void dgvAssmTableData_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.Cancel = true;
        }


        private void tsReferDrg_Click(object sender, EventArgs e)
        {
            ForceRevision("Refer Drawing");
        }
        private void tsDimensionAdded_Click(object sender, EventArgs e)
        {
            ForceRevision("Holes Added");
        }
        private void tsPlateMoved_Click(object sender, EventArgs e)
        {
            ForceRevision("Plate moved");
        }


        private void tsSpecialRemark_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                ForceRevision(tsSpecialRemark.Text);
                cmsForceRevision.Close();
            }

        }

        private void dgvBuyOutTableData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            if (int.Parse(ThePhaseRev) > 0 && dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOREVNO"].Value.ToString().Trim() == ThePhaseRev)
            {
                dgvBuyOutTableData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.Beige;

                if (dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Value.ToString() == "NEW")
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Blue;
                else if (dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Value.ToString() == "MODIFIED")
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Green;
                else
                    dgvBuyOutTableData.Rows[e.RowIndex].Cells["BOSTATUS"].Style.ForeColor = Color.Red;
            }

            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvBuyOutTableData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvBuyOutTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvBuyOutTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvBuyOutTableData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));
        }

        private void dgvBuyOutTableData_MouseDown(object sender, MouseEventArgs e)
        {
            //
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            if (lblIdentical.BackColor == Color.IndianRed)
                lblIdentical.BackColor = Color.Transparent;
            else
                lblIdentical.BackColor = Color.IndianRed;
        }

        private void lblIdentical_VisibleChanged(object sender, EventArgs e)
        {
            panelWrn.Visible = lblIdentical.Visible;

            if (lblIdentical.Visible)
            {
                timer1.Start();
            }
            else
            {
                timer1.Stop();
            }
        }
    }
}
