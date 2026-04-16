using AppCode;
using DBClasses;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM.AllForms
{
    public partial class DwgCheck :  MetroFramework.Forms.MetroForm
    {
        public string thePhaseId = "";
        public string thePhaseRevId = "";

        public DwgCheck()
        {
            InitializeComponent();
        }

        private void dgvPhaseData_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {

            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvPhaseData.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            if (dgvPhaseData.Rows[e.RowIndex].Cells["REMARK"].Value.ToString() == "Document Missing")
                dgvPhaseData.Rows[e.RowIndex].DefaultCellStyle.BackColor = Color.LemonChiffon;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvPhaseData.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void CheckData()
        {
            DataTable AssmBomTable = new DataTable();

            try
            {
                DataTable AllAssemblyData = DBClasses.DBReader.GetFullAssmData(thePhaseId, int.Parse(thePhaseRevId));
                //DataTable AllAssemblyPartData = DBClasses.DBReader.GetFullPartData(thePhaseId, int.Parse(thePhaseRevId));
                DataTable AllBuyoutData = DBClasses.DBReader.GetFullBuyoutData(thePhaseId, int.Parse(thePhaseRevId));

                DataView asview = new DataView(AllAssemblyData);
                DataView boview = new DataView(AllBuyoutData);

                DataTable filteredAssmTable = asview.ToTable(true, "ASSMPOS", "ASSMREVNO");
                filteredAssmTable.Columns["ASSMREVNO"].ColumnName = "REVNO";


                // Clean ASSMPOS
                foreach (DataRow row in filteredAssmTable.Rows)
                {
                    if (row["ASSMPOS"] != DBNull.Value)
                    {
                        string pos = row["ASSMPOS"].ToString();

                        if (pos.Contains("-T") || pos.Contains("-P"))
                        {
                            row["ASSMPOS"] = pos.Split('-')[0];
                        }
                    }
                }


                DataTable filteredBOTable = boview.ToTable(true, "BOPOS", "BOREVNO");
                filteredBOTable.Columns["BOPOS"].ColumnName = "ASSMPOS";
                filteredBOTable.Columns["BOREVNO"].ColumnName = "REVNO";

                AssmBomTable = filteredAssmTable.Clone(); // copies structure

                AssmBomTable.Merge(filteredAssmTable);
                AssmBomTable.Merge(filteredBOTable);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
                return;
            }

            //--------------
            try
            {
                string AreaCode = "";
                string JobNumber = "";
                string BldgNumber = "";
                string PHNumber = "";
                string theUploadType = "Assembly Drg-PDF";
                string theExtension = ".pdf";

                string[] enqSplit = thePhaseId.Split(new char[] { '-' }, StringSplitOptions.RemoveEmptyEntries);
                AreaCode = enqSplit[0];
                JobNumber = enqSplit[1];
                BldgNumber = enqSplit[2];
                PHNumber = enqSplit[3];


                DataTable AllFiles = DBReader.GetAllFilePathRelated_PhaseMaxRevFiles(JobNumber, BldgNumber, PHNumber, thePhaseRevId, theUploadType, theExtension);

                DataView fileview = new DataView(AllFiles);
                DataTable filteredfileTable = fileview.ToTable(true, "FILE_NAME_RAW", "PHASE_REV_NO");


                // Rename columns in BO table to match ASSM table
                filteredfileTable.Columns["FILE_NAME_RAW"].ColumnName = "ASSMPOS";
                filteredfileTable.Columns["PHASE_REV_NO"].ColumnName = "REVNO";

                var set1 = new HashSet<string>(
                    AssmBomTable.AsEnumerable()
                        .Select(r => r["ASSMPOS"].ToString())
                );

                var set2 = new HashSet<string>(
                    filteredfileTable.AsEnumerable()
                        .Select(r => r["ASSMPOS"].ToString())
                );

                // Clone structure
                DataTable differenceTable = AssmBomTable.Clone();

                // Add REMARK column
                differenceTable.Columns.Add("REMARK", typeof(string));

                foreach (DataRow row in AssmBomTable.Rows)
                {
                    string key = row["ASSMPOS"].ToString();

                    if (!set2.Contains(key))
                    {
                        DataRow newRow = differenceTable.NewRow();
                        newRow.ItemArray = row.ItemArray.Clone() as object[];
                        newRow["REMARK"] = "Document Missing";
                        differenceTable.Rows.Add(newRow);
                    }
                }

                foreach (DataRow row in filteredfileTable.Rows)
                {
                    string key = row["ASSMPOS"].ToString();

                    if (!set1.Contains(key))
                    {
                        DataRow newRow = differenceTable.NewRow();

                        foreach (DataColumn col in filteredfileTable.Columns)
                        {
                            newRow[col.ColumnName] = row[col.ColumnName];
                        }

                        newRow["REMARK"] = "Extra Doc";
                        differenceTable.Rows.Add(newRow);
                    }
                }

                if (differenceTable.Rows.Count > 0)
                {
                    dgvPhaseData.DataSource = differenceTable;

                    textBox2.Text = "(" + differenceTable.Rows.Count + ") - mismatch(s)";

                    foreach (DataGridViewColumn col in dgvPhaseData.Columns)
                    {
                        if (col.Name.ToUpper() == "ASSMPOS")
                        {
                            //col.DefaultCellStyle.BackColor = Color.Ivory;
                            col.HeaderText = "ASSMPOS";
                            col.Width = 125;
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                        }

                        else if (col.Name.ToUpper() == "REVNO")
                        {
                            //col.DefaultCellStyle.BackColor = Color.Ivory;
                            col.HeaderText = "REVNO";
                            col.Width = 40;
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomCenter;
                        }
                        else if (col.Name.ToUpper() == "REMARK")
                        {
                            col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                            col.DefaultCellStyle.BackColor = Color.Ivory;
                            col.HeaderText = "REMARK";
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.BottomLeft;
                        }
                        else
                        {
                            col.Visible = false;
                        }
                        continue;
                    }
                }               

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


            string test = "";

            

        }

        private void DwgCheck_Load(object sender, EventArgs e)
        {
            CheckData();
        }
    }
}
