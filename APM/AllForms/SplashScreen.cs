using APM.AllForms;
using AppCode;
using ComponentFactory.Krypton.Toolkit;
using MyExcelClass;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Security.Policy;
using System.Text;
using System.Windows.Forms;

namespace APM
{
    public partial class SplashScreen : MetroFramework.Forms.MetroForm
    {
        public string JobFolderName = "";

        public string timerLabel
        {
            get
            {
                return statusString.Text.ToString();
            }
            set
            {
                statusString.Text = value;
            }
        }
        
        public SplashScreen()
        {
            InitializeComponent();
            btn_Open.Visible = false;
            btnCancel.Visible = false;

            ExcelRelated.PassStringArray += new PrmDelegates.ePrmCustomHandler(ExcelRelated_PassStringArray);
            XLReports.PassStringArray += new PrmDelegates.ePrmCustomHandler(XLReports_PassStringArray);
            ERPCheck.PassStringArray += new PrmDelegates.ePrmCustomHandler(ERPCheck_PassStringArray);
            FinanceReport.PassStringArray += new PrmDelegates.ePrmCustomHandler(FinanceReport_PassStringArray);

            statusString.Text = "Please Wait";
        }

        private void FinanceReport_PassStringArray(object sender, PrmDelegates.ePrmCustomEventArg e)
        {
            try
            {
                btn_Open.Visible = false;

                if (e.SelectedString != null)
                {
                    statusString.Text = e.SelectedString;

                    if (e.SelectedString == "DONE")
                    {
                        btn_Open.Visible = true;
                        btnCancel.Visible = true;
                        JobFolderName = e.StatusString;
                    }
                    if (e.SelectedString == "Excel started")
                    {
                        progressBar1.Visible = true;
                        progressBar1.Maximum = e.SelectedInt;
                    }

                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }

        private void ERPCheck_PassStringArray(object sender, PrmDelegates.ePrmCustomEventArg e)
        {
            try
            {
                btn_Open.Visible = false;

                if (e.SelectedString != null)
                {
                    statusString.Text = e.SelectedString;

                    if (e.SelectedString == "DONE")
                    {
                        btn_Open.Visible = true;
                        btnCancel.Visible = true;
                        JobFolderName = e.StatusString;
                    }
                    if (e.SelectedString == "Excel started")
                    {
                        progressBar1.Visible = true;
                        progressBar1.Maximum = e.SelectedInt;
                    }

                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }

        private void XLReports_PassStringArray(object sender, PrmDelegates.ePrmCustomEventArg e)
        {
            try
            {
                btn_Open.Visible = false;

                if (e.SelectedString != null)
                {
                    statusString.Text = e.SelectedString;

                    if (e.SelectedString == "DONE")
                    {
                        btn_Open.Visible = true;
                        btnCancel.Visible = true;
                        JobFolderName = e.StatusString;
                    }
                    if (e.SelectedString == "Excel started")
                    {
                        progressBar1.Visible = true;
                        progressBar1.Maximum = e.SelectedInt;
                    }

                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }

        private void ExcelRelated_PassStringArray(object sender, PrmDelegates.ePrmCustomEventArg e)
        {
            try
            {
                string newString = e.SelectedString;

                if (newString != null)
                {
                    statusString.Text = newString;
                }
                if (newString.StartsWith ("Sorting"))
                {
                    progressBar1.Value = e.SelectedInt;
                }
            }
            catch (Exception exp)
            {
                MessageBox.Show(exp.Message);
            }
        }

        private void btn_Open_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("explorer.exe",  JobFolderName);
            this.Close();
        }

        private void btnCancel_Click(object sender, EventArgs e)
        {
            this.Close();
        }
    }
}