using ComponentFactory.Krypton.Toolkit;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics.Eventing.Reader;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM.AllForms
{
    public partial class ReleaseMsg : MetroFramework.Forms.MetroForm
    {
        public bool isRelease = false;
        public bool isMail= false;


        public string ThePhaseId = "";
        public string ThePhaseRev = "";
        public string ThePhaseWeight = "";
        public string ThePhaseStatus = "";
        public string ThePhaseIdenticals = "";
        public string TheReleaseRevNote = "";

        public ReleaseMsg()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            isRelease = true;
            isMail = true;
            TheReleaseRevNote = lblReleaseRevNote.Text;
            this.Close();
        }

        private void button2_Click(object sender, EventArgs e)
        {
            isRelease = true;
            isMail = false;
            this.Close();
        }

        private void ReleaseMsg_FormClosed(object sender, FormClosedEventArgs e)
        {

        }

        private void ReleaseMsg_Load(object sender, EventArgs e)
        {
            tbPhaseID.Text = ThePhaseId;
            tbPhaseRev.Text = ThePhaseRev;
            lbStatus.Text = ThePhaseStatus;
            cbWeight.Text = ThePhaseWeight + "  kg";
            lblReleaseRevNote.Text = TheReleaseRevNote;


            if (ThePhaseStatus.Trim().StartsWith("NC"))
            { lbStatus.BackColor = Color.LightYellow; lbStatus.ForeColor = Color.FromArgb(192, 0, 0); timer1.Start(); kryptonGroup1.Enabled = false; button1.Enabled = false; button2.Enabled = false;
                label2.Text = "Job/Phase with NC status cannot be released to Production.";
            }


            if (ThePhaseIdenticals != "")
            { lblIden.Visible = true; lblIdenMain.Visible = true; lblIdenMain.Text = ThePhaseIdenticals; }
            else
            { lblIden.Visible = false; lblIdenMain.Visible = false; }

        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            if (lbStatus.Text == "")
            {
                lbStatus.Text = ThePhaseStatus; 
            }
            else
            {
                lbStatus.Text = "";
            }
        }
    }
}
