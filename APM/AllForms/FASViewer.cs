using AppCode;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace APM
{
    public partial class FASViewer : Form
    {
        
        WebBrowser wbPDFViewer = new WebBrowser();
        CADImport.CADImportControls.CADViewerControl MyCadView = new CADImport.CADImportControls.CADViewerControl();

        public bool IsLoading = false;

        public string TheFileType = "";

        public string ThePhaseId = string.Empty;
        public string ThePhaseRev = string.Empty;

        public bool isAreddoViewed = false;
        public bool isAreddoResizing = false;
        public IntPtr AreddoHandle = new IntPtr();

        DataTable FileTable = new DataTable();


        public FASViewer()
        {
            InitializeComponent();
        }

        private void FASViewer_Load(object sender, EventArgs e)
        {
            FileTable.Columns.Add("File Name");
            FileTable.Columns.Add("File Path");

            //Test PRM_________________________UNLOCK WITH ACERO LICENSE__________________________________________

            string RegtUser = "Acero Structural Steel Manufacturing Co LLC";
            string RegtEmail = "it@acero.ae";
            string RegtKey = "B345D15A842E12F68213A36290157D14B078998D50BB57AA6F71509D059D815A6362729CFE3E5EFDEFB2DF85E7075FD32E916ED3F12443FBB564DD7AA6AE4EE6|BE32A304D1BFF8E8D32DCCC004FF55BD97644CB0F1083915A8AD749E6FCA3AABFF31FCC32DA417355232D4552B3AF88DD3EDD79E69259FFCB67D9DF18D4D3F44|";
            CADImport.Protection.Register(RegtUser, RegtEmail, RegtKey, false);

            //Test PRM_________________________UNLOCK WITH ACERO LICENSE__________________________________________

            MyCadView.PropertyEntityPanelVisible = false;
            MyCadView.LayoutsPanelVisible = true;
            MyCadView.SHXForm.AddDefaultSHXPaths();
            MyCadView.ToolsPanel.Buttons[0].Visible = false;
            MyCadView.ToolsPanel.Buttons[1].Visible = false;
            MyCadView.ToolsPanel.Buttons[2].Visible = false;
            MyCadView.ToolsPanel.Buttons[4].Visible = false;
            MyCadView.ToolsPanel.Buttons[9].Visible = false;
            MyCadView.ToolsPanel.Buttons[10].Visible = false;
            MyCadView.ToolsPanel.Buttons[13].Visible = false;
            MyCadView.ToolsPanel.Buttons[14].Visible = false;
            MyCadView.ToolsPanel.Buttons[15].Visible = false;
            MyCadView.ToolsPanel.Buttons[18].Visible = true;
            MyCadView.ToolsPanel.Buttons[22].Visible = false;
            MyCadView.ToolsPanel.Buttons[21].Visible = false;
            MyCadView.ToolsPanel.Buttons[23].Visible = false;
            MyCadView.ToolsPanel.Buttons[24].Visible = false;
            MyCadView.ToolsPanel.Buttons[25].Visible = false;
            MyCadView.ToolsPanel.Buttons[26].Visible = false;
            MyCadView.ToolsPanel.Buttons[27].Visible = false;
            MyCadView.ToolsPanel.ButtonSize = new Size(22, 22);
            //MyCadView.StatusBarPanel.SizingGrip = false;
            MyCadView.StatusBarPanel.Visible = false;
            MyCadView.ToolsPanel.Appearance = ToolBarAppearance.Normal;
            MyCadView.ToolsPanel.BorderStyle = System.Windows.Forms.BorderStyle.None;

        }

        private Bitmap LoadBitmap(string path)
        {
            //Open file in read only mode
            using (FileStream stream = new FileStream(path, FileMode.Open, FileAccess.Read))
            //Get a binary reader for the file stream
            using (BinaryReader reader = new BinaryReader(stream))
            {
                //copy the content of the file into a memory stream
                var memoryStream = new MemoryStream(reader.ReadBytes((int)stream.Length));
                //make a new Bitmap object the owner of the MemoryStream
                return new Bitmap(memoryStream);
            }
        }

        public void AfterLoading()
        {
            PnlCadViewer.BackgroundImageLayout = ImageLayout.Center;
            PnlCadViewer.BackgroundImage = LoadBitmap(@"C:\InHouseApps\Areddo\AceroA.png");

            FileTable.Clear();
            dgvFASFileName.ClearSelection();

            //Close All existing Areddo applications
            CloseExistingAreddos();

            string[] splitJobId = ThePhaseId.Split(new char[] { '-' });
            //string theJobFolder = Cart.theFasBaseFolder + "\\" + splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + "\\" + splitJobId[3] + "\\R" + ThePhaseRev;

            PnlCadViewer.Controls.Clear();

            //if (!Directory.Exists(theJobFolder))
            //    return;


            IsLoading = true;


            //if (TheFileType == "7.Assembly Drawings")
            //{
            //    theJobFolder = theJobFolder + "\\Assembly Drawings";
            //    var AllFiles = Directory.GetFiles(theJobFolder, "*.*", SearchOption.TopDirectoryOnly)
            //                              .Where(s => s.ToUpper().EndsWith(".DWG") || s.ToUpper().EndsWith(".PDF"));
            //    foreach (string s in AllFiles)
            //    {
            //        FileInfo fi = new FileInfo(s);
            //        string fileName = fi.Name;
            //        string dirName = fi.DirectoryName;
            //        string fileExt = fi.Extension;
            //        FileTable.Rows.Add(fileName, dirName);
            //    }

            //    if (FileTable.Rows.Count > 0)
            //    {
            //        dgvFASFileName.DataSource = FileTable;
            //        dgvFASFileName.Columns["File Name"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            //        dgvFASFileName.Columns["File Path"].Visible = false;
            //    }

            //}
            //else if (TheFileType == "8.Part Drawings")
            //{
            //    theJobFolder = theJobFolder + "\\Parts Drawings";

            //    var AllFiles = Directory.GetFiles(theJobFolder, "*.*", SearchOption.TopDirectoryOnly)
            //                              .Where(s => s.ToUpper().EndsWith(".DWG") || s.ToUpper().EndsWith(".PDF"));

            //    foreach (string s in AllFiles)
            //    {
            //        FileInfo fi = new FileInfo(s);
            //        string fileName = fi.Name;
            //        string dirName = fi.DirectoryName;
            //        string fileExt = fi.Extension;

            //        FileTable.Rows.Add(fileName, dirName);
            //    }

            //    if (FileTable.Rows.Count > 0)
            //    {
            //        dgvFASFileName.DataSource = FileTable;
            //        dgvFASFileName.Columns["File Name"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            //        dgvFASFileName.Columns["File Path"].Visible = false;
            //    }

            //}

            if (TheFileType == "8.IFC Model")
            {
                string theIFCJobName = splitJobId[1] + "-" + splitJobId[2] + "-" + splitJobId[0] + ".ifc";

                FileTable.Rows.Add(theIFCJobName, Cart.theIFCBaseFolder);

                if (FileTable.Rows.Count > 0)
                {
                    dgvFASFileName.DataSource = FileTable;
                    dgvFASFileName.Columns["File Name"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                    dgvFASFileName.Columns["File Path"].Visible = false;
                }

                string imgPath = Cart.theIFCBaseFolder + "\\" + theIFCJobName.ToUpper().Replace(".IFC", ".PNG");

                if (File.Exists(imgPath))
                {
                    PnlCadViewer.BackgroundImage = LoadBitmap(imgPath);
                    PnlCadViewer.BackgroundImageLayout = ImageLayout.Zoom;
                    PnlCadViewer.BackColor = Color.White;
                }
                else
                {
                    PnlCadViewer.BackgroundImageLayout = ImageLayout.Center;
                    PnlCadViewer.BackgroundImage = LoadBitmap(@"C:\InHouseApps\Areddo\AceroA.png");
                    PnlCadViewer.BackColor = Color.Black;
                }
            }

            dgvFASFileName.ClearSelection();
            IsLoading = false;
        }

        private void dgvFASFileName_RowEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (IsLoading)
                return;

            string FileSelected = dgvFASFileName.Rows[e.RowIndex].Cells[0].Value.ToString();
            string FilePathSelected = dgvFASFileName.Rows[e.RowIndex].Cells[1].Value.ToString();

            string file_path = FilePathSelected + "\\" + FileSelected;

            //1.Show all cad files (DWG/DXF/DWT)
            //2.Show all PDF files (PDF)
            //2.Show all Tekla model files (IFC)
            ShowTheFileInViewer(file_path);
        }


        private void ShowTheFileInViewer(string file_path)
        {
            if (File.Exists(file_path))
            {
                if (file_path.ToUpper().EndsWith(".PDF"))
                {
                    wbPDFViewer.Navigate(file_path);

                    if (!Cart.isFormAvailable("wbPDFViewer", PnlCadViewer))
                    {
                        wbPDFViewer.Dock = DockStyle.Fill;
                        wbPDFViewer.Name = "wbPDFViewer";
                        PnlCadViewer.Controls.Add(wbPDFViewer);
                    }
                }
                else if (file_path.ToUpper().EndsWith(".DWG"))
                {
                    MyCadView.LoadFile(file_path);

                    if (!Cart.isFormAvailable("CADViewerControl", PnlCadViewer))
                    {
                        PnlCadViewer.Controls.Add(MyCadView);
                        MyCadView.Dock = DockStyle.Fill;
                        MyCadView.DoResize(true);
                    }
                }
                else if (file_path.ToUpper().EndsWith(".IFC"))
                {
                    if (CreateAreddoApplicationFolder())
                    {
                        PnlCadViewer.Controls.Clear();
                        wbPDFViewer.Navigate("about:blank");
                        Application.DoEvents();

                        if (showAreddoFile(file_path))
                            isAreddoViewed = true;
                        else
                            isAreddoViewed = false;
                    }
                }
            }
            else
            {
                //pictureBox1.Image = null;
            }

        }

        private bool showAreddoFile(string givenfile)
        {
            bool isSuccess = false;

            try
            {
                //int mFrmX; int mFrmY;
                //int mFrmWidth; int mFrmHeight;
                //mFrmX = this.Location.X; // + tableLayoutPanel2.Size.Width + 2 // this.Location.X + dgvFiltered.Width;//this.Location.X + this.Width;
                //mFrmY = this.Location.Y + 31;

                //mFrmWidth = PnlCadViewer.Width + 20; // resolution.Size.Width - dgvFiltered.Width;  //resolution.Size.Width - this.Width;
                //mFrmHeight = PnlCadViewer.Height + 10;

                this.SuspendLayout();

                //Close All existing Areddo applications
                CloseExistingAreddos();

                //Areddo process not accepting the argument directly,
                //so created as a batch file / script file with the given file as argument.
                //CreateAreddoScriptFile(givenfile);

                if (File.Exists(Cart.AreddoLocalPath + "\\Areddo.exe"))  //if (File.Exists(AppCode.Cart.AreddoScriptFile))
                {
                    //System.Diagnostics.Process proc = new System.Diagnostics.Process();
                    //proc.StartInfo.FileName = AppCode.Cart.AreddoScriptFile; // @"C:\Areddo\Areddo.vbs";// @"C:\Areddo\Areddo.bat";
                    //proc.Start();
                    //proc.WaitForExit();

                    ProcessStartInfo startInfo = new ProcessStartInfo();
                    startInfo.FileName = Cart.AreddoLocalPath + "\\Areddo.exe";
                    startInfo.Arguments = '"' + givenfile + '"';
                    startInfo.CreateNoWindow = true;
                    startInfo.WindowStyle = ProcessWindowStyle.Hidden;
                    startInfo.UseShellExecute = false;

                    Process process = new Process();
                    process.StartInfo = startInfo;
                    process.Start();
                    //process.WaitForExit();

                    System.Threading.Thread.Sleep(150);

                    try
                    {
                        System.Diagnostics.Process[] proce2 = System.Diagnostics.Process.GetProcessesByName("Areddo");
                        //Interaction.AppActivate(proce[0].MainWindowTitle);

                        while (proce2[0].MainWindowHandle == IntPtr.Zero)
                        {
                            System.Threading.Thread.Sleep(100);
                            proce2[0].Refresh();
                        }

                        //set the handle for later usage
                        AreddoHandle = proce2[0].MainWindowHandle;


                        int mFrmX = -10; // + tableLayoutPanel2.Size.Width + 2 // this.Location.X + dgvFiltered.Width;//this.Location.X + this.Width;
                        int mFrmY = -30;

                        int mFrmWidth = PnlCadViewer.Width + 20; // resolution.Size.Width - dgvFiltered.Width;  //resolution.Size.Width - this.Width;
                        int mFrmHeight = PnlCadViewer.Height + 100;


                        //areddo embeded to the panel
                        ExplorerWindowPos.SetParent(AreddoHandle, PnlCadViewer.Handle);

                        //position the areddo app to the same panel location
                        if (ExplorerWindowPos.SetWindowPos(AreddoHandle, IntPtr.Zero, mFrmX, mFrmY, mFrmWidth, mFrmHeight, ExplorerWindowPos.SetWindowPosFlags.ShowWindow))
                        {
                            //Not required - now areddo has be embeded to the panel
                            //bring the areddo to front
                            //if (ExplorerWindowPos.SetForegroundWindow(AreddoHandle))
                            //{
                            isSuccess = true;
                            //    proce2[0].Refresh();
                            //}
                        }

                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(ex.ToString());
                        isSuccess = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
                isSuccess = false;
            }

            this.ResumeLayout();

            return isSuccess;
        }

        private bool CreateAreddoApplicationFolder()
        {
            bool isSuccess = false;

            try
            {
                if (Directory.Exists(@"C:\Areddo"))
                    Directory.Delete(@"C:\Areddo", true);

                if (!Directory.Exists(AppCode.Cart.AreddoLocalPath))
                    Directory.CreateDirectory(AppCode.Cart.AreddoLocalPath);

                File.Copy(Cart.AreddoServerPath + "\\AceroA.png", Cart.AreddoLocalPath + "\\AceroA.png", true);

                if (!File.Exists(AppCode.Cart.AreddoLocalPath + "\\Areddo.exe"))
                {
                    File.Copy(AppCode.Cart.AreddoServerPath + "\\Areddo.exe", AppCode.Cart.AreddoLocalPath + "\\Areddo.exe", true);
                    File.Copy(AppCode.Cart.AreddoServerPath + "\\DWG2ADL.exe", AppCode.Cart.AreddoLocalPath + "\\DWG2ADL.exe", true);
                    File.Copy(AppCode.Cart.AreddoServerPath + "\\GML2ADL.exe", AppCode.Cart.AreddoLocalPath + "\\GML2ADL.exe", true);
                    File.Copy(AppCode.Cart.AreddoServerPath + "\\IFC2ADL.exe", AppCode.Cart.AreddoLocalPath + "\\IFC2ADL.exe", true);
                    File.Copy(AppCode.Cart.AreddoServerPath + "\\PCL2ADL.exe", AppCode.Cart.AreddoLocalPath + "\\PCL2ADL.exe", true);

                    isSuccess = true;
                }
                else
                    isSuccess = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
                isSuccess = false;
            }

            return isSuccess;
        }

        private void CloseExistingAreddos()
        {
            try
            {
                System.Diagnostics.Process[] proce = System.Diagnostics.Process.GetProcessesByName("Areddo");

                for (int i = 0; i < proce.Length; i++)
                {
                    proce[i].Kill();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void FASViewer_ResizeBegin(object sender, EventArgs e)
        {
            // skip it, if the areddo viewer not yet opened
            if (!isAreddoViewed)
                return;

            isAreddoResizing = true;

            //REMOVED now, because the areddo has been embedded to the panel already
            //hide the areddo window until the resize finish
            ExplorerWindowPos.ShowWindow(AreddoHandle, 0);
        }

        private void FASViewer_ResizeEnd(object sender, EventArgs e)
        {
            // skip it, if the areddo viewer not yet opened
            if (!isAreddoViewed)
                return;

            isAreddoResizing = false;

            //Unhide the areddo window now
            ExplorerWindowPos.ShowWindow(AreddoHandle, 1);

            ResizeAreddo();
        }
        private void ResizeAreddo()
        {
            try
            {

                //int mFrmX; int mFrmY;
                //int mFrmWidth; int mFrmHeight;
                //mFrmX = this.Location.X; // + tableLayoutPanel2.Size.Width + 2 // this.Location.X + dgvFiltered.Width;//this.Location.X + this.Width;
                //mFrmY = this.Location.Y + 31;

                //mFrmWidth = PnlCadViewer.Width + 20; // resolution.Size.Width - dgvFiltered.Width;  //resolution.Size.Width - this.Width;
                //mFrmHeight = PnlCadViewer.Height + 10;


                int mFrmX = -10; // + tableLayoutPanel2.Size.Width + 2 // this.Location.X + dgvFiltered.Width;//this.Location.X + this.Width;
                int mFrmY = -30;

                int mFrmWidth = PnlCadViewer.Width + 20; // resolution.Size.Width - dgvFiltered.Width;  //resolution.Size.Width - this.Width;
                int mFrmHeight = PnlCadViewer.Height + 100;

                ExplorerWindowPos.SetParent(AreddoHandle, PnlCadViewer.Handle);

                ExplorerWindowPos.SetWindowPos(AreddoHandle, IntPtr.Zero, mFrmX, mFrmY, mFrmWidth, mFrmHeight, ExplorerWindowPos.SetWindowPosFlags.ShowWindow);
                //ExplorerWindowPos.ShowWindow(AreddoHandle, 1);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }
        private void FASViewer_SizeChanged(object sender, EventArgs e)
        {
            // skip it, if the areddo viewer not yet opened
            if (!isAreddoViewed || isAreddoResizing)
                return;

            ResizeAreddo();
        }

        private void dgvFASFileName_RowPostPaint(object sender, DataGridViewRowPostPaintEventArgs e)
        {
            string strRowNumber = (e.RowIndex + 1).ToString();

            while (strRowNumber.Length < dgvFASFileName.RowCount.ToString().Length)
                strRowNumber = "0" + strRowNumber;

            SizeF size = e.Graphics.MeasureString(strRowNumber, this.Font);

            //if (dgvBuyOutTableData.RowHeadersWidth < (int)(size.Width + 16))
            //    dgvBuyOutTableData.RowHeadersWidth = (int)(size.Width + 16);

            System.Drawing.Brush b = System.Drawing.Brushes.SteelBlue;
            e.Graphics.DrawString(strRowNumber, dgvFASFileName.ColumnHeadersDefaultCellStyle.Font, b, e.RowBounds.Location.X + 2, e.RowBounds.Location.Y + ((e.RowBounds.Height - size.Height) / 2));

        }

        private void PnlCadViewer_Click(object sender, EventArgs e)
        {
            if (dgvFASFileName.Rows.Count > 0)
            {
                string FileSelected = dgvFASFileName.Rows[0].Cells[0].Value.ToString();
                string FilePathSelected = dgvFASFileName.Rows[0].Cells[1].Value.ToString();

                string file_path = FilePathSelected + "\\" + FileSelected;

                //1.Show all cad files (DWG/DXF/DWT)
                //2.Show all PDF files (PDF)
                //2.Show all Tekla model files (IFC)
                ShowTheFileInViewer(file_path);
            }
        }
    }
}
