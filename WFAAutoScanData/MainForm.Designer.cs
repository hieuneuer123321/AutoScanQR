using System.Drawing;
using System.Windows.Forms;

namespace WFAAutoScanData
{
    partial class MainForm
    {
        private System.ComponentModel.IContainer components = null;
        private Label lblStatus;
        private Label lblManualTest;
        private TextBox txtManualTest;
        private Label lblPrinter;
        private ComboBox cmbPrinter;
        private Label lblComPort;
        private ComboBox cboComPort;
        private Button btnRefreshCom;
        private DataGridView dgvScanned;
        private Button btnStart;
        private Button btnResume;
        private Button btnExportExcel;
        private Button btnClearList;
        private Label lblTimeout;
        private NumericUpDown numTimeoutSec;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            this.lblStatus = new System.Windows.Forms.Label();
            this.lblManualTest = new System.Windows.Forms.Label();
            this.txtManualTest = new System.Windows.Forms.TextBox();
            this.lblPrinter = new System.Windows.Forms.Label();
            this.cmbPrinter = new System.Windows.Forms.ComboBox();
            this.lblComPort = new System.Windows.Forms.Label();
            this.cboComPort = new System.Windows.Forms.ComboBox();
            this.btnRefreshCom = new System.Windows.Forms.Button();
            this.dgvScanned = new System.Windows.Forms.DataGridView();
            this.btnStart = new System.Windows.Forms.Button();
            this.btnResume = new System.Windows.Forms.Button();
            this.btnExportExcel = new System.Windows.Forms.Button();
            this.btnClearList = new System.Windows.Forms.Button();
            this.lblTimeout = new System.Windows.Forms.Label();
            this.numTimeoutSec = new System.Windows.Forms.NumericUpDown();
            this.label1 = new System.Windows.Forms.Label();
            this._lblLicenseExpire = new System.Windows.Forms.LinkLabel();
            this.chkAutoStart = new System.Windows.Forms.CheckBox();
            this.chkShowScanTime = new System.Windows.Forms.CheckBox();
            this.chkEnableDelay = new System.Windows.Forms.CheckBox();
            this.btnExportExcelHistory = new System.Windows.Forms.Button();
            this.label2 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.dgvScanned)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.numTimeoutSec)).BeginInit();
            this.SuspendLayout();
            // 
            // lblStatus
            // 
            this.lblStatus.Dock = System.Windows.Forms.DockStyle.Top;
            this.lblStatus.Font = new System.Drawing.Font("Segoe UI", 11.5F, System.Drawing.FontStyle.Bold);
            this.lblStatus.Location = new System.Drawing.Point(0, 0);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(1580, 52);
            this.lblStatus.TabIndex = 14;
            this.lblStatus.Text = "CHỜ BẮT ĐẦU...";
            this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblManualTest
            // 
            this.lblManualTest.Location = new System.Drawing.Point(12, 60);
            this.lblManualTest.Name = "lblManualTest";
            this.lblManualTest.Size = new System.Drawing.Size(165, 25);
            this.lblManualTest.TabIndex = 0;
            this.lblManualTest.Text = "Ô test (nhập mã + Enter):";
            this.lblManualTest.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // txtManualTest
            // 
            this.txtManualTest.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txtManualTest.Location = new System.Drawing.Point(182, 58);
            this.txtManualTest.Name = "txtManualTest";
            this.txtManualTest.Size = new System.Drawing.Size(1386, 25);
            this.txtManualTest.TabIndex = 1;
            // 
            // lblPrinter
            // 
            this.lblPrinter.Location = new System.Drawing.Point(12, 94);
            this.lblPrinter.Name = "lblPrinter";
            this.lblPrinter.Size = new System.Drawing.Size(165, 25);
            this.lblPrinter.TabIndex = 2;
            this.lblPrinter.Text = "Máy in (Zebra):";
            this.lblPrinter.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cmbPrinter
            // 
            this.cmbPrinter.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPrinter.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cmbPrinter.Location = new System.Drawing.Point(182, 92);
            this.cmbPrinter.Name = "cmbPrinter";
            this.cmbPrinter.Size = new System.Drawing.Size(590, 25);
            this.cmbPrinter.TabIndex = 3;
            // 
            // lblComPort
            // 
            this.lblComPort.Location = new System.Drawing.Point(12, 128);
            this.lblComPort.Name = "lblComPort";
            this.lblComPort.Size = new System.Drawing.Size(165, 25);
            this.lblComPort.TabIndex = 4;
            this.lblComPort.Text = "Cổng COM máy quét:";
            this.lblComPort.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboComPort
            // 
            this.cboComPort.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cboComPort.Location = new System.Drawing.Point(182, 126);
            this.cboComPort.Name = "cboComPort";
            this.cboComPort.Size = new System.Drawing.Size(495, 25);
            this.cboComPort.TabIndex = 5;
            // 
            // btnRefreshCom
            // 
            this.btnRefreshCom.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnRefreshCom.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.btnRefreshCom.Location = new System.Drawing.Point(683, 126);
            this.btnRefreshCom.Name = "btnRefreshCom";
            this.btnRefreshCom.Size = new System.Drawing.Size(89, 27);
            this.btnRefreshCom.TabIndex = 6;
            this.btnRefreshCom.Text = "Tải lại COM";
            // 
            // dgvScanned
            // 
            this.dgvScanned.AllowUserToAddRows = false;
            this.dgvScanned.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvScanned.Location = new System.Drawing.Point(15, 156);
            this.dgvScanned.Name = "dgvScanned";
            this.dgvScanned.ReadOnly = true;
            this.dgvScanned.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvScanned.Size = new System.Drawing.Size(1553, 278);
            this.dgvScanned.TabIndex = 13;
            // 
            // btnStart
            // 
            this.btnStart.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnStart.Location = new System.Drawing.Point(12, 452);
            this.btnStart.Name = "btnStart";
            this.btnStart.Size = new System.Drawing.Size(100, 38);
            this.btnStart.TabIndex = 12;
            this.btnStart.Text = "Bắt đầu";
            // 
            // btnResume
            // 
            this.btnResume.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnResume.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnResume.Location = new System.Drawing.Point(156, 452);
            this.btnResume.Name = "btnResume";
            this.btnResume.Size = new System.Drawing.Size(105, 38);
            this.btnResume.TabIndex = 11;
            this.btnResume.Text = "Tiếp tục";
            // 
            // btnExportExcel
            // 
            this.btnExportExcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcel.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnExportExcel.Location = new System.Drawing.Point(322, 454);
            this.btnExportExcel.Name = "btnExportExcel";
            this.btnExportExcel.Size = new System.Drawing.Size(138, 38);
            this.btnExportExcel.TabIndex = 10;
            this.btnExportExcel.Text = "Xuất Excel (.xlsx)";
            // 
            // btnClearList
            // 
            this.btnClearList.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnClearList.Location = new System.Drawing.Point(518, 454);
            this.btnClearList.Name = "btnClearList";
            this.btnClearList.Size = new System.Drawing.Size(112, 38);
            this.btnClearList.TabIndex = 9;
            this.btnClearList.Text = "Xóa danh sách";
            // 
            // lblTimeout
            // 
            this.lblTimeout.Location = new System.Drawing.Point(1231, 454);
            this.lblTimeout.Name = "lblTimeout";
            this.lblTimeout.Size = new System.Drawing.Size(265, 22);
            this.lblTimeout.TabIndex = 7;
            this.lblTimeout.Text = "Thời gian delay giữa 2 tem in Chờ / trùng tem (giây):";
            this.lblTimeout.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // numTimeoutSec
            // 
            this.numTimeoutSec.Location = new System.Drawing.Point(1502, 455);
            this.numTimeoutSec.Maximum = new decimal(new int[] {
            999999,
            0,
            0,
            0});
            this.numTimeoutSec.Minimum = new decimal(new int[] {
            1,
            0,
            0,
            0});
            this.numTimeoutSec.Name = "numTimeoutSec";
            this.numTimeoutSec.Size = new System.Drawing.Size(68, 20);
            this.numTimeoutSec.TabIndex = 8;
            this.numTimeoutSec.Value = new decimal(new int[] {
            99999,
            0,
            0,
            0});
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Red;
            this.label1.Location = new System.Drawing.Point(673, 458);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(285, 25);
            this.label1.TabIndex = 15;
            this.label1.Text = "Thời gian hết hạn bản quyền phần mềm:";
            this.label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // _lblLicenseExpire
            // 
            this._lblLicenseExpire.AutoSize = true;
            this._lblLicenseExpire.Cursor = System.Windows.Forms.Cursors.Hand;
            this._lblLicenseExpire.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._lblLicenseExpire.Location = new System.Drawing.Point(955, 462);
            this._lblLicenseExpire.Name = "_lblLicenseExpire";
            this._lblLicenseExpire.Size = new System.Drawing.Size(208, 16);
            this._lblLicenseExpire.TabIndex = 18;
            this._lblLicenseExpire.TabStop = true;
            this._lblLicenseExpire.Text = "01/02/2026 - Còn lại 230 ngày";
            // 
            // chkAutoStart
            // 
            this.chkAutoStart.AutoSize = true;
            this.chkAutoStart.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkAutoStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkAutoStart.Location = new System.Drawing.Point(794, 97);
            this.chkAutoStart.Name = "chkAutoStart";
            this.chkAutoStart.Size = new System.Drawing.Size(176, 20);
            this.chkAutoStart.TabIndex = 19;
            this.chkAutoStart.Text = "Khởi động cùng Windows";
            this.chkAutoStart.UseVisualStyleBackColor = true;
            // 
            // chkShowScanTime
            // 
            this.chkShowScanTime.AutoSize = true;
            this.chkShowScanTime.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkShowScanTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkShowScanTime.Location = new System.Drawing.Point(794, 129);
            this.chkShowScanTime.Name = "chkShowScanTime";
            this.chkShowScanTime.Size = new System.Drawing.Size(162, 20);
            this.chkShowScanTime.TabIndex = 20;
            this.chkShowScanTime.Text = "Tùy chọn hiện thời gian";
            this.chkShowScanTime.UseVisualStyleBackColor = true;
            // 
            // chkEnableDelay
            // 
            this.chkEnableDelay.AutoSize = true;
            this.chkEnableDelay.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkEnableDelay.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkEnableDelay.Location = new System.Drawing.Point(988, 97);
            this.chkEnableDelay.Name = "chkEnableDelay";
            this.chkEnableDelay.Size = new System.Drawing.Size(196, 20);
            this.chkEnableDelay.TabIndex = 22;
            this.chkEnableDelay.Text = "Ẩn thời gian delay giữa 2 tem";
            this.chkEnableDelay.UseVisualStyleBackColor = true;
            // 
            // btnExportExcelHistory
            // 
            this.btnExportExcelHistory.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(192)))), ((int)(((byte)(0)))));
            this.btnExportExcelHistory.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcelHistory.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnExportExcelHistory.ForeColor = System.Drawing.Color.White;
            this.btnExportExcelHistory.Location = new System.Drawing.Point(1333, 111);
            this.btnExportExcelHistory.Name = "btnExportExcelHistory";
            this.btnExportExcelHistory.Size = new System.Drawing.Size(235, 38);
            this.btnExportExcelHistory.TabIndex = 23;
            this.btnExportExcelHistory.Text = "Xuất Excel (.xlsx) Lịch Sử Quét";
            this.btnExportExcelHistory.UseVisualStyleBackColor = false;
            // 
            // label2
            // 
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.IndianRed;
            this.label2.Location = new System.Drawing.Point(1489, 482);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(81, 17);
            this.label2.TabIndex = 24;
            this.label2.Text = "Phiên bản:  V2";
            this.label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // MainForm
            // 
            this.ClientSize = new System.Drawing.Size(1580, 504);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.btnExportExcelHistory);
            this.Controls.Add(this.chkEnableDelay);
            this.Controls.Add(this.chkShowScanTime);
            this.Controls.Add(this.chkAutoStart);
            this.Controls.Add(this._lblLicenseExpire);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.lblManualTest);
            this.Controls.Add(this.txtManualTest);
            this.Controls.Add(this.lblPrinter);
            this.Controls.Add(this.cmbPrinter);
            this.Controls.Add(this.lblComPort);
            this.Controls.Add(this.cboComPort);
            this.Controls.Add(this.btnRefreshCom);
            this.Controls.Add(this.lblTimeout);
            this.Controls.Add(this.numTimeoutSec);
            this.Controls.Add(this.btnClearList);
            this.Controls.Add(this.btnExportExcel);
            this.Controls.Add(this.btnResume);
            this.Controls.Add(this.btnStart);
            this.Controls.Add(this.dgvScanned);
            this.Controls.Add(this.lblStatus);
            this.Name = "MainForm";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Quét Tem Máy In -> Danh Sách & Xuất Excel";
            this.TopMost = true;
            ((System.ComponentModel.ISupportInitialize)(this.dgvScanned)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.numTimeoutSec)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        private Label label1;
        private LinkLabel _lblLicenseExpire;
        private CheckBox chkAutoStart;
        private CheckBox chkShowScanTime;
        private CheckBox chkEnableDelay;
        private Button btnExportExcelHistory;
        private Label label2;
    }
}