using System.Drawing;
using System.Windows.Forms;

namespace WFAAutoScanData
{
    partial class MainForm
    {
        private System.ComponentModel.IContainer components = null;

        // 1. Khai báo các Control tiêu chuẩn
        private Label lblStatus;
        private Label lblManualTest;
        private TextBox txtManualTest;
        private Label lblPrinter;
        private ComboBox cmbPrinter;
        private Label lblComPort;
        private ComboBox cboComPort;
        private Button btnRefreshCom;
        private DataGridView dgvScanned;
        private Label lblTimeout;
        private NumericUpDown numTimeoutSec;
        private Label label1;
        private LinkLabel _lblLicenseExpire;
        private CheckBox chkAutoStart;
        private CheckBox chkShowScanTime;
        private CheckBox chkEnableDelay;
        private Label label2;
        private DateTimePicker dtpFromDate;
        private Label label4;
        private Label label3;
        private DateTimePicker dtpToDate;
        private TextBox txtStartCode;
        private Label label5;

        // 2. Khai báo các nút bấm bo góc RJButton (chỉ khai báo đúng 1 lần duy nhất)
        private CustomControls.RJControls.RJButton btnStart;
        private CustomControls.RJControls.RJButton btnStop;
        private CustomControls.RJControls.RJButton btnResume;
        private CustomControls.RJControls.RJButton btnExportExcel;
        private CustomControls.RJControls.RJButton btnExportDebt;
        private CustomControls.RJControls.RJButton btnClearList;
        private CustomControls.RJControls.RJButton btnSaveStartCode;
        private CustomControls.RJControls.RJButton btnExportExcelHistory;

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
            this.lblTimeout = new System.Windows.Forms.Label();
            this.numTimeoutSec = new System.Windows.Forms.NumericUpDown();
            this.label1 = new System.Windows.Forms.Label();
            this._lblLicenseExpire = new System.Windows.Forms.LinkLabel();
            this.chkAutoStart = new System.Windows.Forms.CheckBox();
            this.chkShowScanTime = new System.Windows.Forms.CheckBox();
            this.chkEnableDelay = new System.Windows.Forms.CheckBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.dtpToDate = new System.Windows.Forms.DateTimePicker();
            this.dtpFromDate = new System.Windows.Forms.DateTimePicker();
            this.txtStartCode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.btnExportDebtByDate = new CustomControls.RJControls.RJButton();
            this.btnSaveStartCode = new CustomControls.RJControls.RJButton();
            this.btnStop = new CustomControls.RJControls.RJButton();
            this.btnExportExcelHistory = new CustomControls.RJControls.RJButton();
            this.btnExportDebt = new CustomControls.RJControls.RJButton();
            this.btnClearList = new CustomControls.RJControls.RJButton();
            this.btnExportExcel = new CustomControls.RJControls.RJButton();
            this.btnResume = new CustomControls.RJControls.RJButton();
            this.btnStart = new CustomControls.RJControls.RJButton();
            ((System.ComponentModel.ISupportInitialize)(this.dgvScanned)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.numTimeoutSec)).BeginInit();
            this.SuspendLayout();
            // 
            // lblStatus
            // 
            this.lblStatus.Dock = System.Windows.Forms.DockStyle.Top;
            this.lblStatus.Font = new System.Drawing.Font("Segoe UI", 12F, System.Drawing.FontStyle.Bold);
            this.lblStatus.Location = new System.Drawing.Point(0, 0);
            this.lblStatus.Name = "lblStatus";
            this.lblStatus.Size = new System.Drawing.Size(1580, 48);
            this.lblStatus.TabIndex = 14;
            this.lblStatus.Text = "CHỜ BẮT ĐẦU...";
            this.lblStatus.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // lblManualTest
            // 
            this.lblManualTest.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.lblManualTest.Location = new System.Drawing.Point(15, 62);
            this.lblManualTest.Name = "lblManualTest";
            this.lblManualTest.Size = new System.Drawing.Size(166, 25);
            this.lblManualTest.TabIndex = 0;
            this.lblManualTest.Text = "Mã hàng (nhập mã + Enter):";
            this.lblManualTest.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // txtManualTest
            // 
            this.txtManualTest.Font = new System.Drawing.Font("Segoe UI", 10F);
            this.txtManualTest.Location = new System.Drawing.Point(187, 60);
            this.txtManualTest.Name = "txtManualTest";
            this.txtManualTest.Size = new System.Drawing.Size(1378, 25);
            this.txtManualTest.TabIndex = 1;
            // 
            // lblPrinter
            // 
            this.lblPrinter.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.lblPrinter.Location = new System.Drawing.Point(730, 97);
            this.lblPrinter.Name = "lblPrinter";
            this.lblPrinter.Size = new System.Drawing.Size(100, 25);
            this.lblPrinter.TabIndex = 2;
            this.lblPrinter.Text = "Máy in (Zebra):";
            this.lblPrinter.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cmbPrinter
            // 
            this.cmbPrinter.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPrinter.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cmbPrinter.Location = new System.Drawing.Point(840, 95);
            this.cmbPrinter.Name = "cmbPrinter";
            this.cmbPrinter.Size = new System.Drawing.Size(260, 25);
            this.cmbPrinter.TabIndex = 3;
            // 
            // lblComPort
            // 
            this.lblComPort.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.lblComPort.Location = new System.Drawing.Point(15, 97);
            this.lblComPort.Name = "lblComPort";
            this.lblComPort.Size = new System.Drawing.Size(150, 25);
            this.lblComPort.TabIndex = 4;
            this.lblComPort.Text = "Cổng COM máy quét:";
            this.lblComPort.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboComPort
            // 
            this.cboComPort.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cboComPort.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cboComPort.Location = new System.Drawing.Point(187, 95);
            this.cboComPort.Name = "cboComPort";
            this.cboComPort.Size = new System.Drawing.Size(422, 25);
            this.cboComPort.TabIndex = 5;
            // 
            // btnRefreshCom
            // 
            this.btnRefreshCom.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnRefreshCom.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.btnRefreshCom.Location = new System.Drawing.Point(615, 93);
            this.btnRefreshCom.Name = "btnRefreshCom";
            this.btnRefreshCom.Size = new System.Drawing.Size(90, 27);
            this.btnRefreshCom.TabIndex = 6;
            this.btnRefreshCom.Text = "Tải lại COM";
            this.btnRefreshCom.UseVisualStyleBackColor = true;
            // 
            // dgvScanned
            // 
            this.dgvScanned.AllowUserToAddRows = false;
            this.dgvScanned.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvScanned.Location = new System.Drawing.Point(4, 165);
            this.dgvScanned.Name = "dgvScanned";
            this.dgvScanned.ReadOnly = true;
            this.dgvScanned.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvScanned.Size = new System.Drawing.Size(1566, 325);
            this.dgvScanned.TabIndex = 13;
            // 
            // lblTimeout
            // 
            this.lblTimeout.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.lblTimeout.Location = new System.Drawing.Point(1210, 512);
            this.lblTimeout.Name = "lblTimeout";
            this.lblTimeout.Size = new System.Drawing.Size(280, 22);
            this.lblTimeout.TabIndex = 7;
            this.lblTimeout.Text = "Thời gian delay giữa 2 tem in Chờ / trùng tem (giây):";
            this.lblTimeout.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // numTimeoutSec
            // 
            this.numTimeoutSec.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.numTimeoutSec.Location = new System.Drawing.Point(1495, 510);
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
            this.numTimeoutSec.Size = new System.Drawing.Size(75, 24);
            this.numTimeoutSec.TabIndex = 8;
            this.numTimeoutSec.Value = new decimal(new int[] {
            99999,
            0,
            0,
            0});
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.label1.ForeColor = System.Drawing.Color.Red;
            this.label1.Location = new System.Drawing.Point(684, 131);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(237, 22);
            this.label1.TabIndex = 15;
            this.label1.Text = "Thời gian hết hạn bản quyền phần mềm:";
            this.label1.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // _lblLicenseExpire
            // 
            this._lblLicenseExpire.AutoSize = true;
            this._lblLicenseExpire.Cursor = System.Windows.Forms.Cursors.Hand;
            this._lblLicenseExpire.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this._lblLicenseExpire.Location = new System.Drawing.Point(927, 136);
            this._lblLicenseExpire.Name = "_lblLicenseExpire";
            this._lblLicenseExpire.Size = new System.Drawing.Size(173, 15);
            this._lblLicenseExpire.TabIndex = 18;
            this._lblLicenseExpire.TabStop = true;
            this._lblLicenseExpire.Text = "01/02/2026 - Còn lại 230 ngày";
            // 
            // chkAutoStart
            // 
            this.chkAutoStart.AutoSize = true;
            this.chkAutoStart.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkAutoStart.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.chkAutoStart.Location = new System.Drawing.Point(240, 135);
            this.chkAutoStart.Name = "chkAutoStart";
            this.chkAutoStart.Size = new System.Drawing.Size(163, 19);
            this.chkAutoStart.TabIndex = 19;
            this.chkAutoStart.Text = "Khởi động cùng Windows";
            this.chkAutoStart.UseVisualStyleBackColor = true;
            // 
            // chkShowScanTime
            // 
            this.chkShowScanTime.AutoSize = true;
            this.chkShowScanTime.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkShowScanTime.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.chkShowScanTime.Location = new System.Drawing.Point(440, 135);
            this.chkShowScanTime.Name = "chkShowScanTime";
            this.chkShowScanTime.Size = new System.Drawing.Size(152, 19);
            this.chkShowScanTime.TabIndex = 20;
            this.chkShowScanTime.Text = "Tùy chọn hiện thời gian";
            this.chkShowScanTime.UseVisualStyleBackColor = true;
            // 
            // chkEnableDelay
            // 
            this.chkEnableDelay.AutoSize = true;
            this.chkEnableDelay.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkEnableDelay.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.chkEnableDelay.Location = new System.Drawing.Point(15, 135);
            this.chkEnableDelay.Name = "chkEnableDelay";
            this.chkEnableDelay.Size = new System.Drawing.Size(181, 19);
            this.chkEnableDelay.TabIndex = 22;
            this.chkEnableDelay.Text = "Ẩn thời gian delay giữa 2 tem";
            this.chkEnableDelay.UseVisualStyleBackColor = true;
            // 
            // label2
            // 
            this.label2.Font = new System.Drawing.Font("Segoe UI", 8F, System.Drawing.FontStyle.Italic);
            this.label2.ForeColor = System.Drawing.Color.IndianRed;
            this.label2.Location = new System.Drawing.Point(1489, 532);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(81, 15);
            this.label2.TabIndex = 24;
            this.label2.Text = "Phiên bản:  V2";
            this.label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // label4
            // 
            this.label4.Location = new System.Drawing.Point(1320, 135);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(15, 22);
            this.label4.TabIndex = 27;
            this.label4.Text = "~";
            this.label4.TextAlign = System.Drawing.ContentAlignment.MiddleCenter;
            // 
            // label3
            // 
            this.label3.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.label3.Location = new System.Drawing.Point(1120, 135);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(90, 22);
            this.label3.TabIndex = 26;
            this.label3.Text = "Thời gian lọc:";
            this.label3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // dtpToDate
            // 
            this.dtpToDate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtpToDate.CustomFormat = "dd-MM-yyyy";
            this.dtpToDate.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.dtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpToDate.Location = new System.Drawing.Point(1340, 133);
            this.dtpToDate.Name = "dtpToDate";
            this.dtpToDate.Size = new System.Drawing.Size(100, 23);
            this.dtpToDate.TabIndex = 1;
            // 
            // dtpFromDate
            // 
            this.dtpFromDate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtpFromDate.CustomFormat = "dd-MM-yyyy";
            this.dtpFromDate.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.dtpFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpFromDate.Location = new System.Drawing.Point(1215, 133);
            this.dtpFromDate.Name = "dtpFromDate";
            this.dtpFromDate.Size = new System.Drawing.Size(100, 23);
            this.dtpFromDate.TabIndex = 0;
            // 
            // txtStartCode
            // 
            this.txtStartCode.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.txtStartCode.Location = new System.Drawing.Point(1215, 95);
            this.txtStartCode.Name = "txtStartCode";
            this.txtStartCode.ReadOnly = true;
            this.txtStartCode.Size = new System.Drawing.Size(70, 24);
            this.txtStartCode.TabIndex = 28;
            this.txtStartCode.Text = "A001";
            this.txtStartCode.TextAlign = System.Windows.Forms.HorizontalAlignment.Center;
            // 
            // label5
            // 
            this.label5.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.label5.Location = new System.Drawing.Point(1110, 97);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(90, 22);
            this.label5.TabIndex = 29;
            this.label5.Text = "Mã bắt đầu:";
            this.label5.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // btnExportDebtByDate
            // 
            this.btnExportDebtByDate.BackColor = System.Drawing.Color.DarkOrange;
            this.btnExportDebtByDate.BackgroundColor = System.Drawing.Color.DarkOrange;
            this.btnExportDebtByDate.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportDebtByDate.BorderRadius = 5;
            this.btnExportDebtByDate.BorderSize = 0;
            this.btnExportDebtByDate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportDebtByDate.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnExportDebtByDate.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnExportDebtByDate.FlatAppearance.BorderSize = 0;
            this.btnExportDebtByDate.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportDebtByDate.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.btnExportDebtByDate.ForeColor = System.Drawing.Color.White;
            this.btnExportDebtByDate.HoverColor = System.Drawing.Color.Empty;
            this.btnExportDebtByDate.Location = new System.Drawing.Point(1393, 95);
            this.btnExportDebtByDate.Name = "btnExportDebtByDate";
            this.btnExportDebtByDate.Size = new System.Drawing.Size(172, 28);
            this.btnExportDebtByDate.TabIndex = 37;
            this.btnExportDebtByDate.Text = "Xuất lịch sự tem nợ";
            this.btnExportDebtByDate.TextColor = System.Drawing.Color.White;
            this.btnExportDebtByDate.UseVisualStyleBackColor = false;
            // 
            // btnSaveStartCode
            // 
            this.btnSaveStartCode.BackColor = System.Drawing.Color.DodgerBlue;
            this.btnSaveStartCode.BackgroundColor = System.Drawing.Color.DodgerBlue;
            this.btnSaveStartCode.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnSaveStartCode.BorderRadius = 5;
            this.btnSaveStartCode.BorderSize = 0;
            this.btnSaveStartCode.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnSaveStartCode.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnSaveStartCode.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnSaveStartCode.FlatAppearance.BorderSize = 0;
            this.btnSaveStartCode.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSaveStartCode.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.btnSaveStartCode.ForeColor = System.Drawing.Color.White;
            this.btnSaveStartCode.HoverColor = System.Drawing.Color.Empty;
            this.btnSaveStartCode.Location = new System.Drawing.Point(1290, 94);
            this.btnSaveStartCode.Name = "btnSaveStartCode";
            this.btnSaveStartCode.Size = new System.Drawing.Size(55, 26);
            this.btnSaveStartCode.TabIndex = 36;
            this.btnSaveStartCode.Text = "Lưu";
            this.btnSaveStartCode.TextColor = System.Drawing.Color.White;
            this.btnSaveStartCode.UseVisualStyleBackColor = false;
            // 
            // btnStop
            // 
            this.btnStop.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(231)))), ((int)(((byte)(76)))), ((int)(((byte)(60)))));
            this.btnStop.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(231)))), ((int)(((byte)(76)))), ((int)(((byte)(60)))));
            this.btnStop.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnStop.BorderRadius = 5;
            this.btnStop.BorderSize = 0;
            this.btnStop.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnStop.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnStop.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnStop.FlatAppearance.BorderSize = 0;
            this.btnStop.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnStop.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnStop.ForeColor = System.Drawing.Color.White;
            this.btnStop.HoverColor = System.Drawing.Color.Empty;
            this.btnStop.Location = new System.Drawing.Point(120, 505);
            this.btnStop.Name = "btnStop";
            this.btnStop.Size = new System.Drawing.Size(80, 36);
            this.btnStop.TabIndex = 35;
            this.btnStop.Text = "Dừng";
            this.btnStop.TextColor = System.Drawing.Color.White;
            this.btnStop.UseVisualStyleBackColor = false;
            // 
            // btnExportExcelHistory
            // 
            this.btnExportExcelHistory.BackColor = System.Drawing.Color.ForestGreen;
            this.btnExportExcelHistory.BackgroundColor = System.Drawing.Color.ForestGreen;
            this.btnExportExcelHistory.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportExcelHistory.BorderRadius = 5;
            this.btnExportExcelHistory.BorderSize = 0;
            this.btnExportExcelHistory.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcelHistory.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnExportExcelHistory.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnExportExcelHistory.FlatAppearance.BorderSize = 0;
            this.btnExportExcelHistory.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportExcelHistory.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Bold);
            this.btnExportExcelHistory.ForeColor = System.Drawing.Color.White;
            this.btnExportExcelHistory.HoverColor = System.Drawing.Color.Empty;
            this.btnExportExcelHistory.Location = new System.Drawing.Point(1455, 131);
            this.btnExportExcelHistory.Name = "btnExportExcelHistory";
            this.btnExportExcelHistory.Size = new System.Drawing.Size(110, 28);
            this.btnExportExcelHistory.TabIndex = 33;
            this.btnExportExcelHistory.Text = "Xuất lịch sử";
            this.btnExportExcelHistory.TextColor = System.Drawing.Color.White;
            this.btnExportExcelHistory.UseVisualStyleBackColor = false;
            // 
            // btnExportDebt
            // 
            this.btnExportDebt.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(230)))), ((int)(((byte)(126)))), ((int)(((byte)(34)))));
            this.btnExportDebt.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(230)))), ((int)(((byte)(126)))), ((int)(((byte)(34)))));
            this.btnExportDebt.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportDebt.BorderRadius = 5;
            this.btnExportDebt.BorderSize = 0;
            this.btnExportDebt.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportDebt.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnExportDebt.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnExportDebt.FlatAppearance.BorderSize = 0;
            this.btnExportDebt.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportDebt.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnExportDebt.ForeColor = System.Drawing.Color.White;
            this.btnExportDebt.HoverColor = System.Drawing.Color.Empty;
            this.btnExportDebt.Location = new System.Drawing.Point(455, 505);
            this.btnExportDebt.Name = "btnExportDebt";
            this.btnExportDebt.Size = new System.Drawing.Size(120, 36);
            this.btnExportDebt.TabIndex = 32;
            this.btnExportDebt.Text = "Xuất tem nợ";
            this.btnExportDebt.TextColor = System.Drawing.Color.White;
            this.btnExportDebt.UseVisualStyleBackColor = false;
            // 
            // btnClearList
            // 
            this.btnClearList.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(149)))), ((int)(((byte)(165)))), ((int)(((byte)(166)))));
            this.btnClearList.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(149)))), ((int)(((byte)(165)))), ((int)(((byte)(166)))));
            this.btnClearList.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnClearList.BorderRadius = 5;
            this.btnClearList.BorderSize = 0;
            this.btnClearList.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnClearList.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnClearList.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnClearList.FlatAppearance.BorderSize = 0;
            this.btnClearList.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnClearList.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnClearList.ForeColor = System.Drawing.Color.White;
            this.btnClearList.HoverColor = System.Drawing.Color.Empty;
            this.btnClearList.Location = new System.Drawing.Point(580, 505);
            this.btnClearList.Name = "btnClearList";
            this.btnClearList.Size = new System.Drawing.Size(130, 36);
            this.btnClearList.TabIndex = 9;
            this.btnClearList.Text = "Xóa danh sách";
            this.btnClearList.TextColor = System.Drawing.Color.White;
            this.btnClearList.UseVisualStyleBackColor = false;
            // 
            // btnExportExcel
            // 
            this.btnExportExcel.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(30)))), ((int)(((byte)(132)))), ((int)(((byte)(73)))));
            this.btnExportExcel.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(30)))), ((int)(((byte)(132)))), ((int)(((byte)(73)))));
            this.btnExportExcel.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportExcel.BorderRadius = 5;
            this.btnExportExcel.BorderSize = 0;
            this.btnExportExcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcel.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnExportExcel.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnExportExcel.FlatAppearance.BorderSize = 0;
            this.btnExportExcel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportExcel.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnExportExcel.ForeColor = System.Drawing.Color.White;
            this.btnExportExcel.HoverColor = System.Drawing.Color.Empty;
            this.btnExportExcel.Location = new System.Drawing.Point(310, 505);
            this.btnExportExcel.Name = "btnExportExcel";
            this.btnExportExcel.Size = new System.Drawing.Size(140, 36);
            this.btnExportExcel.TabIndex = 10;
            this.btnExportExcel.Text = "Xuất Excel (.xlsx)";
            this.btnExportExcel.TextColor = System.Drawing.Color.White;
            this.btnExportExcel.UseVisualStyleBackColor = false;
            // 
            // btnResume
            // 
            this.btnResume.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(52)))), ((int)(((byte)(152)))), ((int)(((byte)(219)))));
            this.btnResume.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(52)))), ((int)(((byte)(152)))), ((int)(((byte)(219)))));
            this.btnResume.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnResume.BorderRadius = 5;
            this.btnResume.BorderSize = 0;
            this.btnResume.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnResume.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnResume.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnResume.FlatAppearance.BorderSize = 0;
            this.btnResume.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnResume.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnResume.ForeColor = System.Drawing.Color.White;
            this.btnResume.HoverColor = System.Drawing.Color.Empty;
            this.btnResume.Location = new System.Drawing.Point(205, 505);
            this.btnResume.Name = "btnResume";
            this.btnResume.Size = new System.Drawing.Size(100, 36);
            this.btnResume.TabIndex = 11;
            this.btnResume.Text = "Tiếp tục";
            this.btnResume.TextColor = System.Drawing.Color.White;
            this.btnResume.UseVisualStyleBackColor = false;
            // 
            // btnStart
            // 
            this.btnStart.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(46)))), ((int)(((byte)(204)))), ((int)(((byte)(113)))));
            this.btnStart.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(46)))), ((int)(((byte)(204)))), ((int)(((byte)(113)))));
            this.btnStart.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnStart.BorderRadius = 5;
            this.btnStart.BorderSize = 0;
            this.btnStart.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnStart.DisabledBackColor = System.Drawing.Color.FromArgb(((int)(((byte)(203)))), ((int)(((byte)(213)))), ((int)(((byte)(225)))));
            this.btnStart.DisabledForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(100)))), ((int)(((byte)(116)))), ((int)(((byte)(139)))));
            this.btnStart.FlatAppearance.BorderSize = 0;
            this.btnStart.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnStart.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnStart.ForeColor = System.Drawing.Color.White;
            this.btnStart.HoverColor = System.Drawing.Color.Empty;
            this.btnStart.Location = new System.Drawing.Point(15, 505);
            this.btnStart.Name = "btnStart";
            this.btnStart.Size = new System.Drawing.Size(100, 36);
            this.btnStart.TabIndex = 12;
            this.btnStart.Text = "Bắt đầu";
            this.btnStart.TextColor = System.Drawing.Color.White;
            this.btnStart.UseVisualStyleBackColor = false;
            // 
            // MainForm
            // 
            this.ClientSize = new System.Drawing.Size(1580, 551);
            this.Controls.Add(this.btnExportDebtByDate);
            this.Controls.Add(this.btnSaveStartCode);
            this.Controls.Add(this.btnStop);
            this.Controls.Add(this.btnExportExcelHistory);
            this.Controls.Add(this.btnExportDebt);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.txtStartCode);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.dtpToDate);
            this.Controls.Add(this.dtpFromDate);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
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
            this.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Name = "MainForm";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Quét Tem Máy In -> Danh Sách & Xuất Excel";
            this.TopMost = true;
            ((System.ComponentModel.ISupportInitialize)(this.dgvScanned)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.numTimeoutSec)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        private CustomControls.RJControls.RJButton btnExportDebtByDate;
    }
}
