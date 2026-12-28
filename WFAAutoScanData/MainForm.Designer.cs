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
            this.label2 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.dtpToDate = new System.Windows.Forms.DateTimePicker();
            this.dtpFromDate = new System.Windows.Forms.DateTimePicker();
            this.txtStartCode = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.btnSaveStartCode = new CustomControls.RJControls.RJButton();
            this.btnStop = new CustomControls.RJControls.RJButton();
            this.btnExportExcelHistory = new CustomControls.RJControls.RJButton();
            this.btnExportDebt = new CustomControls.RJControls.RJButton();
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
            this.lblPrinter.Location = new System.Drawing.Point(12, 120);
            this.lblPrinter.Name = "lblPrinter";
            this.lblPrinter.Size = new System.Drawing.Size(130, 25);
            this.lblPrinter.TabIndex = 2;
            this.lblPrinter.Text = "Máy in (Zebra):";
            this.lblPrinter.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cmbPrinter
            // 
            this.cmbPrinter.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cmbPrinter.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cmbPrinter.Location = new System.Drawing.Point(182, 120);
            this.cmbPrinter.Name = "cmbPrinter";
            this.cmbPrinter.Size = new System.Drawing.Size(361, 25);
            this.cmbPrinter.TabIndex = 3;
            // 
            // lblComPort
            // 
            this.lblComPort.Location = new System.Drawing.Point(12, 91);
            this.lblComPort.Name = "lblComPort";
            this.lblComPort.Size = new System.Drawing.Size(165, 25);
            this.lblComPort.TabIndex = 4;
            this.lblComPort.Text = "Cổng COM máy quét:";
            this.lblComPort.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // cboComPort
            // 
            this.cboComPort.Font = new System.Drawing.Font("Segoe UI", 9.5F);
            this.cboComPort.Location = new System.Drawing.Point(182, 89);
            this.cboComPort.Name = "cboComPort";
            this.cboComPort.Size = new System.Drawing.Size(432, 25);
            this.cboComPort.TabIndex = 5;
            // 
            // btnRefreshCom
            // 
            this.btnRefreshCom.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnRefreshCom.Font = new System.Drawing.Font("Segoe UI", 9F);
            this.btnRefreshCom.Location = new System.Drawing.Point(627, 89);
            this.btnRefreshCom.Name = "btnRefreshCom";
            this.btnRefreshCom.Size = new System.Drawing.Size(89, 27);
            this.btnRefreshCom.TabIndex = 6;
            this.btnRefreshCom.Text = "Tải lại COM";
            // 
            // dgvScanned
            // 
            this.dgvScanned.AllowUserToAddRows = false;
            this.dgvScanned.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.Fill;
            this.dgvScanned.Location = new System.Drawing.Point(4, 185);
            this.dgvScanned.Name = "dgvScanned";
            this.dgvScanned.ReadOnly = true;
            this.dgvScanned.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.dgvScanned.Size = new System.Drawing.Size(1566, 298);
            this.dgvScanned.TabIndex = 13;
            // 
            // btnStart
            // 
            this.btnStart.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnStart.Location = new System.Drawing.Point(15, 501);
            this.btnStart.Name = "btnStart";
            this.btnStart.Size = new System.Drawing.Size(100, 38);
            this.btnStart.TabIndex = 12;
            this.btnStart.Text = "Bắt đầu";
            // 
            // btnResume
            // 
            this.btnResume.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnResume.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnResume.Location = new System.Drawing.Point(131, 501);
            this.btnResume.Name = "btnResume";
            this.btnResume.Size = new System.Drawing.Size(105, 38);
            this.btnResume.TabIndex = 11;
            this.btnResume.Text = "Tiếp tục";
            // 
            // btnExportExcel
            // 
            this.btnExportExcel.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcel.Font = new System.Drawing.Font("Segoe UI", 9.5F, System.Drawing.FontStyle.Bold);
            this.btnExportExcel.Location = new System.Drawing.Point(244, 500);
            this.btnExportExcel.Name = "btnExportExcel";
            this.btnExportExcel.Size = new System.Drawing.Size(138, 38);
            this.btnExportExcel.TabIndex = 10;
            this.btnExportExcel.Text = "Xuất Excel (.xlsx)";
            // 
            // btnClearList
            // 
            this.btnClearList.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnClearList.Location = new System.Drawing.Point(520, 501);
            this.btnClearList.Name = "btnClearList";
            this.btnClearList.Size = new System.Drawing.Size(112, 38);
            this.btnClearList.TabIndex = 9;
            this.btnClearList.Text = "Xóa danh sách";
            // 
            // lblTimeout
            // 
            this.lblTimeout.Location = new System.Drawing.Point(1231, 501);
            this.lblTimeout.Name = "lblTimeout";
            this.lblTimeout.Size = new System.Drawing.Size(265, 22);
            this.lblTimeout.TabIndex = 7;
            this.lblTimeout.Text = "Thời gian delay giữa 2 tem in Chờ / trùng tem (giây):";
            this.lblTimeout.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // numTimeoutSec
            // 
            this.numTimeoutSec.Location = new System.Drawing.Point(1502, 502);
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
            this.numTimeoutSec.Size = new System.Drawing.Size(68, 23);
            this.numTimeoutSec.TabIndex = 8;
            this.numTimeoutSec.Value = new decimal(new int[] {
            99999,
            0,
            0,
            0});
            // 
            // label1
            // 
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Red;
            this.label1.Location = new System.Drawing.Point(735, 510);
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
            this._lblLicenseExpire.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._lblLicenseExpire.Location = new System.Drawing.Point(1026, 515);
            this._lblLicenseExpire.Name = "_lblLicenseExpire";
            this._lblLicenseExpire.Size = new System.Drawing.Size(199, 15);
            this._lblLicenseExpire.TabIndex = 18;
            this._lblLicenseExpire.TabStop = true;
            this._lblLicenseExpire.Text = "01/02/2026 - Còn lại 230 ngày";
            // 
            // chkAutoStart
            // 
            this.chkAutoStart.AutoSize = true;
            this.chkAutoStart.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkAutoStart.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkAutoStart.Location = new System.Drawing.Point(244, 159);
            this.chkAutoStart.Name = "chkAutoStart";
            this.chkAutoStart.Size = new System.Drawing.Size(165, 19);
            this.chkAutoStart.TabIndex = 19;
            this.chkAutoStart.Text = "Khởi động cùng Windows";
            this.chkAutoStart.UseVisualStyleBackColor = true;
            // 
            // chkShowScanTime
            // 
            this.chkShowScanTime.AutoSize = true;
            this.chkShowScanTime.Cursor = System.Windows.Forms.Cursors.Hand;
            this.chkShowScanTime.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkShowScanTime.Location = new System.Drawing.Point(442, 159);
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
            this.chkEnableDelay.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.chkEnableDelay.Location = new System.Drawing.Point(15, 159);
            this.chkEnableDelay.Name = "chkEnableDelay";
            this.chkEnableDelay.Size = new System.Drawing.Size(183, 19);
            this.chkEnableDelay.TabIndex = 22;
            this.chkEnableDelay.Text = "Ẩn thời gian delay giữa 2 tem";
            this.chkEnableDelay.UseVisualStyleBackColor = true;
            // 
            // label2
            // 
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.IndianRed;
            this.label2.Location = new System.Drawing.Point(1489, 529);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(81, 17);
            this.label2.TabIndex = 24;
            this.label2.Text = "Phiên bản:  V2";
            this.label2.TextAlign = System.Drawing.ContentAlignment.MiddleLeft;
            // 
            // label4
            // 
            this.label4.Location = new System.Drawing.Point(1453, 99);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(17, 22);
            this.label4.TabIndex = 27;
            this.label4.Text = "~";
            this.label4.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // label3
            // 
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(1251, 96);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(98, 22);
            this.label3.TabIndex = 26;
            this.label3.Text = "Thời gian lọc: ";
            this.label3.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // dtpToDate
            // 
            this.dtpToDate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtpToDate.CustomFormat = "dd-MM-yyyy";
            this.dtpToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpToDate.Location = new System.Drawing.Point(1476, 98);
            this.dtpToDate.Name = "dtpToDate";
            this.dtpToDate.Size = new System.Drawing.Size(92, 21);
            this.dtpToDate.TabIndex = 1;
            // 
            // dtpFromDate
            // 
            this.dtpFromDate.Cursor = System.Windows.Forms.Cursors.Hand;
            this.dtpFromDate.CustomFormat = "dd-MM-yyyy";
            this.dtpFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dtpFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpFromDate.Location = new System.Drawing.Point(1355, 99);
            this.dtpFromDate.Name = "dtpFromDate";
            this.dtpFromDate.Size = new System.Drawing.Size(92, 21);
            this.dtpFromDate.TabIndex = 0;
            // 
            // txtStartCode
            // 
            this.txtStartCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtStartCode.Location = new System.Drawing.Point(653, 122);
            this.txtStartCode.Name = "txtStartCode";
            this.txtStartCode.ReadOnly = true;
            this.txtStartCode.Size = new System.Drawing.Size(100, 22);
            this.txtStartCode.TabIndex = 28;
            this.txtStartCode.Text = "A001";
            // 
            // label5
            // 
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(549, 120);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(98, 22);
            this.label5.TabIndex = 29;
            this.label5.Text = "Mã bắt đầu";
            this.label5.TextAlign = System.Drawing.ContentAlignment.MiddleRight;
            // 
            // btnSaveStartCode
            // 
            this.btnSaveStartCode.BackColor = System.Drawing.Color.LightSkyBlue;
            this.btnSaveStartCode.BackgroundColor = System.Drawing.Color.LightSkyBlue;
            this.btnSaveStartCode.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnSaveStartCode.BorderRadius = 10;
            this.btnSaveStartCode.BorderSize = 0;
            this.btnSaveStartCode.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnSaveStartCode.FlatAppearance.BorderSize = 0;
            this.btnSaveStartCode.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnSaveStartCode.ForeColor = System.Drawing.Color.White;
            this.btnSaveStartCode.HoverColor = System.Drawing.Color.Empty;
            this.btnSaveStartCode.Image = global::WFAAutoScanData.Properties.Resources.diskette;
            this.btnSaveStartCode.Location = new System.Drawing.Point(753, 117);
            this.btnSaveStartCode.Name = "btnSaveStartCode";
            this.btnSaveStartCode.Size = new System.Drawing.Size(30, 30);
            this.btnSaveStartCode.TabIndex = 36;
            this.btnSaveStartCode.TextColor = System.Drawing.Color.White;
            this.btnSaveStartCode.UseVisualStyleBackColor = false;
            this.btnSaveStartCode.Click += new System.EventHandler(this.btnSaveStartCode_Click);
            // 
            // btnStop
            // 
            this.btnStop.BackColor = System.Drawing.Color.Khaki;
            this.btnStop.BackgroundColor = System.Drawing.Color.Khaki;
            this.btnStop.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnStop.BorderRadius = 0;
            this.btnStop.BorderSize = 0;
            this.btnStop.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnStop.FlatAppearance.BorderSize = 0;
            this.btnStop.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnStop.ForeColor = System.Drawing.Color.Black;
            this.btnStop.HoverColor = System.Drawing.Color.Empty;
            this.btnStop.Location = new System.Drawing.Point(638, 502);
            this.btnStop.Name = "btnStop";
            this.btnStop.Size = new System.Drawing.Size(78, 37);
            this.btnStop.TabIndex = 35;
            this.btnStop.Text = "Dừng";
            this.btnStop.TextColor = System.Drawing.Color.Black;
            this.btnStop.UseVisualStyleBackColor = false;
            // 
            // btnExportExcelHistory
            // 
            this.btnExportExcelHistory.BackColor = System.Drawing.Color.LimeGreen;
            this.btnExportExcelHistory.BackgroundColor = System.Drawing.Color.LimeGreen;
            this.btnExportExcelHistory.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportExcelHistory.BorderRadius = 0;
            this.btnExportExcelHistory.BorderSize = 0;
            this.btnExportExcelHistory.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportExcelHistory.FlatAppearance.BorderSize = 0;
            this.btnExportExcelHistory.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportExcelHistory.ForeColor = System.Drawing.Color.Black;
            this.btnExportExcelHistory.HoverColor = System.Drawing.Color.Empty;
            this.btnExportExcelHistory.Location = new System.Drawing.Point(1464, 128);
            this.btnExportExcelHistory.Name = "btnExportExcelHistory";
            this.btnExportExcelHistory.Size = new System.Drawing.Size(104, 43);
            this.btnExportExcelHistory.TabIndex = 33;
            this.btnExportExcelHistory.Text = "Xuất lịch sử";
            this.btnExportExcelHistory.TextColor = System.Drawing.Color.Black;
            this.btnExportExcelHistory.UseVisualStyleBackColor = false;
            // 
            // btnExportDebt
            // 
            this.btnExportDebt.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(128)))));
            this.btnExportDebt.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(128)))), ((int)(((byte)(128)))));
            this.btnExportDebt.BorderColor = System.Drawing.Color.PaleVioletRed;
            this.btnExportDebt.BorderRadius = 0;
            this.btnExportDebt.BorderSize = 0;
            this.btnExportDebt.Cursor = System.Windows.Forms.Cursors.Hand;
            this.btnExportDebt.FlatAppearance.BorderSize = 0;
            this.btnExportDebt.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnExportDebt.ForeColor = System.Drawing.Color.Black;
            this.btnExportDebt.HoverColor = System.Drawing.Color.Empty;
            this.btnExportDebt.Location = new System.Drawing.Point(397, 501);
            this.btnExportDebt.Name = "btnExportDebt";
            this.btnExportDebt.Size = new System.Drawing.Size(104, 38);
            this.btnExportDebt.TabIndex = 32;
            this.btnExportDebt.Text = "Xuất tem nợ";
            this.btnExportDebt.TextColor = System.Drawing.Color.Black;
            this.btnExportDebt.UseVisualStyleBackColor = false;
            // 
            // MainForm
            // 
            this.ClientSize = new System.Drawing.Size(1580, 551);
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
        private CustomControls.RJControls.RJButton btnExportDebt;
        private CustomControls.RJControls.RJButton btnExportExcelHistory;
        private CustomControls.RJControls.RJButton btnStop;
        private CustomControls.RJControls.RJButton rjButton1;
        private CustomControls.RJControls.RJButton btnSaveStartCode;
    }
}