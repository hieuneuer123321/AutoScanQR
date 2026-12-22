using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Printing;
using System.IO.Ports;
using System.Linq;
using System.Management;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using ClosedXML.Excel;
using WFPAutoScanData;
using AppLicenseManager = WFAAutoScanData.OfflineLicenseManager;

namespace WFAAutoScanData
{
    public partial class MainForm : Form
    {
        #region 1. Khai Báo Biến & Cấu Hình Phần Cứng
        // Biến tự dộng khởi động app cùng Win
        private bool _suppressAutoStartEvent;
        // Tên máy in Zebra mặc định trong hệ thống Windows (Control Panel -> Devices and Printers)
        private string _zebraPrinterName = "Zebra ZT411CNPriter";

        // Cổng COM mặc định và tốc độ BaudRate kết nối đầu đọc mã vạch Honeywell (chế độ Virtual COM)
        private const string DefaultScannerComPort = "COM3";
        private const int DefaultScannerBaudRate = 9600;

        // Đối tượng quản lý kết nối và nhận dữ liệu từ máy quét qua cổng SerialPort
        private readonly HoneywellComScanner _comScanner = new HoneywellComScanner();

        // Bảng băm lưu vết các mã tem đã quét: Key = Mã định danh (CodeKey), Value = Bản ghi chi tiết
        // Dùng StringComparer.OrdinalIgnoreCase để không phân biệt chữ hoa/thường
        private readonly Dictionary<string, ScanRecord> _scannedByCode = new Dictionary<string, ScanRecord>(StringComparer.OrdinalIgnoreCase);

        // Danh sách các từ khóa đánh dấu tem phế phẩm / tem lỗi cần dừng máy
        private readonly string[] _errorMarkers = { "ERR", "ERROR", "NG", "FAIL", "BAD" };

        // Danh sách dữ liệu hiển thị trên DataGridView, tự động đồng bộ khi thêm/xóa dòng
        private readonly BindingList<ScannedRow> _rows = new BindingList<ScannedRow>();

        // Bộ đệm tích lũy ký tự khi máy quét hoạt động ở chế độ giả lập bàn phím (Keyboard Wedge / HID)
        private readonly StringBuilder _buffer = new StringBuilder();

        // Timer giám sát thời gian chờ (Timeout): Quá thời gian không có tem mới -> Báo động dừng máy
        private readonly Timer _timeoutTimer = new Timer();

        // Timer chớp nháy màn hình cảnh báo khi phát hiện lỗi hoặc trùng tem
        private readonly Timer _alertBlinkTimer = new Timer();

        // Cờ quản lý trạng thái chớp nháy và đổi màu nền giao diện
        private bool _isAlertBlinking = false;
        private bool _blinkToggle = false;
        private Color _originalBackColor;
        private Color _originalGridBackColor;
        private int _alertBeepCounter = 0;

        // Cờ quản lý trạng thái vận hành của ứng dụng
        private bool _isStarted = false;          // Đã bấm nút "Bắt đầu" chưa
        private bool _isStoppedByError = false;   // Có đang bị tạm dừng do lỗi/trùng tem không
        private int _stt = 0;                     // Số thứ tự tăng dần của danh sách tem

        // Ẩn tạm cột thời gian
        private UiPreferences _uiPrefs = new UiPreferences();
        private bool _showScanTimeColumn;
        private bool _suppressShowScanTimeEvent;
        // 2. Cụm thời gian delay phía dưới (Label + NumericUpDown + nút ẩn/hiện)
        private bool _showDelaySetting = true;
        // Cờ chặn sự kiện CheckedChanged chạy lặp khi đang đồng bộ trạng thái từ file/Registry
        private bool _suppressDelayEvent;
        // Chặn ValueChanged chạy lặp khi đang nạp giá trị từ ui_settings.ini
        private bool _suppressDelaySecondsEvent;
        #endregion

        #region 2. Khởi Tạo Form & Sự Kiện Giao Diện

        public MainForm()
        {
            InitializeComponent();

            // Cho phép Form bắt sự kiện bàn phím trước khi chuyển tới các Control con (phục vụ quét HID)
            KeyPreview = true;

            // Lưu lại màu nền chuẩn ban đầu để khôi phục sau khi hết báo động lỗi
            _originalBackColor = BackColor;
            _originalGridBackColor = dgvScanned.BackgroundColor;

            // Cấu hình Timer chớp nháy báo động (chu kỳ 350ms một lần đổi màu)
            _alertBlinkTimer.Interval = 350;
            _alertBlinkTimer.Tick += AlertBlinkTimer_Tick;

            // Gán nguồn dữ liệu cho DataGridView và khởi tạo các cột hiển thị
            dgvScanned.DataSource = _rows;
            SetupGridColumns();

            // Nạp danh sách máy in đã cài đặt trên máy tính vào ComboBox
            LoadPrinters();
            cmbPrinter.SelectedIndexChanged += CmbPrinter_SelectedIndexChanged;

            // Đăng ký sự kiện nhận mã vạch và lỗi từ lớp điều khiển cổng COM
            _comScanner.BarcodeReceived += OnComBarcodeReceived;
            _comScanner.ScannerError += OnComScannerError;

            // Cấu hình Timer Timeout theo giá trị NumericUpDown trên giao diện (giây -> mili-giây)
            _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
            _timeoutTimer.Tick += TimeoutTimer_Tick;
            numTimeoutSec.ValueChanged += (_, __) =>
            {
                _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
                if (_isStarted && !_isStoppedByError) ResetTimer();
            };

            // Đăng ký sự kiện phím và nút bấm chức năng
            txtManualTest.KeyDown += TxtManualTest_KeyDown;
            btnStart.Click += (_, __) => StartScanning();
            btnResume.Click += (_, __) => ResumeAfterError();
            btnExportExcel.Click += (_, __) => ExportExcel();
            btnClearList.Click += (_, __) => ClearList();
            btnRefreshCom.Click += (_, __) => LoadComPorts();

            btnStart.Enabled = true;
            btnResume.Enabled = false;

            // Khởi tạo liên kết bản quyền ở chân trang và nạp cổng COM
            InitLicenseFooterLabel();
            LoadComPorts();
            _timeoutTimer.Stop();
            // Nạp sự kiện khỏi động cùng windows
            InitAutoStartOption();
            // nạp sự kiện bật tắt hiện thời gian quét
            InitShowScanTimeOption();
            // Nạp sự kiện ẩn hiện thời gian delay
            InitDelayVisibilityOption();
            // Nạp lưu thời gian delay vào file Ui
            InitDelaySecondsOption();
            // Đưa giao diện về trạng thái sẵn sàng
            SetWaitingStartStatus("CHỜ BẮT ĐẦU — Chọn cổng COM / máy in / số giây rồi bấm 'Bắt đầu'...");

            // Kiểm tra trạng thái bản quyền (nếu chưa có hoặc hết hạn sẽ hiện hộp thoại kích hoạt)
            RefreshLicenseState(promptIfInvalid: true);
        }
        /// <summary>
        /// Nạp số giây delay từ _uiPrefs vào numTimeoutSec và gắn sự kiện tự lưu khi đổi số.
        /// </summary>
        private void InitDelaySecondsOption()
        {
            if (numTimeoutSec == null) return;

            // Tránh văng lỗi nếu file lưu số lớn (ví dụ 43000) mà Designer đang để Maximum = 100
            if (numTimeoutSec.Maximum < _uiPrefs.DelaySeconds)
                numTimeoutSec.Maximum = Math.Max(numTimeoutSec.Maximum, 100000);

            decimal clamped = Math.Min(
                numTimeoutSec.Maximum,
                Math.Max(numTimeoutSec.Minimum, _uiPrefs.DelaySeconds));

            _suppressDelaySecondsEvent = true;
            numTimeoutSec.Value = clamped;
            _suppressDelaySecondsEvent = false;

            numTimeoutSec.ValueChanged -= numTimeoutSec_ValueChanged;
            numTimeoutSec.ValueChanged += numTimeoutSec_ValueChanged;
        }
        /// <summary>
        /// Lưu số giây delay xuống ui_settings.ini mỗi khi người dùng thay đổi trên NumericUpDown.
        /// </summary>
        private void numTimeoutSec_ValueChanged(object sender, EventArgs e)
        {
            if (_suppressDelaySecondsEvent || numTimeoutSec == null) return;

            _uiPrefs.DelaySeconds = (int)numTimeoutSec.Value;
            UiSettingsStore.Save(_uiPrefs, out _);
        }
        /// <summary>
        /// Đọc cấu hình cột thời gian quét từ ui_settings.ini và đồng bộ vào chkShowScanTime.
        /// </summary>
        private void InitShowScanTimeOption()
        {
            // Nạp trực tiếp vào _uiPrefs cấp Form để các hàm khác dùng chung 1 nguồn dữ liệu
            _uiPrefs = UiSettingsStore.Load();
            _showScanTimeColumn = _uiPrefs.ShowScanTime;

            if (chkShowScanTime == null) return;

            _suppressShowScanTimeEvent = true;
            chkShowScanTime.Checked = _showScanTimeColumn;
            _suppressShowScanTimeEvent = false;

            // Gỡ trước khi gắn để tránh đăng ký trùng sự kiện nếu hàm bị gọi lại
            chkShowScanTime.CheckedChanged -= chkShowScanTime_CheckedChanged;
            chkShowScanTime.CheckedChanged += chkShowScanTime_CheckedChanged;
        }

        /// <summary>
        /// Ghi cấu hình UI ra ui_settings.ini và tạm hiển thị trạng thái debug lên tiêu đề Form.
        /// </summary>
        /// <param name="source">Nhãn nguồn gọi lưu (Scan / Delay).</param>
        private void PersistUiPrefs(string source)
        {
            UiSettingsStore.Save(_uiPrefs, out string err);
            this.Text = string.IsNullOrEmpty(err)
                ? $"[{source}] Scan={_uiPrefs.ShowScanTime}, Delay={_uiPrefs.ShowDelaySetting} | {UiSettingsStore.FilePath}"
                : $"[ERR {source}] {err}";
        }

        /// <summary>
        /// Xử lý khi người dùng tick/bỏ tick cột thời gian quét trên Grid và file Excel xuất ra.
        /// </summary>
        private void chkShowScanTime_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressShowScanTimeEvent) return;

            _showScanTimeColumn = chkShowScanTime.Checked;
            _uiPrefs.ShowScanTime = _showScanTimeColumn;
            PersistUiPrefs("Scan");

            SetupGridColumns();
            dgvScanned.Refresh();
        }

        /// <summary>
        /// Khởi tạo trạng thái ẩn/hiện cụm thời gian delay (lblTimeout, numTimeoutSec) theo _uiPrefs.
        /// </summary>
        private void InitDelayVisibilityOption()
        {
            _showDelaySetting = _uiPrefs.ShowDelaySetting;

            if (chkEnableDelay != null)
            {
                // Đồng bộ checkbox trước rồi mới gắn event để không kích hoạt lưu sai ở lần đầu
                _suppressDelayEvent = true;
                chkEnableDelay.Checked = !_showDelaySetting; // Đang tick = Ẩn cụm delay
                _suppressDelayEvent = false;

                chkEnableDelay.CheckedChanged -= chkEnableDelay_CheckedChanged;
                chkEnableDelay.CheckedChanged += chkEnableDelay_CheckedChanged;
            }

            // Không ghi lại file ngay lúc khởi tạo vì vừa đọc lên
            SetDelayControlsVisible(_showDelaySetting, saveToDisk: false);
        }

        /// <summary>
        /// Áp dụng trạng thái ẩn/hiện cho cụm điều khiển delay và lưu ui_settings.ini nếu cần.
        /// </summary>
        /// <param name="visible">true = hiện lblTimeout & numTimeoutSec, false = ẩn.</param>
        /// <param name="saveToDisk">true = ghi thay đổi xuống ui_settings.ini.</param>
        private void SetDelayControlsVisible(bool visible, bool saveToDisk = true)
        {
            _showDelaySetting = visible;
            _uiPrefs.ShowDelaySetting = visible;

            if (lblTimeout != null) lblTimeout.Visible = visible;
            if (numTimeoutSec != null) numTimeoutSec.Visible = visible;

            if (chkEnableDelay != null)
            {
                _suppressDelayEvent = true;
                chkEnableDelay.Checked = !visible;
                _suppressDelayEvent = false;
            }

            if (saveToDisk)
                PersistUiPrefs("Delay");
        }

        /// <summary>
        /// Xử lý khi người dùng tick/bỏ tick checkbox "Ẩn thời gian delay giữa 2 tem".
        /// </summary>
        private void chkEnableDelay_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressDelayEvent) return;

            // Checkbox mang nghĩa "Ẩn", nên trạng thái "Hiện" sẽ là đảo của Checked
            bool showDelay = !chkEnableDelay.Checked;
            SetDelayControlsVisible(showDelay, saveToDisk: true);
        }

        /// <summary>
        /// Đọc trạng thái tự khởi động cùng Windows từ Registry và đồng bộ lên chkAutoStart.
        /// </summary>
        private void InitAutoStartOption()
        {
            if (chkAutoStart == null) return;

            _suppressAutoStartEvent = true;
            chkAutoStart.Checked = StartupManager.IsEnabled();
            _suppressAutoStartEvent = false;

            chkAutoStart.CheckedChanged -= chkAutoStart_CheckedChanged;
            chkAutoStart.CheckedChanged += chkAutoStart_CheckedChanged;
        }

        /// <summary>
        /// Bật/tắt tự khởi động cùng Windows qua Registry và hoàn tác checkbox nếu ghi lỗi.
        /// </summary>
        private void chkAutoStart_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressAutoStartEvent) return;

            bool enable = chkAutoStart.Checked;
            if (!StartupManager.SetEnabled(enable, out string error))
            {
                // Hoàn tác trạng thái tick mà không bắn lại CheckedChanged
                _suppressAutoStartEvent = true;
                chkAutoStart.Checked = !enable;
                _suppressAutoStartEvent = false;

                MessageBox.Show(this, $"Không cập nhật được tự khởi động: {error}", "Lỗi",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetRunningStatus(enable
                ? "Đã bật tự khởi động cùng Windows"
                : "Đã tắt tự khởi động cùng Windows");
        }
        /// <summary>
        /// Đối tượng phụ trợ lưu trữ thông tin cổng COM hiển thị trên ComboBox
        /// </summary>
        private sealed class ComPortItem
        {
            public string PortName { get; set; }     // Tên cổng thực tế (vd: COM3)
            public string DisplayName { get; set; }  // Tên hiển thị kèm mô tả thiết bị (vd: COM3 — Honeywell Scanner)
            public override string ToString() => DisplayName;
        }

        #endregion

        #region 3. Quản Lý Bản Quyền (License Offline)

        /// <summary>
        /// Hiển thị Dialog yêu cầu người dùng nhập mã License kích hoạt phần mềm
        /// </summary>
        private string PromptLicenseKey(string reason, string machineId)
        {
            using (var dlg = new Form
            {
                Text = "Kích hoạt bản quyền (Offline)",
                Size = new Size(520, 272),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                TopMost = TopMost
            })
            {
                var lblReason = new Label { Left = 16, Top = 14, Width = 475, Height = 24, Text = reason };
                var lblMachine = new Label { Left = 16, Top = 44, Width = 68, Height = 22, TextAlign = ContentAlignment.MiddleLeft, Text = "Mã máy:" };
                var txtMachineId = new TextBox { Left = 84, Top = 44, Width = 175, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = dlg.BackColor, Font = new Font("Consolas", 9.5F, FontStyle.Bold), TabStop = false, Text = machineId };
                var btnCopyMachine = new Button { Text = "Copy mã", Left = 266, Top = 41, Width = 84, Height = 26, TabStop = false };
                btnCopyMachine.Click += (s, e) =>
                {
                    if (!string.IsNullOrEmpty(machineId))
                    {
                        Clipboard.SetText(machineId);
                        btnCopyMachine.Text = "Đã copy";
                    }
                };

                var lblPrompt = new Label { Left = 16, Top = 74, Width = 475, Height = 20, Text = "Dán License Key do nhà cung cấp cấp:" };
                var txtKey = new TextBox { Left = 16, Top = 98, Width = 475, Height = 68, Multiline = true, ScrollBars = ScrollBars.Vertical };
                var btnOk = new Button { Text = "Kích hoạt", Left = 285, Top = 182, Width = 98, Height = 32, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Đóng", Left = 393, Top = 182, Width = 98, Height = 32, DialogResult = DialogResult.Cancel };

                dlg.Controls.AddRange(new Control[] { lblReason, lblMachine, txtMachineId, btnCopyMachine, lblPrompt, txtKey, btnOk, btnCancel });
                dlg.AcceptButton = btnOk;
                dlg.CancelButton = btnCancel;

                return dlg.ShowDialog(this) == DialogResult.OK ? txtKey.Text.Trim() : null;
            }
        }

        /// <summary>
        /// Kiểm tra tính hợp lệ của bản quyền; cập nhật trạng thái các nút bấm và nhãn hạn sử dụng
        /// </summary>
        private bool RefreshLicenseState(bool promptIfInvalid)
        {
            if (AppLicenseManager.IsLicenseValid(out string msg, out DateTime expDate))
            {
                btnStart.Enabled = true;
                Text = "Quét Tem Máy In";

                if (_lblLicenseExpire != null)
                {
                    int daysLeft = Math.Max(0, (expDate.Date - DateTime.Today).Days);
                    _lblLicenseExpire.Text = $"HSD: {expDate:dd/MM/yyyy} (còn {daysLeft} ngày)";
                    _lblLicenseExpire.ForeColor = daysLeft <= 7 ? Color.DarkOrange : Color.DimGray;
                }

                if (!_isStarted && !_isStoppedByError)
                    SetRunningStatus($"SẴN SÀNG — {msg}");

                return true;
            }

            // Bản quyền hết hạn hoặc không hợp lệ -> Khóa hệ thống
            _isStarted = false;
            btnStart.Enabled = false;

            if (_lblLicenseExpire != null)
            {
                _lblLicenseExpire.Text = "HSD: Chưa kích hoạt";
                _lblLicenseExpire.ForeColor = Color.Crimson;
            }
            SetRunningStatus($"CHƯA KÍCH HOẠT / HẾT HẠN — {msg}");

            if (!promptIfInvalid) return false;

            // Vòng lặp yêu cầu nhập Key cho tới khi hợp lệ hoặc người dùng bấm Hủy
            string machineId = AppLicenseManager.GetMachineId();
            while (true)
            {
                string inputKey = PromptLicenseKey(msg, machineId);
                if (inputKey == null) return false;

                if (AppLicenseManager.ValidateAndSaveKey(inputKey, out string okMsg))
                {
                    MessageBox.Show(this, okMsg, "Kích hoạt thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return RefreshLicenseState(promptIfInvalid: false);
                }
                MessageBox.Show(this, okMsg, "Key không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// Khởi tạo định dạng link nhãn License ở chân Form
        /// </summary>
        private void InitLicenseFooterLabel()
        {
            if (_lblLicenseExpire == null) return;
            _lblLicenseExpire.AutoSize = true;
            _lblLicenseExpire.LinkBehavior = LinkBehavior.HoverUnderline;
            _lblLicenseExpire.LinkColor = Color.FromArgb(0, 102, 204);
            _lblLicenseExpire.ActiveLinkColor = Color.FromArgb(0, 64, 140);
            _lblLicenseExpire.VisitedLinkColor = Color.FromArgb(0, 102, 204);
            _lblLicenseExpire.Text = "HSD: --/--/----";
            _lblLicenseExpire.Click -= LblLicenseExpire_Click;
            _lblLicenseExpire.Click += LblLicenseExpire_Click;
        }

        /// <summary>
        /// Cho phép người dùng click vào nhãn bản quyền để gia hạn hoặc thay key mới
        /// </summary>
        private void LblLicenseExpire_Click(object sender, EventArgs e)
        {
            AppLicenseManager.IsLicenseValid(out string currentMsg, out _);
            string machineId = AppLicenseManager.GetMachineId();
            while (true)
            {
                string inputKey = PromptLicenseKey($"Gia hạn / Đổi key — {currentMsg}", machineId);
                if (inputKey == null) return;

                if (AppLicenseManager.ValidateAndSaveKey(inputKey, out string okMsg))
                {
                    MessageBox.Show(this, okMsg, "Gia hạn thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    RefreshLicenseState(promptIfInvalid: false);
                    return;
                }
                MessageBox.Show(this, okMsg, "Key không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        #endregion

        #region 4. Quản Lý Thiết Bị (Cổng COM & Máy In)

        /// <summary>
        /// Lấy cổng COM đang được chọn trên giao diện
        /// </summary>
        private string GetSelectedComPort()
        {
            Control[] matches = Controls.Find("cboComPort", true);
            if (matches.Length > 0 && matches[0] is ComboBox combo)
            {
                if (combo.SelectedItem is ComPortItem item) return item.PortName;
                string text = combo.Text?.Trim() ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(text))
                {
                    Match m = Regex.Match(text, @"\bCOM\d+\b", RegexOptions.IgnoreCase);
                    return m.Success ? m.Value.ToUpperInvariant() : text;
                }
            }
            return DefaultScannerComPort;
        }

        /// <summary>
        /// Quét và nạp danh sách cổng COM vật lý / ảo kèm tên mô tả thân thiện từ WMI
        /// </summary>
        private void LoadComPorts()
        {
            string previousPort = GetSelectedComPort();
            string[] ports = SerialPort.GetPortNames();
            Array.Sort(ports);
            Dictionary<string, string> friendlyNames = GetComFriendlyNames();

            cboComPort.Items.Clear();
            int autoSelectIdx = -1, prevSelectIdx = -1, defaultSelectIdx = -1;

            for (int i = 0; i < ports.Length; i++)
            {
                string port = ports[i];
                string label = friendlyNames.TryGetValue(port, out string desc) ? $"{port} — {desc}" : port;
                cboComPort.Items.Add(new ComPortItem { PortName = port, DisplayName = label });

                // Ưu tiên 1: Chọn cổng từng chọn trước đó
                if (string.Equals(port, previousPort, StringComparison.OrdinalIgnoreCase)) prevSelectIdx = i;

                // Ưu tiên 2: Chọn cổng COM mặc định
                if (string.Equals(port, DefaultScannerComPort, StringComparison.OrdinalIgnoreCase)) defaultSelectIdx = i;

                // Ưu tiên 0: Tự động nhận diện thiết bị mang nhãn Voyager / Honeywell
                if (autoSelectIdx < 0 && (label.IndexOf("Voyager", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                         label.IndexOf("Honeywell", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    autoSelectIdx = i;
                }
            }

            if (cboComPort.Items.Count > 0)
            {
                cboComPort.SelectedIndex = autoSelectIdx >= 0 ? autoSelectIdx :
                                          (prevSelectIdx >= 0 ? prevSelectIdx :
                                          (defaultSelectIdx >= 0 ? defaultSelectIdx : 0));
            }
        }

        /// <summary>
        /// Truy vấn WMI lấy thông tin tên phần cứng đầy đủ của cổng COM (vd: Honeywell 1450g (COM3))
        /// </summary>
        private Dictionary<string, string> GetComFriendlyNames()
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using (var searcher = new ManagementObjectSearcher("SELECT Name FROM Win32_PnPEntity WHERE Name LIKE '%(COM%'"))
                {
                    foreach (ManagementBaseObject obj in searcher.Get())
                    {
                        string name = obj["Name"]?.ToString();
                        if (string.IsNullOrWhiteSpace(name)) continue;
                        Match m = Regex.Match(name, @"\((COM\d+)\)", RegexOptions.IgnoreCase);
                        if (m.Success) result[m.Groups[1].Value.ToUpperInvariant()] = name;
                    }
                }
            }
            catch
            {
                // Bỏ qua lỗi WMI nếu hệ điều hành bị giới hạn quyền Administrator
            }
            return result;
        }

        /// <summary>
        /// Nạp danh sách máy in đã cài đặt trong Windows vào ComboBox
        /// </summary>
        private void LoadPrinters()
        {
            cmbPrinter.Items.Clear();
            foreach (string printer in PrinterSettings.InstalledPrinters)
            {
                if (!string.IsNullOrWhiteSpace(printer)) cmbPrinter.Items.Add(printer);
            }

            if (cmbPrinter.Items.Count == 0)
            {
                _zebraPrinterName = string.Empty;
                return;
            }

            // Tìm máy in có tên khớp với máy in nhãn Zebra
            int matchedIndex = -1;
            for (int i = 0; i < cmbPrinter.Items.Count; i++)
            {
                if (string.Equals(cmbPrinter.Items[i].ToString(), _zebraPrinterName, StringComparison.OrdinalIgnoreCase))
                {
                    matchedIndex = i;
                    break;
                }
            }

            cmbPrinter.SelectedIndex = matchedIndex >= 0
                ? matchedIndex
                : Math.Max(0, cmbPrinter.Items.IndexOf(new PrinterSettings().PrinterName));

            _zebraPrinterName = cmbPrinter.SelectedItem?.ToString() ?? string.Empty;
        }

        private void CmbPrinter_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbPrinter.SelectedItem == null) return;
            _zebraPrinterName = cmbPrinter.SelectedItem.ToString();
            txtManualTest.Focus();
        }

        /// <summary>
        /// Kiểm tra tên máy in có phải máy in vật lý hay không (loại trừ máy in ảo Print to PDF)
        /// </summary>
        private bool HasPhysicalPrinter(string printerName) =>
            !string.IsNullOrWhiteSpace(printerName) &&
            !string.Equals(printerName, "Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase);

        #endregion

        #region 5. Giải Mã Chuỗi Thời Gian & Phân Tích Mã Tem

        // Bảng đối chiếu mã hóa Ngày/Tháng dạng 1 ký tự theo chuẩn tem sản xuất (1-9, A-Z)
        private static readonly Dictionary<char, int> QrDateMonthMap = new Dictionary<char, int>
        {
            { '1', 1 }, { '2', 2 }, { '3', 3 }, { '4', 4 }, { '5', 5 },
            { '6', 6 }, { '7', 7 }, { '8', 8 }, { '9', 9 },
            { 'A', 10 }, { 'B', 11 }, { 'C', 12 }, { 'D', 13 }, { 'E', 14 },
            { 'F', 15 }, { 'G', 16 }, { 'H', 17 }, { 'J', 18 }, { 'K', 19 },
            { 'L', 20 }, { 'M', 21 }, { 'N', 22 }, { 'P', 23 }, { 'R', 24 },
            { 'S', 25 }, { 'T', 26 }, { 'V', 27 }, { 'W', 28 }, { 'X', 29 },
            { 'Y', 30 }, { 'Z', 31 }
        };

        /// <summary>
        /// Quy đổi 1 cụm chuỗi thời gian thô thành định dạng chuẩn yyyy-MM-dd HH:mm:ss
        /// Hỗ trợ: Chuỗi 14 ký tự thuần số (yyyyMMddHHmmss) hoặc 12 ký tự mã hóa (YYYY + MonthChar + DayChar + HHmmss)
        /// </summary>
        private string DecodeSingleTimePart(string rawPart)
        {
            if (string.IsNullOrWhiteSpace(rawPart)) return string.Empty;
            string s = rawPart.Trim().ToUpperInvariant();

            // Trường hợp 1: Định dạng 14 ký tự số thuần (vd: 20261215175854)
            if (s.Length >= 14 && DateTime.TryParseExact(s.Substring(0, 14), "yyyyMMddHHmmss",
                null, System.Globalization.DateTimeStyles.None, out DateTime dt14))
            {
                return dt14.ToString("yyyy-MM-dd HH:mm:ss");
            }

            // Trường hợp 2: Định dạng 12 ký tự nén (vd: 2026C2172525 -> Năm: 2026, Tháng: C=12, Ngày: 2=2, Giờ: 17:25:25)
            if (s.Length >= 12 &&
                int.TryParse(s.Substring(0, 4), out int y) &&
                QrDateMonthMap.TryGetValue(s[4], out int m) &&
                QrDateMonthMap.TryGetValue(s[5], out int d) &&
                int.TryParse(s.Substring(6, 2), out int hh) && hh < 24 &&
                int.TryParse(s.Substring(8, 2), out int mm) && mm < 60 &&
                int.TryParse(s.Substring(10, 2), out int ss) && ss < 60)
            {
                try { return new DateTime(y, m, d, hh, mm, ss).ToString("yyyy-MM-dd HH:mm:ss"); } catch { }
            }

            return s;
        }

        /// <summary>
        /// Tách các mốc thời gian từ mã tem sau dấu gạch chéo đầu tiên (lấy tối đa 2 mốc: StartTime và EndTime)
        /// Trả về cả chuỗi thô (RawKey) và chuỗi đã chuẩn hóa (NormalizedKey)
        /// </summary>
        private (string RawKey, string NormalizedKey) ExtractTimeKeys(string trimmedCode)
        {
            if (string.IsNullOrWhiteSpace(trimmedCode)) return (string.Empty, string.Empty);

            var parts = trimmedCode.Split('/')
                                   .Skip(1)
                                   .Select(p => p.Trim().ToUpperInvariant())
                                   .Where(p => !string.IsNullOrEmpty(p))
                                   .Take(2)
                                   .ToList();

            if (parts.Count == 0) return (string.Empty, string.Empty);

            string rawFormatted = string.Join(" -> ", parts);
            string normFormatted = parts.Count == 2
                ? $"{DecodeSingleTimePart(parts[0])} -> {DecodeSingleTimePart(parts[1])}"
                : DecodeSingleTimePart(parts[0]);

            return (rawFormatted, normFormatted);
        }

        /// <summary>
        /// Trích xuất mã định danh chính của tem: lấy 4 ký tự liền trước chuỗi "QRVNL" (vd: "A246")
        /// </summary>
        private string ExtractCodeKey(string trimmedCode)
        {
            if (string.IsNullOrWhiteSpace(trimmedCode)) return string.Empty;
            string head = trimmedCode.Split('/')[0].Trim().ToUpperInvariant();
            int qrIdx = head.IndexOf("QRVNL", StringComparison.OrdinalIgnoreCase);
            return qrIdx >= 4 ? head.Substring(qrIdx - 4, 4) : head;
        }

        /// <summary>
        /// Kiểm tra chuỗi có chứa các tiền tố báo lỗi hệ thống/phế phẩm hay không
        /// </summary>
        private bool IsErrorCode(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return true;
            string u = code.Trim().ToUpperInvariant();
            return _errorMarkers.Any(m => u.StartsWith(m + "_") || u.StartsWith(m + "-") || u == m);
        }

        /// <summary>
        /// Kiểm tra tính hợp lệ của cấu trúc tem:
        /// - Định dạng 1: Có 3 dấu gạch chéo '/', độ dài >= 50 ký tự.
        /// - Định dạng 2: Có 7 dấu gạch chéo '/', độ dài >= 100 ký tự và không chứa từ khóa phế phẩm (-NG, /NG, -FAIL, ...).
        /// </summary>
        private bool IsInvalidLabel(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return true;
            string trimmed = code.Trim();
            if (IsErrorCode(trimmed)) return true;

            int slashCount = trimmed.Count(c => c == '/');
            bool isFmt1 = slashCount == 3 && trimmed.Length >= 50;
            bool isFmt2 = slashCount == 7 && trimmed.Length >= 100;
            if (!isFmt1 && !isFmt2) return true;

            // Định dạng 2 kiểm tra kỹ hơn xem có đánh dấu NG trên chuyền không
            if (isFmt2)
            {
                string u = trimmed.ToUpperInvariant();
                if (u.Contains("-NG") || u.Contains("/NG") || u.Contains("-FAIL") || u.Contains("-ERR") || u.Contains("-BAD"))
                    return true;
            }
            return false;
        }

        #endregion

        #region 6. Xử Lý Luồng Quét & Logic So Khớp Mã

        /// <summary>
        /// Bắt đầu phiên làm việc quét tem
        /// </summary>
        private void StartScanning()
        {
            if (!RefreshLicenseState(promptIfInvalid: true) || _isStarted) return;

            StopErrorVisualAndSoundAlert();
            string comPort = GetSelectedComPort();
            bool comOpened = false;

            // Khởi động kết nối máy quét cổng COM
            if (!string.IsNullOrWhiteSpace(comPort))
            {
                try
                {
                    _comScanner.Start(comPort, DefaultScannerBaudRate);
                    comOpened = true;
                }
                catch { comOpened = false; }
            }

            _isStarted = true;
            _isStoppedByError = false;
            _buffer.Clear();
            cboComPort.Enabled = false;
            btnRefreshCom.Enabled = false;
            btnStart.Enabled = false;
            btnResume.Enabled = false;

            SetRunningStatus(comOpened
                ? $"ĐANG CHẠY ({comPort}) — Chờ mã từ máy quét..."
                : "ĐANG CHẠY (chưa mở COM / chưa chọn máy in) — Quét phím hoặc nhập ô test...");

            ResetTimer();
            txtManualTest.Clear();
            txtManualTest.Focus();
        }

        /// <summary>
        /// Xử lý chuỗi mã vạch vừa nhận được từ đầu đọc hoặc bàn phím
        /// </summary>
        private void HandleCode(string code)
        {
            if (!RefreshLicenseState(promptIfInvalid: false) || !_isStarted || _isStoppedByError) return;

            string trimmedCode = code?.Trim() ?? string.Empty;
            DateTime now = DateTime.Now;

            // 1. Kiểm tra cấu trúc tem / tem mờ / tem rác
            if (IsInvalidLabel(trimmedCode))
            {
                _timeoutTimer.Stop();
                string displayCode = string.IsNullOrEmpty(trimmedCode) ? "(RỖNG / MỜ)" : trimmedCode;
                AddRow(now, displayCode, "Tem Mờ / Lỗi");
                StopWithError($"DỪNG — Tem mờ / sai cấu trúc / mã lỗi: {displayCode}");
                return;
            }

            // 2. Tách khóa định danh (CodeKey) và khóa thời gian (TimeKeys)
            string codeKey = ExtractCodeKey(trimmedCode);
            var (rawTimeKey, normTimeKey) = ExtractTimeKeys(trimmedCode);

            // 3. Kiểm tra xem mã này đã từng quét trước đó hay chưa
            if (!string.IsNullOrEmpty(codeKey) && _scannedByCode.TryGetValue(codeKey, out ScanRecord prevRecord))
            {
                // Kiểm tra điều kiện quét lặp lại (cùng tem quét lại 2 lần liên tiếp -> Bỏ qua, không báo lỗi)
                bool isFullMatch = string.Equals(prevRecord.FullCode, trimmedCode, StringComparison.OrdinalIgnoreCase);
                bool isSameRawTime = !string.IsNullOrEmpty(rawTimeKey) && string.Equals(prevRecord.RawTimeKey, rawTimeKey, StringComparison.OrdinalIgnoreCase);
                bool isSameNormTime = !string.IsNullOrEmpty(normTimeKey) && string.Equals(prevRecord.NormTimeKey, normTimeKey, StringComparison.OrdinalIgnoreCase);

                if (isFullMatch || isSameRawTime || isSameNormTime)
                {
                    SetDuplicateStatus($"Quét lại lần 2 ({codeKey}) — bỏ qua không thêm dòng / không dừng");
                    ResetTimer();
                    return;
                }

                // CÙNG MÃ ĐỊNH DANH NHƯNG KHÁC THỜI GIAN -> Phát hiện dán trùng mã / in đè tem -> DỪNG MÁY!
                _timeoutTimer.Stop();
                AddRow(now, trimmedCode, "Trùng Mã Trước");
                StopWithError($"DỪNG — Trùng mã {codeKey} khác thời gian ({prevRecord.NormTimeKey} vs {normTimeKey})");
                return;
            }

            // 4. Nếu là tem mới hợp lệ -> Lưu vào bộ nhớ theo dõi
            if (!string.IsNullOrEmpty(codeKey))
            {
                _scannedByCode[codeKey] = new ScanRecord
                {
                    FullCode = trimmedCode,
                    RawTimeKey = rawTimeKey,
                    NormTimeKey = normTimeKey,
                    FirstSeenAt = now
                };
            }

            // 5. Thêm dòng trạng thái OK lên lưới và khởi động lại Timer đếm ngược
            AddRow(now, trimmedCode, "OK");
            SetRunningStatus($"Đã quét #{_stt}: {trimmedCode} ({now:HH:mm:ss})");
            ResetTimer();
        }

        /// <summary>
        /// Callback khi đầu đọc Honeywell qua cổng COM gửi dữ liệu về (chuyển Thread về UI)
        /// </summary>
        private void OnComBarcodeReceived(string barcode)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke(new Action<string>(OnComBarcodeReceived), barcode); return; }
            if (_isStarted && !_isStoppedByError) HandleCode(barcode);
        }

        /// <summary>
        /// Callback khi cổng COM gặp sự cố ngắt kết nối vật lý
        /// </summary>
        private void OnComScannerError(string message)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke(new Action<string>(OnComScannerError), message); return; }
            if (!_isStarted || _isStoppedByError) return;

            _timeoutTimer.Stop();
            StopWithError($"LỖI CỔNG COM MÁY QUÉT — {message}");
        }

        /// <summary>
        /// Sự kiện Timeout: Quá số giây cài đặt mà không thấy tem đi qua máy quét
        /// </summary>
        private void TimeoutTimer_Tick(object sender, EventArgs e)
        {
            if (!_isStarted || _isStoppedByError) return;
            _timeoutTimer.Stop();
            StopWithError($"DỪNG — Quá {numTimeoutSec.Value}s không thấy mã mới / tem mờ không quét được.");
        }

        /// <summary>
        /// Bắt ký tự khi máy quét hoạt động ở chế độ bàn phím (Keyboard Wedge)
        /// </summary>
        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (txtManualTest.Focused) return;
            if (!_isStarted || _isStoppedByError)
            {
                if (_isStoppedByError) e.Handled = true;
                return;
            }

            // Gặp ký tự kết thúc dòng Enter (\r hoặc \n) -> Hoàn tất 1 mã tem
            if (e.KeyChar == '\r' || e.KeyChar == '\n')
            {
                e.Handled = true;
                string code = _buffer.ToString().Trim();
                _buffer.Clear();
                HandleCode(code);
                return;
            }

            // Tích lũy ký tự thường vào Buffer
            if (!char.IsControl(e.KeyChar))
            {
                _buffer.Append(e.KeyChar);
                ResetTimer();
            }
        }

        /// <summary>
        /// Hỗ trợ nhập mã kiểm tra thủ công bằng TextBox trên giao diện
        /// </summary>
        private void TxtManualTest_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            e.Handled = true;

            if (!_isStarted)
            {
                MessageBox.Show("Chưa bắt đầu. Bấm 'Bắt đầu' trước khi quét/nhập mã.");
                return;
            }
            if (_isStoppedByError)
            {
                MessageBox.Show("Đang dừng do tem lỗi / trùng mã. Bấm 'Tiếp tục' để chạy tiếp.");
                return;
            }

            string code = txtManualTest.Text.Trim();
            txtManualTest.Clear();
            HandleCode(code);
        }

        /// <summary>
        /// Khởi động lại đồng hồ đếm ngược chờ tem tiếp theo
        /// </summary>
        private void ResetTimer()
        {
            _timeoutTimer.Stop();
            _timeoutTimer.Start();
        }

        #endregion

        #region 7. Cấu Hình Bảng Lưới & Thao Tác Dữ Liệu

        /// <summary>
        /// Khởi tạo tiêu đề cột, độ rộng và định dạng màu sắc cho DataGridView
        /// </summary>
        private void SetupGridColumns()
        {
            dgvScanned.AutoGenerateColumns = false;
            dgvScanned.Columns.Clear();
            dgvScanned.ColumnHeadersVisible = true;
            dgvScanned.EnableHeadersVisualStyles = false;
            dgvScanned.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.FromArgb(45, 52, 64),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5F, FontStyle.Bold)
            };

            void AddCol(string prop, string header, int weight, int minWidth) =>
                dgvScanned.Columns.Add(new DataGridViewTextBoxColumn
                {
                    DataPropertyName = prop,
                    HeaderText = header,
                    FillWeight = weight,
                    MinimumWidth = minWidth
                });

            AddCol(nameof(ScannedRow.STT), "STT", 8, 50);

            if (_showScanTimeColumn)
            {
                AddCol(nameof(ScannedRow.ThoiGian), "Thời gian", 17, 135);
                AddCol(nameof(ScannedRow.MaTem), "Mã tem", 65, 360);
            }
            else
            {
                // Dồn 17 weight của cột Thời gian sang Mã tem cho cân tỉ lệ
                AddCol(nameof(ScannedRow.MaTem), "Mã tem", 82, 360);
            }

            AddCol(nameof(ScannedRow.TrangThai), "Trạng thái", 10, 85);
        }

        /// <summary>
        /// Thêm 1 bản ghi mới vào lưới hiển thị và tự động cuộn xuống dòng cuối
        /// </summary>
        private void AddRow(DateTime now, string code, string status)
        {
            _stt++;
            _rows.Add(new ScannedRow
            {
                STT = _stt,
                ThoiGian = now.ToString("yyyy-MM-dd HH:mm:ss"),
                MaTem = code,
                TrangThai = status
            });

            if (dgvScanned.Rows.Count > 0)
                dgvScanned.FirstDisplayedScrollingRowIndex = dgvScanned.Rows.Count - 1;
        }

        private void SetWaitingStartStatus(string message)
        {
            lblStatus.BackColor = Color.DimGray;
            lblStatus.ForeColor = Color.White;
            lblStatus.Text = message;
        }

        private void SetRunningStatus(string message)
        {
            SetControlsColor(this, Color.Black);
            lblStatus.BackColor = Color.SeaGreen;
            lblStatus.ForeColor = Color.White;
            lblStatus.Text = message;
        }
        private void SetDuplicateStatus(string message)
        {
            SetControlsColor(this, Color.Black);
            lblStatus.BackColor = Color.Yellow;
            lblStatus.ForeColor = Color.Black;
            lblStatus.Text = message;
        }
        /// <summary>
        /// Đặt lại toàn bộ danh sách, bộ nhớ đệm và giao diện về trạng thái ban đầu
        /// </summary>
        private void ClearList()
        {
            StopErrorVisualAndSoundAlert();
            _comScanner.Stop();
            LoadPrinters();
            LoadComPorts();
            _timeoutTimer.Stop();

            _isStarted = false;
            _isStoppedByError = false;
            _buffer.Clear();
            _rows.Clear();
            _scannedByCode.Clear();
            _stt = 0;

            cboComPort.Enabled = true;
            btnRefreshCom.Enabled = true;
            btnStart.Enabled = true;
            btnResume.Enabled = false;

            SetWaitingStartStatus("Đã xóa danh sách — Bấm 'Bắt đầu' để chạy lại...");
            txtManualTest.Focus();
        }

        #endregion

        #region 8. Cảnh Báo Lỗi, Âm Thanh & Điều Khiển Máy In Spooler

        /// <summary>
        /// Đệ quy đổi màu chữ/nền cho toàn bộ Controls con bên trong Form
        /// </summary>
        private void SetControlsColor(Control parent, Color foreColor, Color? panelBack = null)
        {
            foreach (Control ctrl in parent.Controls)
            {
                if (ctrl == lblStatus) continue;
                if (ctrl is Button btn) btn.ForeColor = foreColor;
                else if (ctrl is Label lbl) lbl.ForeColor = foreColor;
                else if (panelBack.HasValue && (ctrl is Panel || ctrl is GroupBox)) ctrl.BackColor = panelBack.Value;

                if (ctrl.HasChildren && ctrl != dgvScanned) SetControlsColor(ctrl, foreColor, panelBack);
            }
        }

        /// <summary>
        /// Bật cảnh báo: Nháy màn hình màu đỏ và phát âm thanh cảnh báo ngắt quãng
        /// </summary>
        private void StartErrorVisualAndSoundAlert()
        {
            _isAlertBlinking = true;
            _blinkToggle = false;
            _alertBeepCounter = 0;
            ApplyAlertFrameColor(alertPhase: true);
            PlayAlertBeepOnce();
            _alertBlinkTimer.Stop();
            _alertBlinkTimer.Start();
        }

        /// <summary>
        /// Tắt cảnh báo: Khôi phục lại màu nền ban đầu của ứng dụng
        /// </summary>
        private void StopErrorVisualAndSoundAlert()
        {
            _isAlertBlinking = false;
            _blinkToggle = false;
            _alertBeepCounter = 0;
            _alertBlinkTimer.Stop();

            BackColor = _originalBackColor;
            dgvScanned.BackgroundColor = _originalGridBackColor;
            SetControlsColor(this, Color.Black, _originalBackColor);

            // Đưa dòng cuối cùng của bảng về màu bình thường
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = Color.White;
                cell.ForeColor = Color.Black;
            }
        }

        /// <summary>
        /// Timer đổi màu luân phiên giữa 2 tông đỏ để tạo hiệu ứng nhấp nháy khẩn cấp
        /// </summary>
        private void AlertBlinkTimer_Tick(object sender, EventArgs e)
        {
            if (!_isStoppedByError || !_isAlertBlinking)
            {
                StopErrorVisualAndSoundAlert();
                return;
            }

            _blinkToggle = !_blinkToggle;
            ApplyAlertFrameColor(_blinkToggle);

            // Cứ mỗi 4 nhịp nháy (~1.4s) thì phát tiếng Beep cảnh báo một lần
            if (++_alertBeepCounter % 4 == 0) PlayAlertBeepOnce();
        }

        /// <summary>
        /// Áp dụng bảng màu cảnh báo đỏ đậm / đỏ tươi
        /// </summary>
        private void ApplyAlertFrameColor(bool alertPhase)
        {
            BackColor = alertPhase ? Color.FromArgb(180, 20, 28) : Color.FromArgb(115, 10, 16);
            dgvScanned.BackgroundColor = alertPhase ? Color.FromArgb(255, 225, 228) : Color.FromArgb(255, 200, 205);
            lblStatus.BackColor = alertPhase ? Color.Red : Color.FromArgb(139, 0, 0);
            lblStatus.ForeColor = Color.White;

            Color panelRed = alertPhase ? Color.FromArgb(200, 30, 36) : Color.FromArgb(135, 15, 20);
            SetControlsColor(this, Color.White, panelRed);

            // Tô đỏ dòng tem bị lỗi trên bảng để công nhân dễ nhìn thấy
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = alertPhase ? Color.Crimson : Color.DarkRed;
                cell.ForeColor = Color.White;
            }
        }

        /// <summary>
        /// Phát 2 tiếng Beep tần số cao qua loa Mainboard/Speaker
        /// </summary>
        private void PlayAlertBeepOnce()
        {
            try
            {
                System.Threading.Thread.Sleep(70);
                Console.Beep(950, 180);
                Console.Beep(620, 220);
            }
            catch { }
        }

        /// <summary>
        /// Dừng hệ thống khi phát hiện sự cố: Kích hoạt báo động và tạm dừng hàng đợi in (Pause Spooler)
        /// </summary>
        private void StopWithError(string message)
        {
            _isStoppedByError = true;
            _buffer.Clear();
            _timeoutTimer.Stop();
            StartErrorVisualAndSoundAlert();
            btnResume.Enabled = true;

            string targetPrinter = _zebraPrinterName;
            if (!HasPhysicalPrinter(targetPrinter))
            {
                lblStatus.Text = $"{message} | Máy không có máy in — đã dừng, xử lý xong bấm 'Tiếp tục'.";
                return;
            }

            // Gọi hàm tạm dừng máy in trong luồng phụ (Task.Run) tránh làm đơ giao diện UI
            lblStatus.Text = $"{message} | Đang tạm dừng Spooler [{targetPrinter}]...";
            Task.Run(() => PrinterSpoolerControl.PausePrinter(targetPrinter))
                .ContinueWith(t =>
                {
                    if (IsDisposed || !IsHandleCreated) return;
                    bool paused = !t.IsFaulted && t.Result;
                    BeginInvoke((Action)(() =>
                    {
                        if (!_isStoppedByError) return;
                        lblStatus.Text = paused
                            ? $"{message} | Đã tạm dừng Spooler [{targetPrinter}]."
                            : $"{message} | Không dừng được Spooler [{targetPrinter}] (kiểm tra tên máy in).";
                    }));
                });
        }

        /// <summary>
        /// Tiếp tục chạy sau khi công nhân đã xử lý xong tem lỗi
        /// </summary>
        private void ResumeAfterError()
        {
            StopErrorVisualAndSoundAlert();
            _isStoppedByError = false;
            _buffer.Clear();
            btnResume.Enabled = false;
            string targetPrinter = _zebraPrinterName;

            ResetTimer();
            txtManualTest.Clear();
            txtManualTest.Focus();

            if (!HasPhysicalPrinter(targetPrinter))
            {
                SetRunningStatus("ĐÃ TIẾP TỤC — Đang chờ mã kế tiếp...");
                return;
            }

            // Mở lại hàng đợi in để máy Zebra tiếp tục in nhãn
            SetRunningStatus($"ĐÃ TIẾP TỤC — Đang mở lại Spooler [{targetPrinter}]...");
            Task.Run(() => PrinterSpoolerControl.ResumePrinter(targetPrinter))
                .ContinueWith(t =>
                {
                    if (IsDisposed || !IsHandleCreated) return;
                    bool resumed = !t.IsFaulted && t.Result;
                    BeginInvoke((Action)(() =>
                    {
                        if (_isStoppedByError) return;
                        SetRunningStatus(resumed
                            ? $"ĐÃ TIẾP TỤC — Đã mở lại Spooler [{targetPrinter}], chờ mã kế tiếp..."
                            : $"ĐÃ TIẾP TỤC — Chờ mã kế tiếp (không mở được Spooler [{targetPrinter}]).");
                    }));
                });
        }

        #endregion

        #region 9. Xuất Báo Cáo Excel (ClosedXML)

        /// <summary>
        /// Xuất toàn bộ danh sách tem quét ra file Excel .xlsx với định dạng bảng biểu chuyên nghiệp
        /// </summary>
        private void ExportExcel()
        {
            if (_rows.Count == 0)
            {
                MessageBox.Show("Chưa có dữ liệu để xuất Excel.");
                txtManualTest.Focus();
                return;
            }

            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"DanhSachTem_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog() != DialogResult.OK)
                {
                    txtManualTest.Focus();
                    return;
                }

                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("DanhSachMa");

                    // 1. Tạo hàng tiêu đề cột (Header) theo cờ _showScanTimeColumn
                    var headers = new List<string> { "STT" };
                    if (_showScanTimeColumn)
                        headers.Add("Thời gian");
                    headers.Add("Mã tem");
                    headers.Add("Trạng thái");

                    int lastCol = headers.Count;
                    int colMaTem = _showScanTimeColumn ? 3 : 2;
                    int colTrangThai = lastCol;

                    for (int i = 0; i < headers.Count; i++)
                        ws.Cell(1, i + 1).Value = headers[i];

                    var header = ws.Range(1, 1, 1, lastCol);
                    header.Style.Font.SetBold().Font.SetFontName("Segoe UI").Font.SetFontSize(11).Font.SetFontColor(XLColor.White);
                    header.Style.Fill.SetBackgroundColor(XLColor.FromHtml("#1F4E78")).Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
                    ws.Row(1).Height = 24;

                    // 2. Nạp dữ liệu từng dòng và định dạng màu sắc (OK: Xanh lá, Lỗi: Đỏ)
                    int lastRow = _rows.Count + 1;
                    for (int i = 0; i < _rows.Count; i++)
                    {
                        int r = i + 2;
                        var row = _rows[i];
                        int c = 1;

                        ws.Cell(r, c++).Value = row.STT;
                        if (_showScanTimeColumn)
                            ws.Cell(r, c++).Value = row.ThoiGian;
                        ws.Cell(r, c++).SetValue(row.MaTem);
                        ws.Cell(r, c).Value = row.TrangThai;
                        ws.Row(r).Height = 20;

                        // Tô màu xen kẽ giữa các hàng chẵn/lẻ (Zebra Striping)
                        if (i % 2 == 1)
                            ws.Range(r, 1, r, lastCol).Style.Fill.SetBackgroundColor(XLColor.FromHtml("#F2F6FA"));

                        bool isOk = string.Equals(row.TrangThai, "OK", StringComparison.OrdinalIgnoreCase);
                        ws.Cell(r, colTrangThai).Style.Font.SetFontColor(XLColor.FromHtml(isOk ? "#1E7E34" : "#C0392B")).Font.SetBold();
                    }

                    // 3. Kẻ khung viền bảng (Borders) và căn lề
                    var table = ws.Range(1, 1, lastRow, lastCol);
                    table.Style.Font.SetFontName("Segoe UI").Font.SetFontSize(10).Alignment.SetVertical(XLAlignmentVerticalValues.Center);
                    ws.Range(2, 1, lastRow, 1).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
                    if (_showScanTimeColumn)
                        ws.Range(2, 2, lastRow, 2).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);
                    ws.Range(2, colMaTem, lastRow, colMaTem).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Left);
                    ws.Range(2, colTrangThai, lastRow, colTrangThai).Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Center);

                    table.Style.Border.SetOutsideBorder(XLBorderStyleValues.Thin).Border.SetOutsideBorderColor(XLColor.FromHtml("#BFBFBF"));
                    table.Style.Border.SetInsideBorder(XLBorderStyleValues.Thin).Border.SetInsideBorderColor(XLColor.FromHtml("#D9D9D9"));

                    // 4. Bật AutoFilter, cố định dòng đầu và tự động căn chỉnh độ rộng cột
                    ws.Range(1, 1, lastRow, lastCol).SetAutoFilter();
                    ws.SheetView.FreezeRows(1);
                    ws.Columns(1, lastCol).AdjustToContents();
                    foreach (var col in ws.Columns(1, lastCol)) col.Width += 4;

                    // Giới hạn chiều rộng cột Mã tem tránh bị tràn màn hình
                    if (ws.Column(colMaTem).Width > 85)
                    {
                        ws.Column(colMaTem).Width = 85;
                        ws.Column(colMaTem).Style.Alignment.WrapText = true;
                    }

                    wb.SaveAs(sfd.FileName);
                }

                MessageBox.Show("Xuất Excel thành công!");
                txtManualTest.Focus();
            }
        }


        #endregion

        #region 10. Dọn Dẹp Tài Nguyên Form

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _alertBlinkTimer.Stop();
            _alertBlinkTimer.Dispose();
            _timeoutTimer.Stop();
            _comScanner.Dispose();
            base.OnFormClosing(e);
        }

        #endregion

        #region 11. Các Lớp Phụ Trợ (Model & Driver Thiết Bị)

        /// <summary>
        /// Cấu trúc lưu vết của 1 mã tem đã quét thành công để phục vụ so trùng
        /// </summary>
        private sealed class ScanRecord
        {
            public string FullCode { get; set; }       // Chuỗi mã vạch nguyên bản
            public string RawTimeKey { get; set; }     // Chuỗi thời gian thô (vd: 2026C2172525)
            public string NormTimeKey { get; set; }    // Chuỗi thời gian sau quy đổi (vd: 2026-12-02 17:25:25)
            public DateTime FirstSeenAt { get; set; }  // Thời điểm quét lần đầu
        }

        /// <summary>
        /// Driver điều khiển máy quét Honeywell qua cổng Virtual Serial Port (COM)
        /// Hỗ trợ ghép mảnh dữ liệu theo dòng và lọc chống dội phím (Debounce)
        /// </summary>
        private sealed class HoneywellComScanner : IDisposable
        {
            private readonly object _lock = new object();
            private readonly StringBuilder _scannerBuffer = new StringBuilder();
            private SerialPort _port;
            private string _lastBarcode = string.Empty;
            private DateTime _lastScanTime = DateTime.MinValue;

            public event Action<string> BarcodeReceived; // Sự kiện bắn ra khi nhận đủ 1 mã vạch
            public event Action<string> ScannerError;    // Sự kiện báo lỗi cổng COM

            public void Start(string portName, int baudRate)
            {
                Stop();
                _port = new SerialPort(portName, baudRate, Parity.None, 8, StopBits.One)
                {
                    Encoding = Encoding.ASCII,
                    ReadTimeout = 500,
                    WriteTimeout = 500,
                    DtrEnable = true,
                    RtsEnable = true
                };
                _port.DataReceived += OnDataReceived;
                _port.Open();
            }

            private void OnDataReceived(object sender, SerialDataReceivedEventArgs e)
            {
                try
                {
                    if (_port == null || !_port.IsOpen) return;
                    string chunk = _port.ReadExisting();
                    if (string.IsNullOrEmpty(chunk)) return;

                    lock (_lock)
                    {
                        _scannerBuffer.Append(chunk);

                        // Vòng lặp cắt các chuỗi hoàn chỉnh dựa theo ký tự xuống dòng (\r hoặc \n)
                        while (true)
                        {
                            string cur = _scannerBuffer.ToString();
                            int idx = cur.IndexOfAny(new[] { '\r', '\n' });
                            if (idx < 0) break;

                            string line = cur.Substring(0, idx).Trim();
                            int next = idx;
                            while (next < cur.Length && (cur[next] == '\r' || cur[next] == '\n')) next++;

                            _scannerBuffer.Remove(0, next);

                            // Kiểm tra chuỗi rỗng và lọc hiện tượng rung tia/dội mã trong 300ms
                            if (!string.IsNullOrWhiteSpace(line) && !IsDuplicateBounce(line))
                                BarcodeReceived?.Invoke(line);
                        }
                    }
                }
                catch (Exception ex)
                {
                    ScannerError?.Invoke(ex.Message);
                }
            }

            /// <summary>
            /// Chống hiện tượng đầu đọc gửi 2 gói tin cùng 1 mã trong thời gian cực ngắn (< 300ms)
            /// </summary>
            private bool IsDuplicateBounce(string code)
            {
                DateTime now = DateTime.UtcNow;
                bool isBounce = string.Equals(code, _lastBarcode, StringComparison.Ordinal)
                                && (now - _lastScanTime).TotalMilliseconds < 300;
                _lastBarcode = code;
                _lastScanTime = now;
                return isBounce;
            }

            public void Stop()
            {
                if (_port != null)
                {
                    _port.DataReceived -= OnDataReceived;
                    try { if (_port.IsOpen) _port.Close(); } catch { }
                    _port.Dispose();
                    _port = null;
                }
                lock (_lock)
                {
                    _scannerBuffer.Clear();
                    _lastBarcode = string.Empty;
                }
            }

            public void Dispose() => Stop();
        }

        /// <summary>
        /// Gọi trực tiếp Win32 API từ winspool.drv để Pause/Resume Spooler máy in Zebra trong Windows
        /// </summary>
        private static class PrinterSpoolerControl
        {
            private const int PRINTER_CONTROL_PAUSE = 1;
            private const int PRINTER_CONTROL_RESUME = 2;

            [DllImport("winspool.drv", SetLastError = true, CharSet = CharSet.Auto)]
            private static extern bool OpenPrinter(string pPrinterName, out IntPtr phPrinter, IntPtr pDefault);

            [DllImport("winspool.drv", SetLastError = true)]
            private static extern bool SetPrinter(IntPtr hPrinter, int Level, IntPtr pPrinter, int Command);

            [DllImport("winspool.drv", SetLastError = true)]
            private static extern bool ClosePrinter(IntPtr hPrinter);

            /// <summary>
            /// Gửi lệnh điều khiển trạng thái hàng đợi in
            /// </summary>
            private static bool ChangePrinterState(string printerName, int command)
            {
                if (string.IsNullOrWhiteSpace(printerName) || !OpenPrinter(printerName, out IntPtr hPrinter, IntPtr.Zero))
                    return false;

                try { return SetPrinter(hPrinter, 0, IntPtr.Zero, command); }
                finally { ClosePrinter(hPrinter); }
            }

            public static bool PausePrinter(string printerName) => ChangePrinterState(printerName, PRINTER_CONTROL_PAUSE);
            public static bool ResumePrinter(string printerName) => ChangePrinterState(printerName, PRINTER_CONTROL_RESUME);
        }

        #endregion

        private void MainForm_Load(object sender, EventArgs e)
        {

        }
    }

    /// <summary>
    /// Model đại diện cho 1 dòng dữ liệu hiển thị trên DataGridView và xuất Excel
    /// </summary>
    public class ScannedRow
    {
        public int STT { get; set; }          // Số thứ tự
        public string ThoiGian { get; set; }  // Thời điểm quét (yyyy-MM-dd HH:mm:ss)
        public string MaTem { get; set; }     // Dữ liệu mã tem
        public string TrangThai { get; set; } // Kết quả: OK, Trùng Mã Trước, Tem Mờ / Lỗi
    }
}
