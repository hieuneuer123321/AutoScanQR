using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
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

        // =========================================================================================
        // CỜ CẤU HÌNH CHẾ ĐỘ NÚT BẮT ĐẦU:
        // - true  : HIỆN nút "Bắt đầu" (btnStart) và BẮT BUỘC người dùng nhấn nút mới bắt đầu quét.
        // - false : ẨN nút "Bắt đầu", ứng dụng TỰ ĐỘNG CHẠY ngay khi mở Form / vừa kích hoạt bản quyền.
        // =========================================================================================
        private bool _requireManualStart = false;

        // Cờ đánh dấu đã tự động chạy lần đầu khi Form hiển thị xong
        private bool _autoStarted = false;

        // Cờ quản lý trạng thái vận hành của ứng dụng
        private bool _isStarted = false;          // true = Hệ thống đang chạy nhận mã; false = Đang dừng/chờ
        private bool _isStoppedByError = false;   // true = Đang bị tạm dừng do tem lỗi hoặc trùng mã
        private int _stt = 0;                     // Số thứ tự tăng dần của danh sách tem trên lưới
        // Mật khẩu các nút quan trọng
        private const string AdminActionPassword = "123456"; 
        // Biến tự dộng khởi động app cùng Win
        private bool _suppressAutoStartEvent;

        // Tên máy in nhãn Zebra mặc định trong hệ thống Windows (Control Panel -> Devices and Printers)
        private string _zebraPrinterName = "Zebra ZT411CNPriter";

        // Cấu hình kết nối mặc định cho đầu đọc mã vạch Honeywell (chế độ Virtual COM)
        private const string DefaultScannerComPort = "COM3";
        private const int DefaultScannerBaudRate = 9600;

        // Đối tượng điều khiển kết nối và nhận dữ liệu từ đầu đọc Honeywell qua SerialPort
        private readonly HoneywellComScanner _comScanner = new HoneywellComScanner();

        // Bảng băm lưu vết các mã tem đã quét: Key = Mã định danh (CodeKey), Value = Bản ghi chi tiết
        private readonly Dictionary<string, ScanRecord> _scannedByCode = new Dictionary<string, ScanRecord>(StringComparer.OrdinalIgnoreCase);

        // Danh sách các từ khóa đánh dấu tem phế phẩm / tem lỗi cần dừng máy khẩn cấp
        private readonly string[] _errorMarkers = { "ERR", "ERROR", "NG", "FAIL", "BAD" };

        // Danh sách dữ liệu hiển thị trên DataGridView, tự động đồng bộ khi thêm/xóa dòng
        private readonly BindingList<ScannedRow> _rows = new BindingList<ScannedRow>();

        // Bộ đệm tích lũy ký tự khi máy quét hoạt động ở chế độ giả lập bàn phím (Keyboard Wedge / HID)
        private readonly StringBuilder _buffer = new StringBuilder();

        // Timer giám sát thời gian chờ (Timeout): Quá số giây không thấy tem -> Báo động dừng máy
        private readonly Timer _timeoutTimer = new Timer();

        // Timer chớp nháy màn hình giao diện khi phát hiện lỗi hoặc trùng tem
        private readonly Timer _alertBlinkTimer = new Timer();

        // Cờ và biến lưu trạng thái màu sắc phục vụ hiệu ứng chớp nháy cảnh báo
        private bool _isAlertBlinking = false;
        private bool _blinkToggle = false;
        private Color _originalBackColor;
        private Color _originalGridBackColor;
        private int _alertBeepCounter = 0;

        // Cấu hình giao diện người dùng (nạp/lưu từ ui_settings.ini)
        private UiPreferences _uiPrefs = new UiPreferences();
        private bool _showScanTimeColumn;
        private bool _suppressShowScanTimeEvent;

        // Cấu hình ẩn/hiện cụm cài đặt thời gian delay (Label + NumericUpDown)
        private bool _showDelaySetting = true;
        private bool _suppressDelayEvent;
        private bool _suppressDelaySecondsEvent;

        // Cấu hình quét mã trùng 100% quá 5 lần dừng luôn     
        private const int MaxDuplicateSkipCount = 5; // Cho phép bỏ qua tối đa 5 lần lặp; lần thứ 6 (> 5) coi như trùng tem -> dừng
        private readonly Dictionary<string, int> _duplicateCountByCode = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        // Cấu hình lưu lịch sử quét
        private static readonly string HistoryFolderC = @"C:\WFAAutoScanData";
        private static readonly string HistoryAllFileC = Path.Combine(HistoryFolderC, "history_all.txt");
        private string _currentDayKey = DateTime.Today.ToString("yyyyMMdd");
        private readonly List<HistoryItem> _allHistory = new List<HistoryItem>();
        #endregion

        #region 2. Khởi Tạo Form & Sự Kiện Giao Diện

        public MainForm()
        {
            InitializeComponent();

            // Cho phép Form bắt sự kiện bàn phím trước khi chuyển tới các Control con (phục vụ quét HID)
            KeyPreview = true;

            // Lưu lại màu nền chuẩn ban đầu để khôi phục sau khi tắt báo động
            _originalBackColor = BackColor;
            _originalGridBackColor = dgvScanned.BackgroundColor;

            // Cấu hình Timer chớp nháy cảnh báo (chu kỳ 350ms đổi màu một lần)
            _alertBlinkTimer.Interval = 350;
            _alertBlinkTimer.Tick += AlertBlinkTimer_Tick;

            // Gán nguồn dữ liệu cho DataGridView và khởi tạo các cột hiển thị
            dgvScanned.DataSource = _rows;
            SetupGridColumns();
            // Gán load lịch sử
            LoadHistoryFromC();
            // Nạp danh sách máy in đã cài đặt trên máy tính vào ComboBox
            LoadPrinters();
            cmbPrinter.SelectedIndexChanged += CmbPrinter_SelectedIndexChanged;

            // Đăng ký sự kiện nhận mã vạch và lỗi từ lớp điều khiển cổng COM máy quét
            _comScanner.BarcodeReceived += OnComBarcodeReceived;
            _comScanner.ScannerError += OnComScannerError;

            // Cấu hình Timer Timeout theo giá trị NumericUpDown (giây -> mili-giây)
            _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
            _timeoutTimer.Tick += TimeoutTimer_Tick;
            numTimeoutSec.ValueChanged += (_, __) =>
            {
                _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
                if (_isStarted && !_isStoppedByError) ResetTimer();
            };

            // Đăng ký sự kiện phím và các nút bấm chức năng
            txtManualTest.KeyDown += TxtManualTest_KeyDown;
            btnStart.Click += (_, __) => StartScanning();
            btnResume.Click += (_, __) => ResumeAfterError();
            btnExportExcel.Click += (_, __) => ExportExcel();
            btnClearList.Click += (_, __) => ClearList();
            btnRefreshCom.Click += (_, __) => LoadComPorts();
            btnExportExcelHistory.Click += (_, __) => ExportAllHistoryExcel();
            // Cho phép người dùng chuyển cổng COM linh hoạt khi đang chạy
            cboComPort.SelectedIndexChanged += CboComPort_SelectedIndexChanged;

            btnResume.Enabled = false;

            // Khởi tạo link bản quyền ở chân Form và nạp danh sách cổng COM
            InitLicenseFooterLabel();
            LoadComPorts();
            _timeoutTimer.Stop();

            // Nạp các tùy chọn cấu hình giao diện từ File / Registry
            InitAutoStartOption();
            InitShowScanTimeOption();
            InitDelayVisibilityOption();
            InitDelaySecondsOption();

            // Kiểm tra trạng thái bản quyền (kích hoạt nếu chưa hợp lệ)
            RefreshLicenseState(promptIfInvalid: true);

            // Cập nhật trạng thái hiển thị của nút Bắt đầu theo cờ cấu hình
            ApplyStartButtonState();

            // Gán sự kiện Form Shown để kích hoạt chế độ tự chạy (nếu được cấu hình)
            Shown -= Main_Shown_AutoStart;
            Shown += Main_Shown_AutoStart;
            
        }
        
        /// <summary>
        /// Hàm ghi nối, nạp hôm nay lên _rows, và tự khôi phục nếu 
        /// người dùng lỡ xóa _rows (nhưng không xóa history_all.txt khi bấm Xóa danh sách)
        /// </summary>
        /// <param name="code"></param>
        /// <param name="status"></param>
        /// <param name="addToTodayGrid"></param>
        private void AppendHistoryC(string code, string status, bool addToTodayGrid)
        {
            try
            {
                Directory.CreateDirectory(HistoryFolderC);
                string dayKey = DateTime.Today.ToString("yyyyMMdd");
                string safeCode = (code ?? "").Replace("\r", "").Replace("\n", "").Replace("|", "/");
                string safeStatus = (status ?? "").Replace("\r", "").Replace("\n", "").Replace("|", "/");

                File.AppendAllText(HistoryAllFileC, $"{dayKey}|{safeCode}|{safeStatus}{Environment.NewLine}", Encoding.UTF8);
                _allHistory.Add(new HistoryItem { DateKey = dayKey, Code = safeCode, Status = safeStatus });

                if (addToTodayGrid && dayKey == _currentDayKey)
                {
                    _stt++;
                    _rows.Add(new ScannedRow { STT = _stt, MaTem = safeCode, TrangThai = safeStatus });
                }
            }
            catch { }
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="actionName"></param>
        /// <returns></returns>
        private bool ConfirmActionPassword(string actionName)
        {
            using (var dlg = new Form
            {
                Text = $"Xác nhận mật khẩu - {actionName}",
                Width = 340,
                Height = 155,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                StartPosition = FormStartPosition.CenterParent,
                MaximizeBox = false,
                MinimizeBox = false
            })
            {
                var lbl = new Label { Left = 16, Top = 16, Width = 290, Text = "Nhập mật khẩu để thực hiện:" };
                var txt = new TextBox { Left = 16, Top = 42, Width = 290, UseSystemPasswordChar = true };
                var btnOk = new Button { Text = "Xác nhận", Left = 138, Top = 78, Width = 80, DialogResult = DialogResult.OK };
                var btnCancel = new Button { Text = "Hủy", Left = 226, Top = 78, Width = 80, DialogResult = DialogResult.Cancel };

                dlg.Controls.AddRange(new Control[] { lbl, txt, btnOk, btnCancel });
                dlg.AcceptButton = btnOk;
                dlg.CancelButton = btnCancel;

                if (dlg.ShowDialog(this) != DialogResult.OK)
                    return false;

                if (txt.Text != AdminActionPassword)
                {
                    MessageBox.Show(this, "Sai mật khẩu.", "Từ chối", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }

                return true;
            }
        }

      
        /// <summary>
        /// 
        /// </summary>
        private void LoadHistoryFromC()
        {
            _allHistory.Clear();
            _rows.Clear();
            _scannedByCode.Clear();
            _duplicateCountByCode.Clear();
            _stt = 0;
            _currentDayKey = DateTime.Today.ToString("yyyyMMdd");

            if (!File.Exists(HistoryAllFileC)) return;

            foreach (string line in File.ReadLines(HistoryAllFileC, Encoding.UTF8))
            {
                if (string.IsNullOrWhiteSpace(line)) continue;
                var parts = line.Split('|');
                if (parts.Length < 3) continue;

                var item = new HistoryItem { DateKey = parts[0], Code = parts[1], Status = parts[2] };
                _allHistory.Add(item);

                // Nạp lại bộ đếm/mã đã quét để giữ logic trùng lặp > 5 lần
                string codeKey = ExtractCodeKey(item.Code);
                if (!string.IsNullOrEmpty(codeKey) && !_scannedByCode.ContainsKey(codeKey))
                    _scannedByCode[codeKey] = new ScanRecord { FullCode = item.Code };

                // Chỉ hiện danh sách của ngày hôm nay trên bảng
                if (item.DateKey == _currentDayKey)
                {
                    _stt++;
                    _rows.Add(new ScannedRow { STT = _stt, MaTem = item.Code, TrangThai = item.Status });
                }
            }
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="dateKey"></param>
        /// <returns></returns>
        private static string FormatDateKeyForExcel(string dateKey)
        {
            if (string.IsNullOrWhiteSpace(dateKey)) return string.Empty;

            string digitsOnly = dateKey.Trim();
            if (DateTime.TryParseExact(
                digitsOnly,
                "yyyyMMdd",
                System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None,
                out DateTime dt))
            {
                return dt.ToString("dd/MM/yyyy"); // hoặc "yyyy-MM-dd"
            }

            return digitsOnly;
        }
        /// <summary>
        /// Nút Xuất Excel: chỉ 2 cột (Mã tem | Trạng thái) của toàn bộ lịch sử
        /// </summary>
        private void ExportAllHistoryExcel()
        {
            if (!ConfirmActionPassword("Xuất toàn bộ lịch sử Excel"))
            {
                txtManualTest?.Focus();
                return;
            }

            if (_allHistory == null || _allHistory.Count == 0)
            {
                MessageBox.Show(this, "Chưa có lịch sử quét để xuất.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
                return;
            }

            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"LichSuQuet_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK)
                {
                    txtManualTest?.Focus();
                    return;
                }

                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("History");

                    // Header hàng 1
                    ws.Cell(1, 1).Value = "Ngày";
                    ws.Cell(1, 2).Value = "Mã tem";
                    ws.Cell(1, 3).Value = "Trạng thái";

                    var headerRange = ws.Range(1, 1, 1, 3);
                    headerRange.Style.Font.Bold = true;
                    headerRange.Style.Fill.BackgroundColor = XLColor.LightGray;
                    headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                    int rowIdx = 2;
                    foreach (var item in _allHistory)
                    {
                        ws.Cell(rowIdx, 1).Value = FormatDateKeyForExcel(item.DateKey);
                        ws.Cell(rowIdx, 2).Value = item.Code;
                        ws.Cell(rowIdx, 3).Value = item.Status;
                        rowIdx++;
                    }

                    ws.SheetView.FreezeRows(1);
                    ws.Range(1, 1, Math.Max(1, rowIdx - 1), 3).SetAutoFilter();
                    ws.Columns(1, 3).AdjustToContents();
                    wb.SaveAs(sfd.FileName);
                }

                MessageBox.Show(this, "Xuất Excel thành công.", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
            }
        }



        /// <summary>
        /// Áp dụng trạng thái Ẩn/Hiện và Bật/Tắt cho nút "Bắt đầu" dựa theo cấu hình _requireManualStart.
        /// </summary>
        private void ApplyStartButtonState()
        {
            if (btnStart == null) return;

            btnStart.Visible = _requireManualStart;
            btnStart.Enabled = _requireManualStart && !_isStarted;
        }

        /// <summary>
        /// Xử lý tự động chạy sau khi Form đã hiển thị lên màn hình.
        /// </summary>
        private void Main_Shown_AutoStart(object sender, EventArgs e)
        {
            if (_autoStarted) return;

            // Nếu yêu cầu nhấn nút thủ công: Giữ trạng thái chờ bấm nút
            if (_requireManualStart)
            {
                _isStarted = false;
                ApplyStartButtonState();
                SetWaitingStartStatus("CHỜ BẮT ĐẦU — Chọn cổng COM / máy in rồi bấm 'Bắt đầu'...");
                txtManualTest.Focus();
                return;
            }

            // Nếu cấu hình tự động chạy: Kiểm tra bản quyền và khởi động pipeline quét
            if (!RefreshLicenseState(promptIfInvalid: false)) return;

            _autoStarted = true;
            if (!_isStarted)
            {
                StartScanning();
            }
        }

        /// <summary>
        /// Tự động ngắt kết nối cổng COM cũ và kết nối tới cổng COM mới khi người dùng thay đổi trên giao diện.
        /// </summary>
        private void CboComPort_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!_isStarted || _isStoppedByError) return;

            string newPort = GetSelectedComPort();
            if (string.IsNullOrWhiteSpace(newPort)) return;

            try
            {
                // Khởi động lại máy quét với cổng COM mới vừa chọn
                _comScanner.Start(newPort, DefaultScannerBaudRate);
                SetRunningStatus($"ĐANG CHẠY ({newPort}) — Chờ mã từ máy quét...");
            }
            catch (Exception ex)
            {
                SetRunningStatus($"LỖI MỞ CỔNG ({newPort}): {ex.Message} — Bạn vẫn có thể quét phím hoặc nhập ô test...");
            }
        }

        /// <summary>
        /// Xử lý khi nhấn phím Enter trên ô nhập mã test thủ công.
        /// </summary>
        private void TxtManualTest_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;

            // Chặn phát tiếng beep mặc định của Windows Forms khi nhấn Enter trong TextBox
            e.SuppressKeyPress = true;
            e.Handled = true;

            string code = txtManualTest.Text.Trim();
            if (string.IsNullOrEmpty(code)) return;

            // Kiểm tra xem hệ thống đã bắt đầu chạy chưa
            if (!_isStarted)
            {
                if (_requireManualStart)
                {
                    MessageBox.Show(this, "Hệ thống chưa bắt đầu. Vui lòng bấm nút 'Bắt đầu' trước khi quét hoặc nhập mã test.",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(this, "Hệ thống chưa sẵn sàng (vui lòng kiểm tra bản quyền hoặc cổng COM).",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }

            // Kiểm tra hệ thống có đang bị tạm dừng do lỗi tem / trùng mã không
            if (_isStoppedByError)
            {
                MessageBox.Show(this, "Hệ thống đang dừng do phát hiện tem lỗi hoặc trùng mã. Vui lòng xử lý và bấm 'Tiếp tục'.",
                    "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Xóa ô nhập và đưa chuỗi vào luồng xử lý mã tem
            txtManualTest.Clear();
            HandleCode(code);
        }

        /// <summary>
        /// Nạp số giây delay từ _uiPrefs vào NumericUpDown và gán sự kiện lưu file.
        /// </summary>
        private void InitDelaySecondsOption()
        {
            if (numTimeoutSec == null) return;

            if (numTimeoutSec.Maximum < _uiPrefs.DelaySeconds)
                numTimeoutSec.Maximum = Math.Max(numTimeoutSec.Maximum, 100000);

            decimal clamped = Math.Min(numTimeoutSec.Maximum, Math.Max(numTimeoutSec.Minimum, _uiPrefs.DelaySeconds));

            _suppressDelaySecondsEvent = true;
            numTimeoutSec.Value = clamped;
            _suppressDelaySecondsEvent = false;

            numTimeoutSec.ValueChanged -= numTimeoutSec_ValueChanged;
            numTimeoutSec.ValueChanged += numTimeoutSec_ValueChanged;
        }

        /// <summary>
        /// Lưu số giây delay xuống file ui_settings.ini khi thay đổi giá trị.
        /// </summary>
        private void numTimeoutSec_ValueChanged(object sender, EventArgs e)
        {
            if (_suppressDelaySecondsEvent || numTimeoutSec == null) return;
            _uiPrefs.DelaySeconds = (int)numTimeoutSec.Value;
            UiSettingsStore.Save(_uiPrefs, out _);
        }

        /// <summary>
        /// Đọc cấu hình ẩn/hiện cột thời gian quét từ file ui_settings.ini và đồng bộ CheckBox.
        /// </summary>
        private void InitShowScanTimeOption()
        {
            _uiPrefs = UiSettingsStore.Load();
            _showScanTimeColumn = _uiPrefs.ShowScanTime;

            if (chkShowScanTime == null) return;

            _suppressShowScanTimeEvent = true;
            chkShowScanTime.Checked = _showScanTimeColumn;
            _suppressShowScanTimeEvent = false;

            chkShowScanTime.CheckedChanged -= chkShowScanTime_CheckedChanged;
            chkShowScanTime.CheckedChanged += chkShowScanTime_CheckedChanged;
        }

        /// <summary>
        /// Ghi cấu hình giao diện ra file ui_settings.ini.
        /// </summary>
        private void PersistUiPrefs(string source)
        {
            UiSettingsStore.Save(_uiPrefs, out string err);
            this.Text = string.IsNullOrEmpty(err)
                ? $"[{source}] Scan={_uiPrefs.ShowScanTime}, Delay={_uiPrefs.ShowDelaySetting} | {UiSettingsStore.FilePath}"
                : $"[ERR {source}] {err}";
        }

        /// <summary>
        /// Xử lý khi người dùng thay đổi tùy chọn hiển thị cột thời gian.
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
        /// Khởi tạo trạng thái ẩn/hiện cụm cài đặt delay (lblTimeout, numTimeoutSec).
        /// </summary>
        private void InitDelayVisibilityOption()
        {
            _showDelaySetting = _uiPrefs.ShowDelaySetting;
            if (chkEnableDelay != null)
            {
                _suppressDelayEvent = true;
                chkEnableDelay.Checked = !_showDelaySetting; // Tick = Ẩn cụm delay
                _suppressDelayEvent = false;

                chkEnableDelay.CheckedChanged -= chkEnableDelay_CheckedChanged;
                chkEnableDelay.CheckedChanged += chkEnableDelay_CheckedChanged;
            }

            SetDelayControlsVisible(_showDelaySetting, saveToDisk: false);
        }

        /// <summary>
        /// Cập nhật hiển thị cụm điều khiển delay và lưu cấu hình nếu cần.
        /// </summary>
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

            if (saveToDisk) PersistUiPrefs("Delay");
        }

        /// <summary>
        /// Xử lý khi người dùng tick chọn ẩn/hiện cụm cài đặt delay.
        /// </summary>
        private void chkEnableDelay_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressDelayEvent) return;
            bool showDelay = !chkEnableDelay.Checked;
            SetDelayControlsVisible(showDelay, saveToDisk: true);
        }

        /// <summary>
        /// Đọc trạng thái tự khởi động cùng Windows từ Registry và đồng bộ lên CheckBox.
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
        /// Cập nhật cấu hình tự khởi động cùng Windows vào Registry.
        /// </summary>
        private void chkAutoStart_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressAutoStartEvent) return;

            bool enable = chkAutoStart.Checked;
            if (!StartupManager.SetEnabled(enable, out string error))
            {
                _suppressAutoStartEvent = true;
                chkAutoStart.Checked = !enable;
                _suppressAutoStartEvent = false;

                MessageBox.Show(this, $"Không cập nhật được tự khởi động: {error}", "Lỗi",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetRunningStatus(enable ? "Đã bật tự khởi động cùng Windows" : "Đã tắt tự khởi động cùng Windows");
        }

        /// <summary>
        /// Lớp phụ trợ lưu trữ thông tin cổng COM hiển thị trên ComboBox
        /// </summary>
        private sealed class ComPortItem
        {
            public string PortName { get; set; }
            public string DisplayName { get; set; }
            public override string ToString() => DisplayName;
        }

        #endregion

        #region 3. Quản Lý Bản Quyền (License Offline)

        /// <summary>
        /// Hiển thị hộp thoại yêu cầu người dùng nhập mã License kích hoạt phần mềm.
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
        /// Kiểm tra tính hợp lệ của bản quyền phần mềm và cập nhật giao diện tương ứng.
        /// </summary>
        private bool RefreshLicenseState(bool promptIfInvalid)
        {
            if (AppLicenseManager.IsLicenseValid(out string msg, out DateTime expDate))
            {
                ApplyStartButtonState();
                Text = "Quét Tem Máy In";

                if (_lblLicenseExpire != null)
                {
                    int daysLeft = Math.Max(0, (expDate.Date - DateTime.Today).Days);
                    _lblLicenseExpire.Text = $"HSD: {expDate:dd/MM/yyyy} (còn {daysLeft} ngày)";
                    _lblLicenseExpire.ForeColor = daysLeft <= 7 ? Color.DarkOrange : Color.DimGray;
                }

                if (!_isStarted && !_isStoppedByError)
                {
                    if (_requireManualStart)
                    {
                        SetWaitingStartStatus("CHỜ BẮT ĐẦU — Bấm 'Bắt đầu' để vận hành hệ thống...");
                    }
                    else
                    {
                        SetWaitingStartStatus($"SẴN SÀNG — {msg}");

                        // TỰ ĐỘNG KÍCH HOẠT QUÉT NGAY NẾU CHẾ ĐỘ AUTO VÀ FORM ĐÃ NẠP XONG
                        if (IsHandleCreated)
                        {
                            BeginInvoke((Action)(() =>
                            {
                                if (!_isStarted && !_isStoppedByError)
                                {
                                    StartScanning();
                                }
                            }));
                        }
                    }
                }

                return true;
            }

            // Bản quyền không hợp lệ hoặc hết hạn -> Khóa hệ thống
            _isStarted = false;
            if (btnStart != null)
            {
                btnStart.Visible = false;
                btnStart.Enabled = false;
            }

            if (_lblLicenseExpire != null)
            {
                _lblLicenseExpire.Text = "HSD: Chưa kích hoạt";
                _lblLicenseExpire.ForeColor = Color.Crimson;
            }

            SetRunningStatus($"CHƯA KÍCH HOẠT / HẾT HẠN — {msg}");

            if (!promptIfInvalid) return false;

            string machineId = AppLicenseManager.GetMachineId();
            while (true)
            {
                string inputKey = PromptLicenseKey(msg, machineId);
                if (inputKey == null) return false;

                if (AppLicenseManager.ValidateAndSaveKey(inputKey, out string okMsg))
                {
                    MessageBox.Show(this, okMsg, "Kích hoạt thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    bool isValid = RefreshLicenseState(promptIfInvalid: false);

                    // TỰ ĐỘNG CHẠY NGAY SAU KHI NHẬP KEY THÀNH CÔNG
                    if (isValid && !_requireManualStart && !_isStarted)
                    {
                        if (IsHandleCreated)
                        {
                            BeginInvoke((Action)(() => StartScanning()));
                        }
                        else
                        {
                            StartScanning();
                        }
                    }

                    return isValid;
                }

                MessageBox.Show(this, okMsg, "Key không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// Định dạng nhãn hiển thị thông tin bản quyền ở chân Form.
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
        /// Xử lý khi nhấn vào nhãn bản quyền để gia hạn hoặc nhập Key mới.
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

                    // TỰ ĐỘNG KÍCH HOẠT QUÉT NGAY SAU KHI GIA HẠN KEY (Không cần bấm Bắt đầu)
                    if (!_requireManualStart && !_isStarted)
                    {
                        StartScanning();
                    }
                    return;
                }

                MessageBox.Show(this, okMsg, "Key không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        #endregion

        #region 4. Quản Lý Thiết Bị (Cổng COM & Máy In)

        /// <summary>
        /// Lấy cổng COM đang được chọn trên ComboBox giao diện.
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
        /// Quét và nạp danh sách cổng COM khả dụng trên máy tính vào ComboBox.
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

                // Ưu tiên 1: Cổng từng được chọn trước đó
                if (string.Equals(port, previousPort, StringComparison.OrdinalIgnoreCase)) prevSelectIdx = i;

                // Ưu tiên 2: Cổng COM mặc định (COM3)
                if (string.Equals(port, DefaultScannerComPort, StringComparison.OrdinalIgnoreCase)) defaultSelectIdx = i;

                // Ưu tiên 0: Tự nhận diện thiết bị mang tên Voyager / Honeywell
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
        /// Truy vấn WMI để lấy tên thiết bị chi tiết gắn liền với cổng COM (vd: Honeywell 1450g (COM3)).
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
                // Bỏ qua lỗi WMI nếu bị giới hạn quyền tài khoản Windows
            }
            return result;
        }

        /// <summary>
        /// Nạp danh sách máy in đã cài đặt trong Windows vào ComboBox.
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

            // Tự động tìm máy in khớp với tên máy in nhãn Zebra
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
        /// Kiểm tra tên máy in có phải là máy in nhãn vật lý hay không (loại trừ máy in ảo PDF).
        /// </summary>
        private bool HasPhysicalPrinter(string printerName) =>
            !string.IsNullOrWhiteSpace(printerName) &&
            !string.Equals(printerName, "Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase);

        #endregion

        #region 5. Giải Mã Chuỗi Thời Gian & Phân Tích Mã Tem

        // Bảng đối chiếu ngày/tháng mã hoá thành 1 ký tự theo quy định tem nhà máy (1-9, A-Z)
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
        /// Quy đổi 1 cụm chuỗi thời gian thô thành định dạng chuẩn yyyy-MM-dd HH:mm:ss.
        /// Hỗ trợ định dạng 14 ký tự số thuần (yyyyMMddHHmmss) hoặc 12 ký tự nén.
        /// </summary>
        private string DecodeSingleTimePart(string rawPart)
        {
            if (string.IsNullOrWhiteSpace(rawPart)) return string.Empty;
            string s = rawPart.Trim().ToUpperInvariant();

            // Định dạng 1: 14 ký tự số thuần (vd: 20261215175854)
            if (s.Length >= 14 && DateTime.TryParseExact(s.Substring(0, 14), "yyyyMMddHHmmss",
                null, System.Globalization.DateTimeStyles.None, out DateTime dt14))
            {
                return dt14.ToString("yyyy-MM-dd HH:mm:ss");
            }

            // Định dạng 2: 12 ký tự nén (vd: 2026C2172525 -> Năm: 2026, Tháng: C=12, Ngày: 2=2, Giờ: 17:25:25)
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
        /// Tách các mốc thời gian từ mã tem sau dấu gạch chéo đầu tiên (lấy tối đa 2 mốc).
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
        /// Trích xuất mã định danh chính của tem: lấy 4 ký tự liền trước chuỗi "QRVNL" (vd: "A246").
        /// </summary>
        private string ExtractCodeKey(string trimmedCode)
        {
            if (string.IsNullOrWhiteSpace(trimmedCode)) return string.Empty;
            string head = trimmedCode.Split('/')[0].Trim().ToUpperInvariant();
            int qrIdx = head.IndexOf("QRVNL", StringComparison.OrdinalIgnoreCase);
            return qrIdx >= 4 ? head.Substring(qrIdx - 4, 4) : head;
        }

        /// <summary>
        /// Kiểm tra chuỗi có chứa các tiền tố lỗi hệ thống hoặc phế phẩm hay không.
        /// </summary>
        private bool IsErrorCode(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return true;
            string u = code.Trim().ToUpperInvariant();
            return _errorMarkers.Any(m => u.StartsWith(m + "_") || u.StartsWith(m + "-") || u == m);
        }

        /// <summary>
        /// Kiểm tra tính hợp lệ của cấu trúc tem sản xuất:
        /// - Chuẩn 1: Có đúng 3 dấu gạch chéo '/', tổng độ dài >= 50 ký tự.
        /// - Chuẩn 2: Có đúng 7 dấu gạch chéo '/', tổng độ dài >= 100 ký tự và không chứa từ khóa lỗi.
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
        /// Bắt đầu phiên làm việc quét tem: Mở cổng COM và kích hoạt Timer giám sát.
        /// </summary>
        private void StartScanning()
        {
            if (!RefreshLicenseState(promptIfInvalid: true)) return;
            if (_isStarted) return;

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
                catch
                {
                    comOpened = false;
                }
            }

            _isStarted = true;
            _isStoppedByError = false;
            _buffer.Clear();

            // GIỮ NGUYÊN trạng thái cho phép đổi cổng COM và Tải lại COM khi đang quét
            cboComPort.Enabled = true;
            btnRefreshCom.Enabled = true;
            btnResume.Enabled = false;

            ApplyStartButtonState();

            SetRunningStatus(comOpened
                ? $"ĐANG CHẠY ({comPort}) — Chờ mã từ máy quét..."
                : "ĐANG CHẠY (chưa mở COM / kiểm tra kết nối) — Quét phím hoặc nhập ô test...");

            ResetTimer();
            txtManualTest.Clear();
            txtManualTest.Focus();
        }

        /// <summary>
        /// Xử lý chuỗi mã vạch vừa nhận được từ đầu đọc COM, máy quét phím hoặc ô nhập thủ công.
        /// </summary>
        private void HandleCode(string code)
        {
            if (!RefreshLicenseState(promptIfInvalid: false) || !_isStarted || _isStoppedByError) return;

            // Đổi ngày -> cập nhật khóa ngày để bảng chỉ giữ mã của hôm nay
            string todayKey = DateTime.Today.ToString("yyyyMMdd");
            if (!string.Equals(todayKey, _currentDayKey, StringComparison.Ordinal))
            {
                LoadHistoryFromC();
            }

            string trimmedCode = code?.Trim() ?? string.Empty;
            DateTime now = DateTime.Now;

            // 1. Kiểm tra cấu trúc tem / tem mờ / mã lỗi
            if (IsInvalidLabel(trimmedCode))
            {
                _timeoutTimer.Stop();
                string displayCode = string.IsNullOrEmpty(trimmedCode) ? "(RỖNG / MỜ)" : trimmedCode;
                AddRow(now, displayCode, "Tem Mờ / Lỗi");
                AppendHistoryC(displayCode, "loi_tem", addToTodayGrid: false);
                StopWithError($"DỪNG — Tem mờ / sai cấu trúc / mã lỗi: {displayCode}");
                return;
            }

            // 2. Trích xuất khóa định danh chính và khóa thời gian
            string codeKey = ExtractCodeKey(trimmedCode);
            var (rawTimeKey, normTimeKey) = ExtractTimeKeys(trimmedCode);

            // 3. Kiểm tra trùng mã trong lịch sử quét
            if (!string.IsNullOrEmpty(codeKey) && _scannedByCode.TryGetValue(codeKey, out ScanRecord prevRecord))
            {
                // Trường hợp 3a: Quét lại chính xác tem đã có
                bool isFullMatch = string.Equals(prevRecord.FullCode, trimmedCode, StringComparison.OrdinalIgnoreCase);
                bool isSameRawTime = !string.IsNullOrEmpty(rawTimeKey) && string.Equals(prevRecord.RawTimeKey, rawTimeKey, StringComparison.OrdinalIgnoreCase);
                bool isSameNormTime = !string.IsNullOrEmpty(normTimeKey) && string.Equals(prevRecord.NormTimeKey, normTimeKey, StringComparison.OrdinalIgnoreCase);

                if (isFullMatch || isSameRawTime || isSameNormTime)
                {
                    int repeatCount = _duplicateCountByCode.TryGetValue(codeKey, out int c) ? c + 1 : 1;
                    _duplicateCountByCode[codeKey] = repeatCount;

                    // Lặp quá 5 lần (từ lần thứ 6 trở đi) -> DỪNG MÁY, coi như trùng tem
                    if (repeatCount > MaxDuplicateSkipCount)
                    {
                        _timeoutTimer.Stop();
                        string status = $"trung_tem_lap_{repeatCount}";
                        // Không muốn lưu thêm số lần lặp vào file history
                        //AddRow(now, trimmedCode, $"Trùng Tem (lặp {repeatCount} lần)");
                        //AppendHistoryC(trimmedCode, status, addToTodayGrid: false);
                        StopWithError($"DỪNG — Mã {codeKey} quét lặp quá {MaxDuplicateSkipCount} lần (lần thứ {repeatCount})");
                        return;
                    }

                    // Từ lần 1 đến lần 5: bỏ qua không thêm dòng / không dừng
                    SetDuplicateStatus($"Quét lại lần {repeatCount}/{MaxDuplicateSkipCount} ({codeKey}) — bỏ qua không thêm dòng / không dừng");
                    //AppendHistoryC(trimmedCode, $"lap_lan_{repeatCount}", addToTodayGrid: false);
                    ResetTimer();
                    return;
                }

                // Trường hợp 3b: CÙNG MÃ ĐỊNH DANH NHƯNG KHÁC THỜI GIAN -> Trùng mã / dán đè tem -> DỪNG MÁY!
                _timeoutTimer.Stop();
                AddRow(now, trimmedCode, "Trùng Mã Trước");
                AppendHistoryC(trimmedCode, "Trùng Mã Trước", addToTodayGrid: false);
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
                _duplicateCountByCode[codeKey] = 0;
            }

            // 5. Thêm dòng trạng thái OK lên bảng, ghi lịch sử ổ C và làm mới Timer
            AddRow(now, trimmedCode, "OK");
            AppendHistoryC(trimmedCode, "ok", addToTodayGrid: false);
            SetRunningStatus($"Đã quét #{_stt}: {trimmedCode} ({now:HH:mm:ss})");
            ResetTimer();
        }


        /// <summary>
        /// Callback nhận dữ liệu từ đầu đọc Honeywell qua cổng Virtual COM (chuyển luồng về UI).
        /// </summary>
        private void OnComBarcodeReceived(string barcode)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke(new Action<string>(OnComBarcodeReceived), barcode); return; }
            if (_isStarted && !_isStoppedByError) HandleCode(barcode);
        }

        /// <summary>
        /// Callback khi cổng COM gặp sự cố ngắt kết nối vật lý.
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
        /// Sự kiện Timeout: Quá số giây cài đặt mà không có tem mới đi qua máy quét.
        /// </summary>
        private void TimeoutTimer_Tick(object sender, EventArgs e)
        {
            if (!_isStarted || _isStoppedByError) return;
            _timeoutTimer.Stop();
            StopWithError($"DỪNG — Quá {numTimeoutSec.Value}s không thấy mã mới / tem mờ không quét được.");
        }

        /// <summary>
        /// Bắt ký tự từ máy quét hoạt động ở chế độ bàn phím (Keyboard Wedge / USB HID).
        /// </summary>
        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);

            // Nếu con trỏ đang nằm trong ô nhập test thủ công -> Bỏ qua để sự kiện KeyDown của TextBox xử lý
            if (txtManualTest != null && txtManualTest.Focused) return;

            if (!_isStarted || _isStoppedByError)
            {
                if (_isStoppedByError) e.Handled = true;
                return;
            }

            // Gặp ký tự kết thúc dòng (\r hoặc \n) -> Hoàn tất nhận 1 mã vạch
            if (e.KeyChar == '\r' || e.KeyChar == '\n')
            {
                e.Handled = true;
                string code = _buffer.ToString().Trim();
                _buffer.Clear();
                if (!string.IsNullOrEmpty(code))
                {
                    HandleCode(code);
                }
                return;
            }

            // Tích lũy ký tự vào bộ đệm
            if (!char.IsControl(e.KeyChar))
            {
                _buffer.Append(e.KeyChar);
                ResetTimer();
            }
        }

        /// <summary>
        /// Khởi động lại đồng hồ đếm ngược thời gian chờ tem tiếp theo.
        /// </summary>
        private void ResetTimer()
        {
            _timeoutTimer.Stop();
            _timeoutTimer.Start();
        }

        #endregion

        #region 7. Cấu Hình Bảng Lưới & Thao Tác Dữ Liệu

        /// <summary>
        /// Khởi tạo tiêu đề cột, độ rộng và định dạng màu sắc cho DataGridView.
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
                AddCol(nameof(ScannedRow.MaTem), "Mã tem", 82, 360);
            }

            AddCol(nameof(ScannedRow.TrangThai), "Trạng thái", 10, 85);
        }

        /// <summary>
        /// Thêm 1 dòng kết quả quét mới vào lưới và tự động cuộn xuống dòng cuối cùng.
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
        /// Xóa sạch dữ liệu hiển thị, đặt lại bộ nhớ đệm và đưa hệ thống về trạng thái ban đầu.
        /// </summary>
        private void ClearList()
        {
            if (!ConfirmActionPassword("Xóa danh sách"))
            {
                if (txtManualTest != null) txtManualTest.Focus();
                return;
            }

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
            _duplicateCountByCode.Clear();
            _stt = 0;
            // Giữ nguyên cho phép mở/tải cổng COM
            cboComPort.Enabled = true;
            btnRefreshCom.Enabled = true;
            btnResume.Enabled = false;

            if (_requireManualStart)
            {
                ApplyStartButtonState();
                SetWaitingStartStatus("Đã xóa danh sách — Bấm 'Bắt đầu' để chạy lại...");
            }
            else
            {
                // Ở chế độ tự động chạy: Xóa xong tự động kích hoạt lại phiên làm việc
                StartScanning();
            }

            if (txtManualTest != null) txtManualTest.Focus();
        }


        #endregion

        #region 8. Cảnh Báo Lỗi, Âm Thanh & Điều Khiển Máy In Spooler

        /// <summary>
        /// Đổi màu nền và chữ đệ quy cho các Control bên trong Form khi bật/tắt báo động.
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
        /// Bật cảnh báo: Chớp nháy giao diện màu đỏ và phát âm thanh cảnh báo ngắt quãng.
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
        /// Tắt cảnh báo: Khôi phục lại màu sắc bình thường của giao diện.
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

            // Đưa dòng cuối cùng về định dạng bình thường
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = Color.White;
                cell.ForeColor = Color.Black;
            }
        }

        /// <summary>
        /// Timer đổi màu luân phiên giữa 2 tông đỏ tạo hiệu ứng nhấp nháy khẩn cấp.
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

            // Cứ mỗi 4 nhịp nháy (~1.4 giây) phát 1 hồi còi báo động
            if (++_alertBeepCounter % 4 == 0) PlayAlertBeepOnce();
        }

        /// <summary>
        /// Đổi tông màu cảnh báo trên toàn bộ các thành phần giao diện.
        /// </summary>
        private void ApplyAlertFrameColor(bool alertPhase)
        {
            BackColor = alertPhase ? Color.FromArgb(180, 20, 28) : Color.FromArgb(115, 10, 16);
            dgvScanned.BackgroundColor = alertPhase ? Color.FromArgb(255, 225, 228) : Color.FromArgb(255, 200, 205);

            lblStatus.BackColor = alertPhase ? Color.Red : Color.FromArgb(139, 0, 0);
            lblStatus.ForeColor = Color.White;

            Color panelRed = alertPhase ? Color.FromArgb(200, 30, 36) : Color.FromArgb(135, 15, 20);
            SetControlsColor(this, Color.White, panelRed);

            // Tô màu dòng tem lỗi trên bảng để công nhân nhận diện
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = alertPhase ? Color.Crimson : Color.DarkRed;
                cell.ForeColor = Color.White;
            }
        }

        /// <summary>
        /// Phát 2 tiếng Beep cảnh báo qua loa Mainboard/Speaker.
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
        /// Tạm dừng hệ thống khi phát hiện lỗi/trùng tem: Phát báo động và Pause Spooler máy in Zebra.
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
                lblStatus.Text = $"{message} | Máy tính không kết nối máy in — đã dừng, xử lý xong bấm 'Tiếp tục'.";
                return;
            }

            // Gọi hàm tạm dừng máy in trong luồng phụ (Task.Run) để tránh đơ giao diện
            lblStatus.Text = $"{message} | Đang tạm dừng Spooler máy in [{targetPrinter}]...";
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
                            : $"{message} | Không dừng được Spooler [{targetPrinter}] (vui lòng kiểm tra tên máy in).";
                    }));
                });
        }

        /// <summary>
        /// Tiếp tục vận hành sau khi công nhân đã gỡ bỏ tem lỗi và bấm nút "Tiếp tục".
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
        /// Xuất toàn bộ danh sách tem đã quét ra file Excel .xlsx với định dạng bảng biểu chuẩn.
        /// </summary>
        private void ExportExcel()
        {
            if (!ConfirmActionPassword("Xuất Excel"))
            {
                txtManualTest.Focus();
                return;
            }

            string todayKey = DateTime.Today.ToString("yyyyMMdd");
            string todayDisplay = DateTime.Today.ToString("dd/MM/yyyy");

            // 1. Lấy danh sách chỉ trong ngày hiện tại
            var todayItems = (_allHistory ?? new List<HistoryItem>())
                .Where(x => string.Equals(x.DateKey?.Trim(), todayKey, StringComparison.Ordinal))
                .ToList();

            bool useRowsFallback = todayItems.Count == 0 && _rows != null && _rows.Count > 0;
            int totalCount = useRowsFallback ? _rows.Count : todayItems.Count;

            if (totalCount == 0)
            {
                MessageBox.Show(this, "Chưa có dữ liệu của ngày hôm nay để xuất Excel.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest.Focus();
                return;
            }

            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"DanhSachTem_{todayKey}_{DateTime.Now:HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK)
                {
                    txtManualTest.Focus();
                    return;
                }

                using (var wb = new XLWorkbook())
                {
                    var ws = wb.Worksheets.Add("DanhSachMa");

                    // 2. Header: Ngày | STT | (Thời gian) | Mã tem | Trạng thái
                    var headers = new List<string> { "Ngày", "STT" };
                    if (_showScanTimeColumn) headers.Add("Thời gian");
                    headers.Add("Mã tem");
                    headers.Add("Trạng thái");

                    int lastCol = headers.Count;
                    int colNgay = 1;
                    int colStt = 2;
                    int colTime = _showScanTimeColumn ? 3 : -1;
                    int colMaTem = _showScanTimeColumn ? 4 : 3;
                    int colTrangThai = lastCol;

                    for (int i = 0; i < headers.Count; i++)
                        ws.Cell(1, i + 1).Value = headers[i];

                    int lastRow = totalCount + 1;

                    var table = ws.Range(1, 1, lastRow, lastCol);
                    table.Style.Font.FontName = "Segoe UI";
                    table.Style.Font.FontSize = 10;
                    table.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                    var headerRange = ws.Range(1, 1, 1, lastCol);
                    headerRange.Style.Font.Bold = true;
                    headerRange.Style.Font.FontSize = 11;
                    headerRange.Style.Font.FontColor = XLColor.White;
                    headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
                    headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws.Row(1).Height = 24;

                    // 3. Ghi dữ liệu ngày hiện tại
                    for (int i = 0; i < totalCount; i++)
                    {
                        int r = i + 2;
                        string code;
                        string status;
                        string timeText = string.Empty;
                        int sttValue = i + 1;

                        if (useRowsFallback)
                        {
                            var row = _rows[i];
                            sttValue = row.STT > 0 ? row.STT : i + 1;
                            timeText = _showScanTimeColumn ? (row.ThoiGian ?? string.Empty) : string.Empty;
                            code = row.MaTem;
                            status = row.TrangThai;
                        }
                        else
                        {
                            var item = todayItems[i];
                            code = item.Code;
                            status = item.Status;
                        }

                        ws.Cell(r, colNgay).Value = todayDisplay;
                        ws.Cell(r, colStt).Value = sttValue;
                        if (_showScanTimeColumn && colTime > 0)
                            ws.Cell(r, colTime).Value = timeText;
                        ws.Cell(r, colMaTem).Value = code;
                        ws.Cell(r, colTrangThai).Value = status;
                        ws.Row(r).Height = 20;

                        if (i % 2 == 1)
                            ws.Range(r, 1, r, lastCol).Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F6FA");

                        bool isOk = string.Equals(status?.Trim(), "OK", StringComparison.OrdinalIgnoreCase);
                        var statusCell = ws.Cell(r, colTrangThai);
                        statusCell.Style.Font.Bold = true;
                        statusCell.Style.Font.FontColor = XLColor.FromHtml(isOk ? "#1E7E34" : "#C0392B");
                    }

                    // 4. Căn lề, viền, AutoFilter, Freeze, AutoFit
                    ws.Range(2, colNgay, lastRow, colNgay).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    ws.Range(2, colStt, lastRow, colStt).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    if (_showScanTimeColumn && colTime > 0)
                        ws.Range(2, colTime, lastRow, colTime).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                    ws.Range(2, colMaTem, lastRow, colMaTem).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                    ws.Range(2, colTrangThai, lastRow, colTrangThai).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                    table.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    table.Style.Border.OutsideBorderColor = XLColor.FromHtml("#BFBFBF");
                    table.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    table.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");

                    ws.Range(1, 1, lastRow, lastCol).SetAutoFilter();
                    ws.SheetView.FreezeRows(1);
                    ws.Columns(1, lastCol).AdjustToContents();

                    foreach (var col in ws.Columns(1, lastCol))
                        col.Width += 4;

                    if (ws.Column(colMaTem).Width > 85)
                    {
                        ws.Column(colMaTem).Width = 85;
                        ws.Column(colMaTem).Style.Alignment.WrapText = true;
                    }

                    wb.SaveAs(sfd.FileName);
                }

                MessageBox.Show(this, $"Xuất Excel ngày {todayDisplay} thành công!", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
        /// Cấu trúc lưu vết của một mã tem đã quét thành công để phục vụ so sánh trùng mã.
        /// </summary>
        private sealed class ScanRecord
        {
            public string FullCode { get; set; }       // Chuỗi mã vạch nguyên bản
            public string RawTimeKey { get; set; }     // Chuỗi thời gian thô (vd: 2026C2172525)
            public string NormTimeKey { get; set; }    // Chuỗi thời gian sau quy đổi (vd: 2026-12-02 17:25:25)
            public DateTime FirstSeenAt { get; set; }  // Thời điểm quét lần đầu
        }

        /// <summary>
        /// Driver điều khiển đầu đọc mã vạch Honeywell qua cổng Virtual Serial Port (COM).
        /// Hỗ trợ ghép mảnh dữ liệu theo dòng (\r, \n) và lọc hiện tượng dội phím/rung tia (Debounce).
        /// </summary>
        private sealed class HoneywellComScanner : IDisposable
        {
            private readonly object _lock = new object();
            private readonly StringBuilder _scannerBuffer = new StringBuilder();
            private SerialPort _port;
            private string _lastBarcode = string.Empty;
            private DateTime _lastScanTime = DateTime.MinValue;

            public event Action<string> BarcodeReceived; // Bắn ra khi nhận hoàn chỉnh 1 mã vạch
            public event Action<string> ScannerError;    // Bắn ra khi có lỗi cổng kết nối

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

                        // Cắt chuỗi hoàn chỉnh dựa theo ký tự xuống dòng (\r hoặc \n)
                        while (true)
                        {
                            string cur = _scannerBuffer.ToString();
                            int idx = cur.IndexOfAny(new[] { '\r', '\n' });
                            if (idx < 0) break;

                            string line = cur.Substring(0, idx).Trim();
                            int next = idx;
                            while (next < cur.Length && (cur[next] == '\r' || cur[next] == '\n')) next++;
                            _scannerBuffer.Remove(0, next);

                            // Lọc rung tia / dội mã lặp lại trong khoảng thời gian cực ngắn (< 300ms)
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
            /// Chống hiện tượng đầu đọc gửi 2 gói tin cùng 1 mã trong thời gian dưới 300ms.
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
        /// Gọi Win32 API từ thư viện winspool.drv để Pause / Resume Spooler máy in Zebra trong Windows.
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
    /// Model đại diện cho 1 dòng dữ liệu hiển thị trên DataGridView và xuất file Excel.
    /// </summary>
    public class ScannedRow
    {
        public int STT { get; set; }          // Số thứ tự
        public string ThoiGian { get; set; }  // Thời điểm quét (yyyy-MM-dd HH:mm:ss)
        public string MaTem { get; set; }     // Dữ liệu chuỗi mã tem
        public string TrangThai { get; set; } // Kết quả kiểm tra: OK, Trùng Mã Trước, Tem Mờ / Lỗi
    }
    public class HistoryItem
    {
        public string DateKey { get; set; }
        public string Code { get; set; }
        public string Status { get; set; }
    }
}
