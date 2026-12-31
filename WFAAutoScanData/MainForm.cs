using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.IO.Ports;
using System.Linq;
using System.Management;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using ClosedXML.Excel;
using WFAAutoScanData.WFAAutoScanData;
using WFPAutoScanData;
using AppLicenseManager = WFAAutoScanData.OfflineLicenseManager;

namespace WFAAutoScanData
{
    public partial class MainForm : Form
    {
        #region 1. Khai Báo Biến & Cấu Hình
        // 👉 CÁC BIẾN PHỤC VỤ BẢO VỆ DỮ LIỆU 3 LỚP AN TOÀN TUYỆT ĐỐI
        private FileStream _historyFileLock;
        private static readonly string HiddenBackupFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "WFAAutoScanData");
        private static readonly string HiddenBackupFile = Path.Combine(HiddenBackupFolder, "history_backup.bak");
        private static readonly object _fileWriteLock = new object();

        // 👉 Các biến phục vụ tối ưu nạp và Update dòng nợ siêu tốc
        private long _todayByteOffset = 0;
        private readonly List<HistoryItem> _todayHistory = new List<HistoryItem>();
        // 👉 Cờ phòng vệ chống lặp đệ quy vô hạn khi khôi phục dữ liệu lỗi
        private bool _isRestoring = false;
        private bool _requireManualStart = false;
        private bool _autoStarted = false;
        private bool _isStarted = false;
        private bool _isStoppedByError = false;
        private int _stt = 0;
        private const string AdminActionPassword = "0000";
        private bool _suppressAutoStartEvent;
        private string _zebraPrinterName = "Zebra ZT411CNPriter";
        private const string DefaultScannerComPort = "COM3";
        private const int DefaultScannerBaudRate = 9600;
        private readonly HoneywellComScanner _comScanner = new HoneywellComScanner();
        private readonly Dictionary<string, ScanRecord> _scannedByCode = new Dictionary<string, ScanRecord>(StringComparer.OrdinalIgnoreCase);
        private readonly BindingList<ScannedRow> _rows = new BindingList<ScannedRow>();
        private readonly StringBuilder _buffer = new StringBuilder();
        private readonly Timer _timeoutTimer = new Timer();
        private readonly Timer _alertBlinkTimer = new Timer();
        private bool _isAlertBlinking = false;
        private bool _blinkToggle = false;
        private Color _originalBackColor;
        private Color _originalGridBackColor;
        private int _alertBeepCounter = 0;
        private UiPreferences _uiPrefs = new UiPreferences();
        private bool _showScanTimeColumn;
        private bool _suppressShowScanTimeEvent;
        private bool _showDelaySetting = true;
        private bool _suppressDelayEvent;
        private bool _suppressDelaySecondsEvent;
        private const int MaxDuplicateSkipCount = 10;
        private readonly Dictionary<string, int> _duplicateCountByCode = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private static readonly string HistoryFolderC = @"C:\WFAAutoScanData";

        // Hàm lấy đường dẫn file chính và backup động theo năm
        private static string GetHistoryFileC(int? year = null) =>
            Path.Combine(HistoryFolderC, $"history_{year ?? DateTime.Today.Year}.txt");

        private static string GetHiddenBackupFile(int? year = null) =>
            Path.Combine(HiddenBackupFolder, $"history_backup_{year ?? DateTime.Today.Year}.bak");

        // Thuộc tính động trỏ tới tệp của năm hiện tại
        private string CurrentHistoryFileC => GetHistoryFileC();
        private string CurrentHiddenBackupFile => GetHiddenBackupFile();

        private string _currentDayKey = DateTime.Today.ToString("yyyyMMdd");
        private readonly List<HistoryItem> _allHistory = new List<HistoryItem>();

        // Cấu hình thứ tự A001 -> Z999 & Giới hạn nợ tem
        private const int MaxCurrentDebtCount = 50;
        private const int MaxDailyTotalDebtCount = 500;
        private string _expectedCode = "A001";
        private int _dailyDebtCount = 0;
        private readonly Dictionary<string, ScannedRow> _pendingDebts = new Dictionary<string, ScannedRow>(StringComparer.OrdinalIgnoreCase);
        #endregion

        #region 2. Khởi Tạo Form & Sự Kiện Giao Diện
        public MainForm()
        {
            InitializeComponent();
            KeyPreview = true;
            _originalBackColor = BackColor;
            _originalGridBackColor = dgvScanned.BackgroundColor;
            _alertBlinkTimer.Interval = 350;
            _alertBlinkTimer.Tick += AlertBlinkTimer_Tick;
            dgvScanned.DataSource = _rows;
            SetupGridColumns();
            dgvScanned.CellFormatting += DgvScanned_CellFormatting;
            LoadPrinters();
            cmbPrinter.SelectedIndexChanged += CmbPrinter_SelectedIndexChanged;
            _comScanner.BarcodeReceived += OnComBarcodeReceived;
            _comScanner.ScannerError += OnComScannerError;
            _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
            _timeoutTimer.Tick += TimeoutTimer_Tick;
            numTimeoutSec.ValueChanged += (_, __) =>
            {
                _timeoutTimer.Interval = (int)numTimeoutSec.Value * 1000;
                if (_isStarted && !_isStoppedByError) ResetTimer();
            };
            txtManualTest.KeyDown += TxtManualTest_KeyDown;
            btnStart.Click += (_, __) => StartScanning();
            btnResume.Click += (_, __) => ResumeAfterError();
            btnExportExcel.Click += (_, __) => ExportExcel();
            btnClearList.Click += (_, __) => ClearList();
            btnRefreshCom.Click += (_, __) => LoadComPorts();
            btnExportExcelHistory.Click += (_, __) => ExportAllHistoryExcel();
            btnStop.Click += (_, __) => StopScanning();

            // Nút Dạng 1: Xuất nhanh nợ hôm nay ở chân form
            var btnExportDebt = Controls.Find("btnExportDebt", true).FirstOrDefault() as Button;
            if (btnExportDebt != null) btnExportDebt.Click += (_, __) => ExportPendingDebtExcel();

            // Nút Dạng 2: Xuất nợ lọc từ ngày A đến ngày B ở cụm trên
            var btnExportDebtByDate = Controls.Find("btnExportDebtByDate", true).FirstOrDefault() as Button;
            if (btnExportDebtByDate != null) btnExportDebtByDate.Click += (_, __) => ExportDebtByDateRangeExcel();

            cboComPort.SelectedIndexChanged += CboComPort_SelectedIndexChanged;
            btnResume.Enabled = false;
            InitLicenseFooterLabel();
            LoadComPorts();
            _timeoutTimer.Stop();
            InitAutoStartOption();
            InitShowScanTimeOption();
            InitDelayVisibilityOption();
            InitDelaySecondsOption();
            InitStartCodeOption();

            // Đặt trước dòng LoadHistoryFromC(); Bảo vệ file history 3 lớp an toàn
            EnsureHistoryIntegrity();
            LockHistoryFileFromDeletion();

            LoadHistoryFromC();
            RefreshLicenseState(promptIfInvalid: true);
            ApplyStartButtonState();
            Shown -= Main_Shown_AutoStart;
            Shown += Main_Shown_AutoStart;
        }

        /// <summary>
        /// Nạp mã bắt đầu từ file ui_settings.ini, nhấp đúp để mở khóa và lưu
        /// </summary>
        private void InitStartCodeOption()
        {
            _expectedCode = !string.IsNullOrWhiteSpace(_uiPrefs.StartLabelCode)
                ? _uiPrefs.StartLabelCode.Trim().ToUpperInvariant()
                : "A001";
            if (txtStartCode != null)
            {
                txtStartCode.Text = _expectedCode;
                txtStartCode.ReadOnly = true;
                txtStartCode.DoubleClick += (s, e) =>
                {
                    if (!ConfirmActionPassword("Sửa mã bắt đầu"))
                    {
                        txtManualTest.Focus();
                        return;
                    }
                    txtStartCode.ReadOnly = false;
                    txtStartCode.SelectAll();
                };
            }

            if (btnSaveStartCode != null)
            {
                btnSaveStartCode.Click += (s, e) =>
                {
                    if (txtStartCode == null) return;
                    string input = txtStartCode.Text.Trim().ToUpperInvariant();
                    if (BarcodeHelper.CodeToSequenceIndex(input) >= 0)
                    {
                        _expectedCode = input;
                        _uiPrefs.StartLabelCode = input;
                        UiSettingsStore.Save(_uiPrefs, out string err);
                        if (string.IsNullOrEmpty(err))
                        {
                            txtStartCode.ReadOnly = true;
                            MessageBox.Show(this,
                                $"Đã lưu mã bắt đầu: {input}\nKể từ ca làm việc tiếp theo hệ thống sẽ tự động bắt đầu với mã này và ô nhập đã được khóa lại.",
                                "Thành công",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show(this, $"Lỗi ghi file cấu hình: {err}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                    }
                    else
                    {
                        MessageBox.Show(this,
                            "Mã bắt đầu không đúng định dạng cấu trúc!\nVí dụ đúng chuẩn: A001, A246, B002...",
                            "Lỗi định dạng",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                        txtStartCode.Text = _expectedCode;
                        txtStartCode.ReadOnly = true;
                        txtStartCode.Focus();
                    }
                };
            }
        }

        private void SetupGridColumns()
        {
            dgvScanned.DataSource = null;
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

            AddCol(nameof(ScannedRow.STT), "STT", 6, 45);
            AddCol(nameof(ScannedRow.MaDon), "Mã đơn", 12, 80);

            if (_showScanTimeColumn)
            {
                AddCol(nameof(ScannedRow.ThoiGian), "Thời gian", 16, 130);
                AddCol(nameof(ScannedRow.MaTem), "Mã tem", 56, 300);
            }
            else
            {
                AddCol(nameof(ScannedRow.MaTem), "Mã tem", 72, 360);
            }
            AddCol(nameof(ScannedRow.TrangThai), "Trạng thái", 10, 85);

            if (_rows != null)
            {
                dgvScanned.DataSource = _rows;
            }
        }

        private void DgvScanned_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _rows.Count) return;
            var row = _rows[e.RowIndex];
            if (row == null) return;
            if (string.Equals(row.TrangThai, "Nợ tem", StringComparison.OrdinalIgnoreCase))
            {
                e.CellStyle.BackColor = Color.FromArgb(255, 243, 205);
                e.CellStyle.ForeColor = Color.FromArgb(133, 100, 4);
                e.CellStyle.Font = new Font(dgvScanned.Font, FontStyle.Bold);
            }
            else if (string.Equals(row.TrangThai, "Đã trả nợ", StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(row.TrangThai, "TraNo_OK", StringComparison.OrdinalIgnoreCase))
            {
                e.CellStyle.BackColor = Color.FromArgb(235, 247, 238);
                e.CellStyle.ForeColor = Color.FromArgb(30, 126, 52);
                e.CellStyle.Font = new Font(dgvScanned.Font, FontStyle.Bold);
            }
        }
        #endregion

        #region 6. Xử Lý Luồng Quét & Logic So Khớp Mã & Nợ Tem
        private void StartScanning()
        {
            if (!RefreshLicenseState(promptIfInvalid: true)) return;
            if (_isStarted) return;
            StopErrorVisualAndSoundAlert();
            string comPort = GetSelectedComPort();
            bool comOpened = false;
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
            cboComPort.Enabled = true;
            btnRefreshCom.Enabled = true;
            btnResume.Enabled = false;
            ApplyStartButtonState();
            SetRunningStatus(comOpened
                ? $"ĐANG CHẠY ({comPort}) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}"
                : $"ĐANG CHẠY (chưa mở COM) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}");
            ResetTimer();
            txtManualTest.Clear();
            txtManualTest.Focus();
        }

        private void HandleCode(string code)
        {
            if (!RefreshLicenseState(promptIfInvalid: false) || !_isStarted || _isStoppedByError) return;
            string todayKey = DateTime.Today.ToString("yyyyMMdd");
            if (!string.Equals(todayKey, _currentDayKey, StringComparison.Ordinal))
            {
                _currentDayKey = todayKey;
                _expectedCode = !string.IsNullOrWhiteSpace(_uiPrefs.StartLabelCode) ? _uiPrefs.StartLabelCode : "A001";
                _pendingDebts.Clear();
                _dailyDebtCount = 0;
                LoadHistoryFromC();
            }

            string trimmedCode = code?.Trim() ?? string.Empty;
            DateTime now = DateTime.Now;
            string scanTime = now.ToString("dd/MM/yyyy HH:mm:ss");

            if (BarcodeHelper.IsInvalidLabel(trimmedCode))
            {
                _timeoutTimer.Stop();
                string displayCode = string.IsNullOrEmpty(trimmedCode) ? "(RỖNG / MỜ)" : trimmedCode;
                AddRow(now, displayCode, "Tem Mờ / Lỗi");
                AppendHistoryC(displayCode, "loi_tem", scanTime, addToTodayGrid: false);
                StopWithError($"DỪNG — Tem mờ / sai cấu trúc / mã lỗi: {displayCode}");
                return;
            }

            string codeKey = BarcodeHelper.ExtractCodeKey(trimmedCode);
            var (rawTimeKey, normTimeKey) = BarcodeHelper.ExtractTimeKeys(trimmedCode);

            // 4. KIỂM TRA QUÉT TRẢ NỢ (SỬA TRỰC TIẾP TẠI DÒNG NỢ ĐÓ)
            if (!string.IsNullOrEmpty(codeKey) && _pendingDebts.TryGetValue(codeKey, out ScannedRow debtRow))
            {
                debtRow.ThoiGian = scanTime;
                debtRow.MaDon = codeKey;
                debtRow.MaTem = trimmedCode;
                debtRow.TrangThai = "Đã trả nợ";

                var todayDebtItem = _todayHistory.LastOrDefault(x =>
                    string.Equals(x.DateKey, _currentDayKey, StringComparison.Ordinal) &&
                    string.Equals(BarcodeHelper.ExtractCodeKey(x.Code), codeKey, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(x.Status, "no_tem", StringComparison.OrdinalIgnoreCase));
                if (todayDebtItem != null)
                {
                    todayDebtItem.Code = trimmedCode;
                    todayDebtItem.Status = "TraNo_OK";
                    todayDebtItem.ScanTime = scanTime;
                }

                RewriteTodayBlock();

                _pendingDebts.Remove(codeKey);
                dgvScanned.Refresh();
                _scannedByCode[codeKey] = new ScanRecord
                {
                    FullCode = trimmedCode,
                    RawTimeKey = rawTimeKey,
                    NormTimeKey = normTimeKey,
                    FirstSeenAt = now
                };
                SetRunningStatus($"ĐÃ TRẢ NỢ TEM {codeKey}! (Còn nợ: {_pendingDebts.Count} tem) — Chờ mã: {_expectedCode}");
                ResetTimer();
                return;
            }

            if (!string.IsNullOrEmpty(codeKey) && _scannedByCode.TryGetValue(codeKey, out ScanRecord prevRecord))
            {
                bool isFullMatch = string.Equals(prevRecord.FullCode, trimmedCode, StringComparison.OrdinalIgnoreCase);
                bool isSameRawTime = !string.IsNullOrEmpty(rawTimeKey) && string.Equals(prevRecord.RawTimeKey, rawTimeKey, StringComparison.OrdinalIgnoreCase);
                bool isSameNormTime = !string.IsNullOrEmpty(normTimeKey) && string.Equals(prevRecord.NormTimeKey, normTimeKey, StringComparison.OrdinalIgnoreCase);
                if (isFullMatch || isSameRawTime || isSameNormTime)
                {
                    int repeatCount = _duplicateCountByCode.TryGetValue(codeKey, out int c) ? c + 1 : 1;
                    _duplicateCountByCode[codeKey] = repeatCount;
                    if (repeatCount > MaxDuplicateSkipCount)
                    {
                        _timeoutTimer.Stop();
                        StopWithError($"DỪNG — Mã {codeKey} quét lặp quá {MaxDuplicateSkipCount} lần (lần thứ {repeatCount})");
                        return;
                    }
                    SetDuplicateStatus($"Quét lại lần {repeatCount}/{MaxDuplicateSkipCount} ({codeKey}) — bỏ qua không dừng");
                    ResetTimer();
                    return;
                }
                _timeoutTimer.Stop();
                AddRow(now, trimmedCode, "Trùng Mã Trước");
                AppendHistoryC(trimmedCode, "Trùng Mã Trước", scanTime, addToTodayGrid: false);
                StopWithError($"DỪNG — Trùng mã {codeKey} khác thời gian ({prevRecord.NormTimeKey} vs {normTimeKey})");
                return;
            }

            // 6. KIỂM TRA THỨ TỰ TUẦN TỰ & NỢ TEM
            int distance = BarcodeHelper.GetSequenceDistance(_expectedCode, codeKey);
            if (distance < 0)
            {
                _timeoutTimer.Stop();
                AddRow(now, trimmedCode, "Sai Thứ Tự");
                StopWithError($"DỪNG — Sai thứ tự tem! Quét {codeKey} trong khi đang chờ {_expectedCode}");
                return;
            }

            if (distance > 0)
            {
                int newDebtCount = distance;
                if (_pendingDebts.Count + newDebtCount > MaxCurrentDebtCount)
                {
                    _timeoutTimer.Stop();
                    AddRow(now, trimmedCode, $"Vượt Nợ ({_pendingDebts.Count + newDebtCount}/{MaxCurrentDebtCount})");

                    // 👉 TIẾN MÃ CHỜ LÊN TIẾP THEO để tránh bị kẹt mã chờ gây ra chuỗi nợ ảo cho các tem sau
                    _expectedCode = BarcodeHelper.GetNextSequenceCode(codeKey);

                    StopWithError($"DỪNG — Nợ quá {MaxCurrentDebtCount} tem! (Đang nợ {_pendingDebts.Count}, nhảy cóc thêm {newDebtCount} tem)");
                    return;
                }

                if (_dailyDebtCount + newDebtCount > MaxDailyTotalDebtCount)
                {
                    _timeoutTimer.Stop();
                    AddRow(now, trimmedCode, $"Vượt Nợ Ngày (>{MaxDailyTotalDebtCount})");

                    // 👉 TIẾN MÃ CHỜ LÊN TIẾP THEO
                    _expectedCode = BarcodeHelper.GetNextSequenceCode(codeKey);

                    StopWithError($"DỪNG — Tổng số tem nợ trong ngày vượt quá {MaxDailyTotalDebtCount} tem!");
                    return;
                }
                string skipCode = _expectedCode;
                for (int i = 0; i < distance; i++)
                {
                    _stt++;
                    var debtRowItem = new ScannedRow
                    {
                        STT = _stt,
                        MaDon = skipCode,
                        ThoiGian = scanTime,
                        MaTem = skipCode,
                        TrangThai = "Nợ tem"
                    };
                    _rows.Add(debtRowItem);
                    _pendingDebts[skipCode] = debtRowItem;
                    _dailyDebtCount++;
                    AppendHistoryC(skipCode, "no_tem", scanTime, addToTodayGrid: false);
                    skipCode = BarcodeHelper.GetNextSequenceCode(skipCode);
                }
            }

            _stt++;
            _rows.Add(new ScannedRow
            {
                STT = _stt,
                MaDon = codeKey,
                ThoiGian = scanTime,
                MaTem = trimmedCode,
                TrangThai = "OK"
            });
            _scannedByCode[codeKey] = new ScanRecord
            {
                FullCode = trimmedCode,
                RawTimeKey = rawTimeKey,
                NormTimeKey = normTimeKey,
                FirstSeenAt = now
            };
            _duplicateCountByCode[codeKey] = 0;
            AppendHistoryC(trimmedCode, "ok", scanTime, addToTodayGrid: false);
            _expectedCode = BarcodeHelper.GetNextSequenceCode(codeKey);
            if (dgvScanned.Rows.Count > 0)
                dgvScanned.FirstDisplayedScrollingRowIndex = dgvScanned.Rows.Count - 1;
            SetRunningStatus($"Đã quét #{_stt}: {codeKey} (OK) | Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount} (Tổng nợ ngày: {_dailyDebtCount}/{MaxDailyTotalDebtCount})");
            ResetTimer();
        }
        /// <summary>
        /// Cập nhật trực tiếp các dòng của ngày hôm nay vào file năm (Chỉ ghi đè phần đuôi hôm nay, tốn 1-2ms)
        /// </summary>
        private void RewriteTodayBlock()
        {
            try
            {
                string mainFile = CurrentHistoryFileC;
                string backupFile = CurrentHiddenBackupFile;

                // Mã hóa lại riêng danh sách các dòng của ca ngày hôm nay
                var encryptedTodayLines = _todayHistory.Select(x =>
                {
                    string raw = $"{x.DateKey}|{x.Code}|{x.Status}|{x.ScanTime ?? string.Empty}";
                    string sign = HistorySecurity.Sign(raw);
                    return HistorySecurity.EncryptLine($"{raw}|{sign}");
                }).ToList();

                lock (_fileWriteLock)
                {
                    // 1. Cập nhật vào file chính C:\WFAAutoScanData\history_YYYY.txt
                    if (_historyFileLock != null && _historyFileLock.CanWrite)
                    {
                        // Tua thẳng tới vị trí byte bắt đầu của ngày hôm nay và cắt bỏ phần đuôi cũ
                        _historyFileLock.Seek(_todayByteOffset, SeekOrigin.Begin);
                        _historyFileLock.SetLength(_todayByteOffset);

                        using (var writer = new StreamWriter(_historyFileLock, Encoding.UTF8, 1024, leaveOpen: true))
                        {
                            foreach (var line in encryptedTodayLines)
                                writer.WriteLine(line);
                        }
                        _historyFileLock.Flush();
                    }

                    // 2. Đồng bộ sang file backup ngầm trong ProgramData
                    try
                    {
                        if (File.Exists(backupFile))
                        {
                            File.SetAttributes(backupFile, FileAttributes.Normal);
                            using (var fsBackup = new FileStream(backupFile, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.ReadWrite))
                            {
                                fsBackup.Seek(_todayByteOffset, SeekOrigin.Begin);
                                fsBackup.SetLength(_todayByteOffset);

                                using (var writer = new StreamWriter(fsBackup, Encoding.UTF8, 1024, leaveOpen: true))
                                {
                                    foreach (var line in encryptedTodayLines)
                                        writer.WriteLine(line);
                                }
                                fsBackup.Flush();
                            }
                            File.SetAttributes(backupFile, FileAttributes.Hidden | FileAttributes.System);
                        }
                    }
                    catch { }
                }

                ProtectHistoryAttributes();
            }
            catch { }
        }

        private void StopScanning(string promptMessage = null)
        {
            _timeoutTimer.Stop();
            StopErrorVisualAndSoundAlert();
            _comScanner.Stop();
            _isStarted = false;
            _isStoppedByError = false;
            _buffer.Clear();
            if (cboComPort != null) cboComPort.Enabled = true;
            if (btnRefreshCom != null) btnRefreshCom.Enabled = true;
            if (btnResume != null) btnResume.Enabled = true;
            ApplyStartButtonState();
            string statusText = promptMessage ?? "ĐÃ DỪNG — Bấm 'Tiếp tục' để tiếp tục quét tem...";
            SetWaitingStartStatus(statusText);
            if (txtManualTest != null) txtManualTest.Focus();
        }

        private void ResumeAfterError()
        {
            StopErrorVisualAndSoundAlert();
            _isStoppedByError = false;
            _isStarted = true;
            _buffer.Clear();
            btnResume.Enabled = false;
            string comPort = GetSelectedComPort();
            bool comOpened = false;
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
            ApplyStartButtonState();
            ResetTimer();
            txtManualTest.Clear();
            txtManualTest.Focus();
            string targetPrinter = _zebraPrinterName;
            if (!HasPhysicalPrinter(targetPrinter))
            {
                SetRunningStatus(comOpened
                    ? $"ĐÃ TIẾP TỤC ({comPort}) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}"
                    : $"ĐÃ TIẾP TỤC (chưa mở COM) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}");
                return;
            }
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
                            ? $"ĐÃ TIẾP TỤC ({comPort}) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}"
                            : $"ĐÃ TIẾP TỤC ({comPort}) — Không mở được Spooler [{targetPrinter}].");
                    }));
                });
        }
        #endregion

        #region 7. Cấu Hình Bảng Lưới & Thao Tác Dữ Liệu
        private void AddRow(DateTime now, string code, string status)
        {
            _stt++;
            string maDon = BarcodeHelper.ExtractCodeKey(code);
            if (string.IsNullOrEmpty(maDon)) maDon = code;
            _rows.Add(new ScannedRow
            {
                STT = _stt,
                MaDon = maDon,
                ThoiGian = now.ToString("dd/MM/yyyy HH:mm:ss"),
                MaTem = code,
                TrangThai = status
            });
            if (dgvScanned.Rows.Count > 0)
                dgvScanned.FirstDisplayedScrollingRowIndex = dgvScanned.Rows.Count - 1;
        }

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
            _pendingDebts.Clear();
            _dailyDebtCount = 0;
            _stt = 0;
            _expectedCode = !string.IsNullOrWhiteSpace(_uiPrefs.StartLabelCode) ? _uiPrefs.StartLabelCode : "A001";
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
                StartScanning();
            }
            if (txtManualTest != null) txtManualTest.Focus();
        }

        /// <summary>
        /// Nạp lịch sử quét từ file năm và xác định chính xác byte offset đầu ngày hôm nay để Update siêu tốc
        /// </summary>
        private void LoadHistoryFromC()
        {
            _allHistory.Clear();
            _todayHistory.Clear();
            _rows.Clear();
            _scannedByCode.Clear();
            _duplicateCountByCode.Clear();
            _pendingDebts.Clear();
            _dailyDebtCount = 0;
            _stt = 0;
            _currentDayKey = DateTime.Today.ToString("yyyyMMdd");
            _todayByteOffset = 0;

            _historyFileLock?.Dispose();
            _historyFileLock = null;

            string mainFile = CurrentHistoryFileC;
            MigrateLegacyHistoryFileIfNeeded();

            if (!File.Exists(mainFile))
            {
                LockHistoryFileFromDeletion();
                return;
            }

            bool hasTamperedData = false;

            // Hàm cục bộ giải mã và bóc tách từng dòng dữ liệu
            void ParseAndAddLine(string rawLine, long lineStart)
            {
                if (string.IsNullOrWhiteSpace(rawLine)) return;
                string decrypted = HistorySecurity.DecryptLine(rawLine);
                if (decrypted == null)
                {
                    hasTamperedData = true; // Đánh dấu dữ liệu không khớp mã khóa mới
                    return;
                }
                var parts = decrypted.Split('|');
                if (parts.Length < 3) return;
                string dateKey = parts[0]?.Trim();
                string code = parts[1]?.Trim();
                string status = parts[2]?.Trim();
                string scanTime = parts.Length >= 4 ? parts[3]?.Trim() : BarcodeHelper.FormatDateKeyForExcel(dateKey);

                // Kiểm thử chữ ký bảo mật HMAC-SHA256
                if (parts.Length >= 5)
                {
                    string rawContent = $"{dateKey}|{code}|{status}|{(parts.Length >= 4 ? parts[3]?.Trim() : string.Empty)}";
                    string sign = parts[4]?.Trim();
                    if (!HistorySecurity.Verify(rawContent, sign))
                    {
                        hasTamperedData = true;
                        return;
                    }
                }
                var histItem = new HistoryItem
                {
                    DateKey = dateKey,
                    Code = code,
                    Status = status,
                    ScanTime = scanTime
                };
                _allHistory.Add(histItem);

                // Nếu là dòng của ngày hôm nay
                if (string.Equals(dateKey, _currentDayKey, StringComparison.Ordinal))
                {
                    // Ghi nhận chính xác vị trí byte đầu tiên của ngày hôm nay trong file
                    if (_todayHistory.Count == 0)
                    {
                        _todayByteOffset = lineStart;
                    }
                    _todayHistory.Add(histItem);
                }
            }

            try
            {
                // Đọc qua BufferedStream từng byte để đo chính xác vị trí byte (tránh lệch buffer)
                using (var fs = new FileStream(mainFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var bs = new BufferedStream(fs, 64 * 1024))
                {
                    var rawBytes = new List<byte>(256);
                    long currentOffset = 0;
                    long lineStart = 0;
                    int b;
                    while ((b = bs.ReadByte()) != -1)
                    {
                        currentOffset++;
                        if (b == '\n')
                        {
                            string rawLine = Encoding.UTF8.GetString(rawBytes.ToArray()).TrimEnd('\r');
                            rawBytes.Clear();
                            ParseAndAddLine(rawLine, lineStart);
                            lineStart = currentOffset; // Dòng kế tiếp bắt đầu ngay sau ký tự '\n'
                        }
                        else
                        {
                            rawBytes.Add((byte)b);
                        }
                    }
                    if (rawBytes.Count > 0)
                    {
                        string rawLine = Encoding.UTF8.GetString(rawBytes.ToArray()).TrimEnd('\r');
                        ParseAndAddLine(rawLine, lineStart);
                    }
                    // Nếu hôm nay chưa có dòng nào (đầu ngày), vị trí bắt đầu của hôm nay chính là cuối file hiện tại
                    if (_todayHistory.Count == 0)
                    {
                        _todayByteOffset = fs.Length;
                    }
                }
            }
            catch { }

            LockHistoryFileFromDeletion();

            // 👉 SỬA LỖI TREO MÁY: Nếu phát hiện dữ liệu lỗi và CHƯA từng khôi phục trong phiên này thì mới tiến hành khôi phục từ backup
            if (hasTamperedData && File.Exists(CurrentHiddenBackupFile) && !_isRestoring)
            {
                _isRestoring = true; // Kích hoạt cờ đang khôi phục để chặn đệ quy vô hạn
                EnsureHistoryIntegrity(forceRestoreFromBackup: true);
                _isRestoring = false; // Reset lại cờ sau khi hoàn tất
                return;
            }

            // Nạp dữ liệu hôm nay lên bảng lưới DataGridView
            foreach (var item in _todayHistory)
            {
                _stt++;
                string codeKey = BarcodeHelper.ExtractCodeKey(item.Code);
                if (string.IsNullOrEmpty(codeKey)) codeKey = item.Code;
                string displayStatus = item.Status;
                if (string.Equals(item.Status, "no_tem", StringComparison.OrdinalIgnoreCase)) displayStatus = "Nợ tem";
                else if (string.Equals(item.Status, "TraNo_OK", StringComparison.OrdinalIgnoreCase)) displayStatus = "Đã trả nợ";
                else if (string.Equals(item.Status, "ok", StringComparison.OrdinalIgnoreCase)) displayStatus = "OK";

                var rowItem = new ScannedRow
                {
                    STT = _rows.Count + 1,
                    MaDon = codeKey,
                    ThoiGian = item.ScanTime,
                    MaTem = item.Code,
                    TrangThai = displayStatus
                };
                _rows.Add(rowItem);

                // 👉 CHỈ GHI NHẬN NỢ CHO NGÀY HÔM NAY VÀ PHẢI CÙNG NHÓM CHỮ CÁI ĐƠN HIỆN TẠI
                string key = BarcodeHelper.ExtractCodeKey(item.Code);
                if (!string.IsNullOrEmpty(key))
                {
                    if (string.Equals(item.Status, "no_tem", StringComparison.OrdinalIgnoreCase))
                    {
                        // Kiểm tra xem chữ cái đầu của tem nợ có trùng với chữ cái đầu của đơn hiện hành không
                        string debtLetter = key.Substring(0, 1).ToUpperInvariant();
                        string currentLetter = string.IsNullOrEmpty(_expectedCode) ? "" : _expectedCode.Substring(0, 1).ToUpperInvariant();

                        if (string.Equals(debtLetter, currentLetter, StringComparison.Ordinal))
                        {
                            _pendingDebts[key] = rowItem;
                            _dailyDebtCount++;
                        }
                    }
                    else if (string.Equals(item.Status, "ok", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(item.Status, "TraNo_OK", StringComparison.OrdinalIgnoreCase))
                    {
                        var (rawTime, normTime) = BarcodeHelper.ExtractTimeKeys(item.Code);
                        _scannedByCode[key] = new ScanRecord
                        {
                            FullCode = item.Code,
                            RawTimeKey = rawTime,
                            NormTimeKey = normTime,
                            FirstSeenAt = DateTime.Today
                        };
                    }
                }

            }

            if (_rows.Count > 0)
            {
                var lastRow = _rows.Last();
                string lastCodeKey = lastRow.MaDon;
                if (BarcodeHelper.CodeToSequenceIndex(lastCodeKey) >= 0)
                {
                    _expectedCode = BarcodeHelper.GetNextSequenceCode(lastCodeKey);
                }
            }
        }


        private void AppendHistoryC(string code, string status, string scanTime = null, bool addToTodayGrid = false)
        {
            try
            {
                Directory.CreateDirectory(HistoryFolderC);
                Directory.CreateDirectory(HiddenBackupFolder);
                string dayKey = DateTime.Today.ToString("yyyyMMdd");
                string safeCode = (code ?? "").Replace("\r", "").Replace("\n", "").Replace("|", "/");
                string safeStatus = (status ?? "").Replace("\r", "").Replace("\n", "").Replace("|", "/");
                string timeStr = !string.IsNullOrEmpty(scanTime) ? scanTime : DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                string rawData = $"{dayKey}|{safeCode}|{safeStatus}|{timeStr}";
                string sign = HistorySecurity.Sign(rawData);
                string lineWithSign = $"{rawData}|{sign}";
                string encryptedLine = HistorySecurity.EncryptLine(lineWithSign) + Environment.NewLine;
                string mainFile = CurrentHistoryFileC;
                string backupFile = CurrentHiddenBackupFile;

                lock (_fileWriteLock)
                {
                    if (_historyFileLock != null && _historyFileLock.CanWrite)
                    {
                        byte[] bytes = Encoding.UTF8.GetBytes(encryptedLine);
                        _historyFileLock.Seek(0, SeekOrigin.End);
                        _historyFileLock.Write(bytes, 0, bytes.Length);
                        _historyFileLock.Flush();
                    }
                    else
                    {
                        File.AppendAllText(mainFile, encryptedLine, Encoding.UTF8);
                    }
                    try { File.AppendAllText(backupFile, encryptedLine, Encoding.UTF8); } catch { }
                }

                var newItem = new HistoryItem
                {
                    DateKey = dayKey,
                    Code = safeCode,
                    Status = safeStatus,
                    ScanTime = timeStr
                };
                _allHistory.Add(newItem);
                if (dayKey == _currentDayKey)
                {
                    _todayHistory.Add(newItem);
                }

                if (addToTodayGrid && dayKey == _currentDayKey)
                {
                    _stt++;
                    string maDon = BarcodeHelper.ExtractCodeKey(safeCode);
                    if (string.IsNullOrEmpty(maDon)) maDon = safeCode;
                    _rows.Add(new ScannedRow
                    {
                        STT = _stt,
                        MaDon = maDon,
                        ThoiGian = timeStr,
                        MaTem = safeCode,
                        TrangThai = safeStatus
                    });
                }
                ProtectHistoryAttributes();
            }
            catch { }
        }

        private void SaveAllHistoryToDisk()
        {
            try
            {
                Directory.CreateDirectory(HistoryFolderC);
                Directory.CreateDirectory(HiddenBackupFolder);
                string mainFile = CurrentHistoryFileC;
                string backupFile = CurrentHiddenBackupFile;

                var encryptedLines = _allHistory.Select(x =>
                {
                    string raw = $"{x.DateKey}|{x.Code}|{x.Status}|{x.ScanTime ?? string.Empty}";
                    string sign = HistorySecurity.Sign(raw);
                    return HistorySecurity.EncryptLine($"{raw}|{sign}");
                }).ToList();

                lock (_fileWriteLock)
                {
                    if (File.Exists(mainFile)) File.SetAttributes(mainFile, FileAttributes.Normal);
                    if (File.Exists(backupFile)) File.SetAttributes(backupFile, FileAttributes.Normal);
                    if (_historyFileLock != null && _historyFileLock.CanWrite)
                    {
                        _historyFileLock.SetLength(0);
                        _historyFileLock.Seek(0, SeekOrigin.Begin);
                        using (var writer = new StreamWriter(_historyFileLock, Encoding.UTF8, 1024, leaveOpen: true))
                        {
                            foreach (var line in encryptedLines)
                                writer.WriteLine(line);
                        }
                        _historyFileLock.Flush();
                    }
                    else
                    {
                        File.WriteAllLines(mainFile, encryptedLines, Encoding.UTF8);
                    }
                    try { File.WriteAllLines(backupFile, encryptedLines, Encoding.UTF8); } catch { }
                }
                ProtectHistoryAttributes();
            }
            catch { }
        }
        #endregion

        #region 9. Xuất Báo Cáo Excel
        private async void ExportPendingDebtExcel()
        {
            if (!ConfirmActionPassword("Xuất tem nợ hôm nay"))
            {
                txtManualTest?.Focus();
                return;
            }
            if (_pendingDebts.Count == 0)
            {
                MessageBox.Show(this, "Hôm nay không có tem nào đang nợ!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
                return;
            }
            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"DanhSachTemNo_HomNay_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK)
                {
                    txtManualTest?.Focus();
                    return;
                }
                string savePath = sfd.FileName;
                var debtList = _pendingDebts.ToList();

                await RunWithButtonLoadingAsync(btnExportDebt, "Đang xuất nợ", () =>
                {
                    using (var wb = new XLWorkbook())
                    {
                        var ws = wb.Worksheets.Add("TemDangNo");
                        ws.Cell(1, 1).Value = "STT";
                        ws.Cell(1, 2).Value = "Mã tem nợ";
                        ws.Cell(1, 3).Value = "Thời gian quét thiếu";
                        ws.Cell(1, 4).Value = "Trạng thái";

                        var header = ws.Range(1, 1, 1, 4);
                        header.Style.Font.Bold = true;
                        header.Style.Font.FontName = "Segoe UI";
                        header.Style.Font.FontSize = 11;
                        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#C0392B");
                        header.Style.Font.FontColor = XLColor.White;
                        header.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        header.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        ws.Row(1).Height = 24;

                        int r = 2;
                        int stt = 1;
                        foreach (var kvp in debtList)
                        {
                            ws.Cell(r, 1).Value = stt++;
                            ws.Cell(r, 2).Value = kvp.Key;
                            ws.Cell(r, 3).Value = !string.IsNullOrWhiteSpace(kvp.Value.ThoiGian)
                                ? kvp.Value.ThoiGian
                                : DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                            ws.Cell(r, 4).Value = "Đang nợ";
                            ws.Cell(r, 4).Style.Font.Bold = true;
                            ws.Cell(r, 4).Style.Font.FontColor = XLColor.FromHtml("#C0392B");
                            ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            if (r % 2 == 1)
                                ws.Range(r, 1, r, 4).Style.Fill.BackgroundColor = XLColor.FromHtml("#FDEDEC");
                            ws.Row(r).Height = 20;
                            r++;
                        }
                        int lastRow = Math.Max(1, r - 1);
                        var table = ws.Range(1, 1, lastRow, 4);
                        table.Style.Font.FontName = "Segoe UI";
                        table.Style.Font.FontSize = 10;
                        table.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        table.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.OutsideBorderColor = XLColor.FromHtml("#BFBFBF");
                        table.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");
                        ws.SheetView.FreezeRows(1);
                        ws.Range(1, 1, lastRow, 4).SetAutoFilter();
                        ws.Columns(1, 4).AdjustToContents();
                        foreach (var col in ws.Columns(1, 4))
                            col.Width += 4;
                        wb.SaveAs(savePath);
                    }
                });
                MessageBox.Show(this, $"Đã xuất danh sách {_pendingDebts.Count} tem nợ hôm nay thành công!", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
            }
        }

        private async void ExportDebtByDateRangeExcel()
        {
            DateTime fromDate = dtpFromDate != null ? dtpFromDate.Value.Date : DateTime.Today;
            DateTime toDate = dtpToDate != null ? dtpToDate.Value.Date : DateTime.Today;
            DateTime today = DateTime.Today;
            if (toDate > today)
            {
                MessageBox.Show(this, $"Ngày kết thúc lọc nợ không được lớn hơn ngày hiện tại ({today:dd/MM/yyyy}).", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dtpToDate?.Focus();
                return;
            }
            if (fromDate > toDate)
            {
                MessageBox.Show(this, "Ngày bắt đầu không được lớn hơn ngày kết thúc.", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dtpFromDate?.Focus();
                return;
            }
            string fromKey = fromDate.ToString("yyyyMMdd");
            string toKey = toDate.ToString("yyyyMMdd");
            string fromDisplay = fromDate.ToString("dd/MM/yyyy");
            string toDisplay = toDate.ToString("dd/MM/yyyy");
            if (!ConfirmActionPassword($"Xuất tem nợ từ {fromDisplay} đến {toDisplay}"))
            {
                txtManualTest?.Focus();
                return;
            }

            var filteredDebts = LoadHistoryForDateRange(fromDate, toDate)
                .Where(x => string.Equals(x.Status, "no_tem", StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (filteredDebts.Count == 0)
            {
                MessageBox.Show(this, $"Không có tem nợ chưa trả nào từ {fromDisplay} đến {toDisplay}.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
                return;
            }

            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"DanhSachTemNo_{fromKey}_{toKey}_{DateTime.Now:HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK)
                {
                    txtManualTest?.Focus();
                    return;
                }
                string savePath = sfd.FileName;

                await RunWithButtonLoadingAsync(btnExportDebtByDate, "Đang lọc nợ", () =>
                {
                    using (var wb = new XLWorkbook())
                    {
                        var ws = wb.Worksheets.Add("TemDangNo");
                        ws.Cell(1, 1).Value = "STT";
                        ws.Cell(1, 2).Value = "Mã tem nợ";
                        ws.Cell(1, 3).Value = "Thời gian quét thiếu";
                        ws.Cell(1, 4).Value = "Trạng thái";

                        var header = ws.Range(1, 1, 1, 4);
                        header.Style.Font.Bold = true;
                        header.Style.Font.FontName = "Segoe UI";
                        header.Style.Font.FontSize = 11;
                        header.Style.Fill.BackgroundColor = XLColor.FromHtml("#C0392B");
                        header.Style.Font.FontColor = XLColor.White;
                        header.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        header.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        ws.Row(1).Height = 24;

                        int r = 2;
                        int stt = 1;
                        foreach (var item in filteredDebts)
                        {
                            string scanTime = !string.IsNullOrWhiteSpace(item.ScanTime)
                                ? item.ScanTime
                                : BarcodeHelper.FormatDateKeyForExcel(item.DateKey);

                            ws.Cell(r, 1).Value = stt++;
                            ws.Cell(r, 2).Value = item.Code;
                            ws.Cell(r, 3).Value = scanTime;
                            ws.Cell(r, 4).Value = "Đang nợ";
                            ws.Cell(r, 4).Style.Font.Bold = true;
                            ws.Cell(r, 4).Style.Font.FontColor = XLColor.FromHtml("#C0392B");
                            ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            ws.Cell(r, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                            if (r % 2 == 1)
                                ws.Range(r, 1, r, 4).Style.Fill.BackgroundColor = XLColor.FromHtml("#FDEDEC");
                            ws.Row(r).Height = 20;
                            r++;
                        }
                        int lastRow = Math.Max(1, r - 1);
                        var table = ws.Range(1, 1, lastRow, 4);
                        table.Style.Font.FontName = "Segoe UI";
                        table.Style.Font.FontSize = 10;
                        table.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        table.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.OutsideBorderColor = XLColor.FromHtml("#BFBFBF");
                        table.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");
                        ws.SheetView.FreezeRows(1);
                        ws.Range(1, 1, lastRow, 4).SetAutoFilter();
                        ws.Columns(1, 4).AdjustToContents();
                        foreach (var col in ws.Columns(1, 4))
                            col.Width += 4;
                        wb.SaveAs(savePath);
                    }
                });
                MessageBox.Show(this, $"Đã lọc và xuất thành công {filteredDebts.Count} tem nợ ra Excel!", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
            }
        }

        private async void ExportExcel()
        {
            if (!ConfirmActionPassword("Xuất Excel"))
            {
                txtManualTest.Focus();
                return;
            }
            string todayKey = DateTime.Today.ToString("yyyyMMdd");
            string todayDisplay = DateTime.Today.ToString("dd/MM/yyyy");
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
                string savePath = sfd.FileName;
                var rowsSnapshot = useRowsFallback ? _rows.ToList() : null;
                var todaySnapshot = !useRowsFallback ? todayItems.ToList() : null;

                await RunWithButtonLoadingAsync(btnExportExcel, "Đang xuất Excel", () =>
                {
                    using (var wb = new XLWorkbook())
                    {
                        var ws = wb.Worksheets.Add("DanhSachMa");
                        var headers = new List<string> { "Thời gian quét", "STT", "Mã đơn", "Mã tem", "Trạng thái" };
                        int lastCol = headers.Count;
                        int colThoiGian = 1;
                        int colStt = 2;
                        int colMaDon = 3;
                        int colMaTem = 4;
                        int colTrangThai = 5;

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

                        for (int i = 0; i < totalCount; i++)
                        {
                            int r = i + 2;
                            string code;
                            string maDon;
                            string status;
                            string scanTime = string.Empty;
                            int sttValue = i + 1;

                            if (useRowsFallback)
                            {
                                var row = rowsSnapshot[i];
                                sttValue = row.STT > 0 ? row.STT : i + 1;
                                maDon = row.MaDon;
                                scanTime = !string.IsNullOrWhiteSpace(row.ThoiGian) ? row.ThoiGian : todayDisplay;
                                code = row.MaTem;
                                status = row.TrangThai;
                            }
                            else
                            {
                                var item = todaySnapshot[i];
                                maDon = BarcodeHelper.ExtractCodeKey(item.Code);
                                if (string.IsNullOrEmpty(maDon)) maDon = item.Code;
                                code = item.Code;
                                status = item.Status;
                                scanTime = !string.IsNullOrWhiteSpace(item.ScanTime) ? item.ScanTime : todayDisplay;

                                if (string.Equals(status, "no_tem", StringComparison.OrdinalIgnoreCase)) status = "Nợ tem";
                                else if (string.Equals(status, "TraNo_OK", StringComparison.OrdinalIgnoreCase)) status = "Đã trả nợ";
                                else if (string.Equals(status, "ok", StringComparison.OrdinalIgnoreCase)) status = "OK";
                            }

                            ws.Cell(r, colThoiGian).Value = scanTime;
                            ws.Cell(r, colStt).Value = sttValue;
                            ws.Cell(r, colMaDon).Value = maDon;
                            ws.Cell(r, colMaTem).Value = code;
                            ws.Cell(r, colTrangThai).Value = status;
                            ws.Row(r).Height = 20;

                            if (i % 2 == 1)
                                ws.Range(r, 1, r, lastCol).Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F6FA");

                            bool isOk = string.Equals(status?.Trim(), "OK", StringComparison.OrdinalIgnoreCase) ||
                                        string.Equals(status?.Trim(), "Đã trả nợ", StringComparison.OrdinalIgnoreCase);
                            var statusCell = ws.Cell(r, colTrangThai);
                            statusCell.Style.Font.Bold = true;
                            statusCell.Style.Font.FontColor = XLColor.FromHtml(isOk ? "#1E7E34" : "#C0392B");
                        }

                        ws.Range(2, colThoiGian, lastRow, colThoiGian).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Range(2, colStt, lastRow, colStt).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Range(2, colMaDon, lastRow, colMaDon).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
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
                        wb.SaveAs(savePath);
                    }
                });
                MessageBox.Show(this, $"Xuất Excel ngày {todayDisplay} thành công!", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest.Focus();
            }
        }

        private async void ExportAllHistoryExcel()
        {
            DateTime fromDate = dtpFromDate != null ? dtpFromDate.Value.Date : DateTime.Today;
            DateTime toDate = dtpToDate != null ? dtpToDate.Value.Date : DateTime.Today;
            DateTime today = DateTime.Today;
            if (toDate > today)
            {
                MessageBox.Show(this, $"Ngày kết thúc không được lớn hơn ngày hiện tại ({today:dd/MM/yyyy}).", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dtpToDate?.Focus();
                return;
            }
            if (fromDate > toDate)
            {
                MessageBox.Show(this, "Ngày bắt đầu (Từ ngày) không được lớn hơn ngày kết thúc (Đến ngày).", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                dtpFromDate?.Focus();
                return;
            }
            string fromDisplay = fromDate.ToString("dd/MM/yyyy");
            string toDisplay = toDate.ToString("dd/MM/yyyy");

            if (!ConfirmActionPassword($"Xuất lịch sử từ {fromDisplay} đến {toDisplay}"))
            {
                txtManualTest?.Focus();
                return;
            }

            var filteredHistory = LoadHistoryForDateRange(fromDate, toDate);

            if (filteredHistory.Count == 0)
            {
                MessageBox.Show(this, $"Không tìm thấy dữ liệu quét trong khoảng từ {fromDisplay} đến {toDisplay}.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
                return;
            }

            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = $"LichSuQuet_{fromDate:yyyyMMdd}_{toDate:yyyyMMdd}_{DateTime.Now:HHmmss}.xlsx"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK)
                {
                    txtManualTest?.Focus();
                    return;
                }
                string savePath = sfd.FileName;

                await RunWithButtonLoadingAsync(btnExportExcelHistory, "Đang xuất lịch sử", () =>
                {
                    using (var wb = new XLWorkbook())
                    {
                        var ws = wb.Worksheets.Add("History");
                        ws.Cell(1, 1).Value = "Thời gian quét";
                        ws.Cell(1, 2).Value = "Mã đơn";
                        ws.Cell(1, 3).Value = "Mã tem";
                        ws.Cell(1, 4).Value = "Trạng thái";

                        var headerRange = ws.Range(1, 1, 1, 4);
                        headerRange.Style.Font.Bold = true;
                        headerRange.Style.Font.FontName = "Segoe UI";
                        headerRange.Style.Font.FontSize = 11;
                        headerRange.Style.Font.FontColor = XLColor.White;
                        headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
                        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                        ws.Row(1).Height = 24;

                        int rowIdx = 2;
                        foreach (var item in filteredHistory)
                        {
                            string maDon = BarcodeHelper.ExtractCodeKey(item.Code);
                            if (string.IsNullOrEmpty(maDon)) maDon = item.Code;
                            string statusText = item.Status;
                            if (string.Equals(statusText, "no_tem", StringComparison.OrdinalIgnoreCase)) statusText = "Nợ tem";
                            else if (string.Equals(statusText, "TraNo_OK", StringComparison.OrdinalIgnoreCase)) statusText = "Đã trả nợ";
                            else if (string.Equals(statusText, "ok", StringComparison.OrdinalIgnoreCase)) statusText = "OK";

                            string scanTime = !string.IsNullOrWhiteSpace(item.ScanTime)
                                ? item.ScanTime
                                : BarcodeHelper.FormatDateKeyForExcel(item.DateKey);

                            ws.Cell(rowIdx, 1).Value = scanTime;
                            ws.Cell(rowIdx, 2).Value = maDon;
                            ws.Cell(rowIdx, 3).Value = item.Code;
                            ws.Cell(rowIdx, 4).Value = statusText;

                            bool isOk = string.Equals(item.Status?.Trim(), "ok", StringComparison.OrdinalIgnoreCase) ||
                                        string.Equals(item.Status?.Trim(), "TraNo_OK", StringComparison.OrdinalIgnoreCase);
                            var statusCell = ws.Cell(rowIdx, 4);
                            statusCell.Style.Font.Bold = true;
                            statusCell.Style.Font.FontColor = XLColor.FromHtml(isOk ? "#1E7E34" : "#C0392B");

                            if (rowIdx % 2 == 1)
                            {
                                ws.Range(rowIdx, 1, rowIdx, 4).Style.Fill.BackgroundColor = XLColor.FromHtml("#F2F6FA");
                            }
                            ws.Row(rowIdx).Height = 20;
                            rowIdx++;
                        }

                        int lastRow = Math.Max(1, rowIdx - 1);
                        var table = ws.Range(1, 1, lastRow, 4);
                        table.Style.Font.FontName = "Segoe UI";
                        table.Style.Font.FontSize = 10;
                        table.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

                        ws.Range(2, 1, lastRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Range(2, 2, lastRow, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                        ws.Range(2, 3, lastRow, 3).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
                        ws.Range(2, 4, lastRow, 4).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                        table.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.OutsideBorderColor = XLColor.FromHtml("#BFBFBF");
                        table.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                        table.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");
                        ws.SheetView.FreezeRows(1);
                        ws.Range(1, 1, lastRow, 4).SetAutoFilter();

                        ws.Columns(1, 4).AdjustToContents();
                        foreach (var col in ws.Columns(1, 4))
                            col.Width += 4;
                        wb.SaveAs(savePath);
                    }
                });
                MessageBox.Show(this, $"Xuất Excel thành công!\nKhoảng: {fromDisplay} - {toDisplay}\nTổng cộng: {filteredHistory.Count} dòng.", "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                txtManualTest?.Focus();
            }
        }

        /// <summary>
        /// Nạp và giải mã dữ liệu lịch sử từ các file năm tương ứng trong khoảng từ fromDate đến toDate (Đã xử lý tránh IOException tranh chấp tệp)
        /// </summary>
        private List<HistoryItem> LoadHistoryForDateRange(DateTime fromDate, DateTime toDate)
        {
            // 👉 1. TẠM THỜI GIẢI PHÓNG KHÓA để chương trình có thể đọc nội dung file mà không bị báo lỗi tranh chấp (IOException)
            _historyFileLock?.Dispose();
            _historyFileLock = null;

            var result = new List<HistoryItem>();
            int startYear = fromDate.Year;
            int endYear = toDate.Year;
            string fromKey = fromDate.ToString("yyyyMMdd");
            string toKey = toDate.ToString("yyyyMMdd");

            for (int y = startYear; y <= endYear; y++)
            {
                string filePath = GetHistoryFileC(y);
                if (!File.Exists(filePath)) continue;
                try
                {
                    foreach (string rawLine in File.ReadLines(filePath, Encoding.UTF8))
                    {
                        if (string.IsNullOrWhiteSpace(rawLine)) continue;
                        string decrypted = HistorySecurity.DecryptLine(rawLine);
                        if (decrypted == null) continue;
                        var parts = decrypted.Split('|');
                        if (parts.Length < 3) continue;

                        string dateKey = parts[0]?.Trim();
                        if (string.CompareOrdinal(dateKey, fromKey) < 0 || string.CompareOrdinal(dateKey, toKey) > 0)
                            continue;

                        string code = parts[1]?.Trim();
                        string status = parts[2]?.Trim();
                        string scanTime = parts.Length >= 4 ? parts[3]?.Trim() : BarcodeHelper.FormatDateKeyForExcel(dateKey);

                        result.Add(new HistoryItem
                        {
                            DateKey = dateKey,
                            Code = code,
                            Status = status,
                            ScanTime = scanTime
                        });
                    }
                }
                catch { }
            }

            // 👉 2. LẬP TỨC KHÓA BẢO VỆ LẠI TỆP SAU KHI ĐÃ ĐỌC XONG ĐỂ TIẾP TỤC CHỐNG XÓA/SỬA
            LockHistoryFileFromDeletion();

            return result.OrderBy(x => x.DateKey).ThenBy(x => x.ScanTime).ToList();
        }

        #endregion

        #region Cụm Bảo Vệ File Lịch Sử 3 Lớp
        private void EnsureHistoryIntegrity(bool forceRestoreFromBackup = false)
        {
            try
            {
                Directory.CreateDirectory(HistoryFolderC);
                Directory.CreateDirectory(HiddenBackupFolder);
                string mainFile = CurrentHistoryFileC;
                string backupFile = CurrentHiddenBackupFile;

                if (File.Exists(mainFile)) File.SetAttributes(mainFile, FileAttributes.Normal);
                if (File.Exists(backupFile)) File.SetAttributes(backupFile, FileAttributes.Normal);

                bool mainExists = File.Exists(mainFile) && new FileInfo(mainFile).Length > 0;
                bool backupExists = File.Exists(backupFile) && new FileInfo(backupFile).Length > 0;

                if (forceRestoreFromBackup && backupExists)
                {
                    _historyFileLock?.Dispose();
                    _historyFileLock = null;
                    File.Copy(backupFile, mainFile, true);
                    LockHistoryFileFromDeletion();
                    LoadHistoryFromC();
                    return;
                }

                if (!mainExists && backupExists)
                {
                    File.Copy(backupFile, mainFile, true);
                }
                else if (mainExists && !backupExists)
                {
                    File.Copy(mainFile, backupFile, true);
                }
                ProtectHistoryAttributes();
            }
            catch { }
        }

        private void LockHistoryFileFromDeletion()
        {
            try
            {
                string mainFile = CurrentHistoryFileC;
                if (!File.Exists(mainFile))
                {
                    File.WriteAllText(mainFile, "", Encoding.UTF8);
                }
                _historyFileLock?.Dispose();
                _historyFileLock = new FileStream(
                    mainFile,
                    FileMode.OpenOrCreate,
                    FileAccess.ReadWrite,
                    FileShare.Read
                );
            }
            catch { }
        }

        private void ProtectHistoryAttributes()
        {
            try
            {
                string mainFile = CurrentHistoryFileC;
                string backupFile = CurrentHiddenBackupFile;
                if (File.Exists(mainFile))
                    File.SetAttributes(mainFile, FileAttributes.Hidden | FileAttributes.System);
                if (Directory.Exists(HistoryFolderC))
                {
                    var dir = new DirectoryInfo(HistoryFolderC);
                    dir.Attributes |= FileAttributes.Hidden | FileAttributes.System;
                }
                if (File.Exists(backupFile))
                    File.SetAttributes(backupFile, FileAttributes.Hidden | FileAttributes.System);
            }
            catch { }
        }

        private void MigrateLegacyHistoryFileIfNeeded()
        {
            try
            {
                string legacyFile = Path.Combine(HistoryFolderC, "history_all.txt");
                string targetFile = CurrentHistoryFileC;

                if (File.Exists(legacyFile) && !File.Exists(targetFile))
                {
                    File.SetAttributes(legacyFile, FileAttributes.Normal);
                    File.Move(legacyFile, targetFile);
                }

                string legacyBackup = Path.Combine(HiddenBackupFolder, "history_backup.bak");
                string targetBackup = CurrentHiddenBackupFile;
                if (File.Exists(legacyBackup) && !File.Exists(targetBackup))
                {
                    File.SetAttributes(legacyBackup, FileAttributes.Normal);
                    File.Move(legacyBackup, targetBackup);
                }
            }
            catch { }
        }
        #endregion

        #region Các Sự Kiện Giao Diện Khác & Báo Động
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

        private void ApplyStartButtonState()
        {
            if (btnStart == null) return;
            btnStart.Visible = _requireManualStart;
            btnStart.Enabled = _requireManualStart && !_isStarted;
        }

        private void Main_Shown_AutoStart(object sender, EventArgs e)
        {
            if (_autoStarted) return;
            if (_requireManualStart)
            {
                _isStarted = false;
                ApplyStartButtonState();
                SetWaitingStartStatus("CHỜ BẮT ĐẦU — Chọn cổng COM / máy in rồi bấm 'Bắt đầu'...");
                txtManualTest.Focus();
                return;
            }
            if (!RefreshLicenseState(promptIfInvalid: false)) return;
            _autoStarted = true;
            if (!_isStarted)
            {
                StartScanning();
            }
        }

        private void CboComPort_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!_isStarted || _isStoppedByError) return;
            string newPort = GetSelectedComPort();
            if (string.IsNullOrWhiteSpace(newPort)) return;
            try
            {
                _comScanner.Start(newPort, DefaultScannerBaudRate);
                SetRunningStatus($"ĐANG CHẠY ({newPort}) — Chờ mã: {_expectedCode} | Nợ: {_pendingDebts.Count}/{MaxCurrentDebtCount}");
            }
            catch (Exception ex)
            {
                SetRunningStatus($"LỖI MỞ CỔNG ({newPort}): {ex.Message} — Bạn vẫn có thể quét phím hoặc nhập ô test...");
            }
        }

        private void TxtManualTest_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            e.Handled = true;
            string code = txtManualTest.Text.Trim();
            if (string.IsNullOrEmpty(code)) return;
            if (!_isStarted)
            {
                if (_requireManualStart)
                {
                    MessageBox.Show(this, "Hệ thống chưa bắt đầu. Vui lòng bấm nút 'Bắt đầu' trước khi quét hoặc nhập mã test.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show(this, "Hệ thống chưa sẵn sàng (vui lòng kiểm tra bản quyền hoặc cổng COM).", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }
            if (_isStoppedByError)
            {
                MessageBox.Show(this, "Hệ thống đang dừng do phát hiện tem lỗi hoặc trùng mã. Vui lòng xử lý và bấm 'Tiếp tục'.", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            txtManualTest.Clear();
            HandleCode(code);
        }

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

        private void numTimeoutSec_ValueChanged(object sender, EventArgs e)
        {
            if (_suppressDelaySecondsEvent || numTimeoutSec == null) return;
            _uiPrefs.DelaySeconds = (int)numTimeoutSec.Value;
            UiSettingsStore.Save(_uiPrefs, out _);
        }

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

        private void PersistUiPrefs(string source)
        {
            UiSettingsStore.Save(_uiPrefs, out string err);
            this.Text = string.IsNullOrEmpty(err)
                ? $"[{source}] Scan={_uiPrefs.ShowScanTime}, Delay={_uiPrefs.ShowDelaySetting} | {UiSettingsStore.FilePath}"
                : $"[ERR {source}] {err}";
        }

        private void chkShowScanTime_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressShowScanTimeEvent) return;
            _showScanTimeColumn = chkShowScanTime.Checked;
            _uiPrefs.ShowScanTime = _showScanTimeColumn;
            PersistUiPrefs("Scan");
            SetupGridColumns();
            dgvScanned.Refresh();
        }

        private void InitDelayVisibilityOption()
        {
            _showDelaySetting = _uiPrefs.ShowDelaySetting;
            if (chkEnableDelay != null)
            {
                _suppressDelayEvent = true;
                chkEnableDelay.Checked = !_showDelaySetting;
                _suppressDelayEvent = false;
                chkEnableDelay.CheckedChanged -= chkEnableDelay_CheckedChanged;
                chkEnableDelay.CheckedChanged += chkEnableDelay_CheckedChanged;
            }
            SetDelayControlsVisible(_showDelaySetting, saveToDisk: false);
        }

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

        private void chkEnableDelay_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressDelayEvent) return;
            bool showDelay = !chkEnableDelay.Checked;
            SetDelayControlsVisible(showDelay, saveToDisk: true);
        }

        private void InitAutoStartOption()
        {
            if (chkAutoStart == null) return;
            _suppressAutoStartEvent = true;
            chkAutoStart.Checked = StartupManager.IsEnabled();
            _suppressAutoStartEvent = false;
            chkAutoStart.CheckedChanged -= chkAutoStart_CheckedChanged;
            chkAutoStart.CheckedChanged += chkAutoStart_CheckedChanged;
        }

        private void chkAutoStart_CheckedChanged(object sender, EventArgs e)
        {
            if (_suppressAutoStartEvent) return;
            bool enable = chkAutoStart.Checked;
            if (!StartupManager.SetEnabled(enable, out string error))
            {
                _suppressAutoStartEvent = true;
                chkAutoStart.Checked = !enable;
                _suppressAutoStartEvent = false;
                MessageBox.Show(this, $"Không cập nhật được tự khởi động: {error}", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            SetRunningStatus(enable ? "Đã bật tự khởi động cùng Windows" : "Đã tắt tự khởi động cùng Windows");
        }

        private sealed class ComPortItem
        {
            public string PortName { get; set; }
            public string DisplayName { get; set; }
            public override string ToString() => DisplayName;
        }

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
                    if (!_requireManualStart && !_isStarted)
                    {
                        StartScanning();
                    }
                    return;
                }
                MessageBox.Show(this, okMsg, "Key không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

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
                if (string.Equals(port, previousPort, StringComparison.OrdinalIgnoreCase)) prevSelectIdx = i;
                if (string.Equals(port, DefaultScannerComPort, StringComparison.OrdinalIgnoreCase)) defaultSelectIdx = i;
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
            catch { }
            return result;
        }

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

        private bool HasPhysicalPrinter(string printerName) =>
            !string.IsNullOrWhiteSpace(printerName) &&
            !string.Equals(printerName, "Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase);

        private void OnComBarcodeReceived(string barcode)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke(new Action<string>(OnComBarcodeReceived), barcode); return; }
            if (_isStarted && !_isStoppedByError) HandleCode(barcode);
        }

        private void OnComScannerError(string message)
        {
            if (IsDisposed || !IsHandleCreated) return;
            if (InvokeRequired) { BeginInvoke(new Action<string>(OnComScannerError), message); return; }
            if (!_isStarted || _isStoppedByError) return;
            _timeoutTimer.Stop();
            StopWithError($"LỖI CỔNG COM MÁY QUÉT — {message}");
        }

        private void TimeoutTimer_Tick(object sender, EventArgs e)
        {
            if (!_isStarted || _isStoppedByError) return;
            _timeoutTimer.Stop();
            StopWithError($"DỪNG — Quá {numTimeoutSec.Value}s không thấy mã mới / tem mờ không quét được.");
        }

        protected override void OnKeyPress(KeyPressEventArgs e)
        {
            base.OnKeyPress(e);
            if (txtManualTest != null && txtManualTest.Focused) return;
            if (!_isStarted || _isStoppedByError)
            {
                if (_isStoppedByError) e.Handled = true;
                return;
            }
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
            if (!char.IsControl(e.KeyChar))
            {
                _buffer.Append(e.KeyChar);
                ResetTimer();
            }
        }

        private void ResetTimer()
        {
            _timeoutTimer.Stop();
            _timeoutTimer.Start();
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

        private void StopErrorVisualAndSoundAlert()
        {
            _isAlertBlinking = false;
            _blinkToggle = false;
            _alertBeepCounter = 0;
            _alertBlinkTimer.Stop();
            BackColor = _originalBackColor;
            dgvScanned.BackgroundColor = _originalGridBackColor;
            SetControlsColor(this, Color.Black, _originalBackColor);
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = Color.White;
                cell.ForeColor = Color.Black;
            }
        }

        private void AlertBlinkTimer_Tick(object sender, EventArgs e)
        {
            if (!_isStoppedByError || !_isAlertBlinking)
            {
                StopErrorVisualAndSoundAlert();
                return;
            }
            _blinkToggle = !_blinkToggle;
            ApplyAlertFrameColor(_blinkToggle);
            if (++_alertBeepCounter % 4 == 0) PlayAlertBeepOnce();
        }

        private void ApplyAlertFrameColor(bool alertPhase)
        {
            BackColor = alertPhase ? Color.FromArgb(180, 20, 28) : Color.FromArgb(115, 10, 16);
            dgvScanned.BackgroundColor = alertPhase ? Color.FromArgb(255, 225, 228) : Color.FromArgb(255, 200, 205);
            lblStatus.BackColor = alertPhase ? Color.Red : Color.FromArgb(139, 0, 0);
            lblStatus.ForeColor = Color.White;
            Color panelRed = alertPhase ? Color.FromArgb(200, 30, 36) : Color.FromArgb(135, 15, 20);
            SetControlsColor(this, Color.White, panelRed);
            if (dgvScanned.Rows.Count > 0)
            {
                var cell = dgvScanned.Rows[dgvScanned.Rows.Count - 1].DefaultCellStyle;
                cell.BackColor = alertPhase ? Color.Crimson : Color.DarkRed;
                cell.ForeColor = Color.White;
            }
        }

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

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _historyFileLock?.Dispose();
            _alertBlinkTimer.Stop();
            _alertBlinkTimer.Dispose();
            _timeoutTimer.Stop();
            _comScanner.Dispose();
            base.OnFormClosing(e);
        }

        private void MainForm_Load(object sender, EventArgs e)
        {
        }

        private void btnSaveStartCode_Click(object sender, EventArgs e)
        {
        }

        private async Task RunWithButtonLoadingAsync(Button btn, string loadingText, Action action)
        {
            if (btn == null) return;
            string originalText = btn.Text;
            Color originalBackColor = btn.BackColor;
            bool originalEnabled = btn.Enabled;
            btn.Enabled = false;
            Cursor = Cursors.WaitCursor;

            string[] spinnerFrames = new string[] { "⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏" };
            int frame = 0;
            using (var timer = new System.Windows.Forms.Timer())
            {
                timer.Interval = 80;
                timer.Tick += (s, e_args) =>
                {
                    btn.Text = $"{spinnerFrames[frame]} {loadingText}...";
                    frame = (frame + 1) % spinnerFrames.Length;
                };
                timer.Start();
                try
                {
                    await Task.Run(action);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, $"Lỗi trong quá trình xuất Excel: {ex.Message}", "Lỗi xuất file", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    timer.Stop();
                    btn.Text = originalText;
                    btn.Enabled = originalEnabled;
                    Cursor = Cursors.Default;
                }
            }
        }
    }
}
#endregion