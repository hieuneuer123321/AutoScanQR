using System;
using System.IO;
using System.Text;

namespace WFPAutoScanData // Giữ đúng namespace của MainForm
{
    internal sealed class UiPreferences
    {
        public bool ShowScanTime { get; set; } = false;

        public bool ShowDelaySetting { get; set; } = true;

        // Thời gian delay giữa 2 tem (giây), mặc định nếu file chưa có khóa này
        public int DelaySeconds { get; set; } = 42000;

        // Mã tem bắt đầu tuần tự (mặc định A001)
        public string StartLabelCode { get; set; } = "A001";
    }

    internal static class UiSettingsStore
    {
        internal static readonly string FolderPath = @"C:\WFAAutoScanData";
        internal static readonly string FilePath = Path.Combine(FolderPath, "ui_settings.ini");

        private static readonly string LegacyFilePath = Path.Combine(
            AppDomain.CurrentDomain.BaseDirectory,
            "ui_settings.ini");

        private static void EnsureFolderAndMigrate()
        {
            Directory.CreateDirectory(FolderPath);

            // Nếu ổ C chưa có nhưng cạnh .exe vẫn còn file cũ -> copy sang 1 lần
            if (!File.Exists(FilePath) && File.Exists(LegacyFilePath))
            {
                File.Copy(LegacyFilePath, FilePath, overwrite: false);
            }
        }

        public static UiPreferences Load()
        {
            var prefs = new UiPreferences();
            try
            {
                EnsureFolderAndMigrate();
                if (!File.Exists(FilePath))
                    return prefs;

                foreach (string line in File.ReadAllLines(FilePath))
                {
                    if (string.IsNullOrWhiteSpace(line))
                        continue;

                    if (line.StartsWith("ShowScanTime=", StringComparison.OrdinalIgnoreCase))
                    {
                        string val = line.Substring("ShowScanTime=".Length).Trim();
                        if (bool.TryParse(val, out bool showScanTime))
                            prefs.ShowScanTime = showScanTime;
                    }
                    else if (line.StartsWith("ShowDelaySetting=", StringComparison.OrdinalIgnoreCase))
                    {
                        string val = line.Substring("ShowDelaySetting=".Length).Trim();
                        if (bool.TryParse(val, out bool showDelay))
                            prefs.ShowDelaySetting = showDelay;
                    }
                    else if (line.StartsWith("DelaySeconds=", StringComparison.OrdinalIgnoreCase))
                    {
                        string val = line.Substring("DelaySeconds=".Length).Trim();
                        if (int.TryParse(val, out int seconds) && seconds >= 0)
                            prefs.DelaySeconds = seconds;
                    }
                    // ĐỌC MÃ TEM BẮT ĐẦU TỪ FILE INI
                    else if (line.StartsWith("StartLabelCode=", StringComparison.OrdinalIgnoreCase))
                    {
                        string val = line.Substring("StartLabelCode=".Length).Trim();
                        if (!string.IsNullOrWhiteSpace(val))
                            prefs.StartLabelCode = val.ToUpperInvariant();
                    }
                }

                return prefs;
            }
            catch
            {
                return prefs;
            }
        }

        public static void Save(UiPreferences prefs, out string error)
        {
            error = null;
            try
            {
                Directory.CreateDirectory(FolderPath);
                var safePrefs = prefs ?? new UiPreferences();

                // Đảm bảo mã bắt đầu không bị rỗng khi lưu
                string startCode = !string.IsNullOrWhiteSpace(safePrefs.StartLabelCode)
                    ? safePrefs.StartLabelCode.Trim().ToUpperInvariant()
                    : "A001";

                // GHI NỐI KHÓA StartLabelCode XUỐNG FILE INI
                string content =
                    $"ShowScanTime={(safePrefs.ShowScanTime ? "true" : "false")}" +
                    Environment.NewLine +
                    $"ShowDelaySetting={(safePrefs.ShowDelaySetting ? "true" : "false")}" +
                    Environment.NewLine +
                    $"DelaySeconds={Math.Max(0, safePrefs.DelaySeconds)}" +
                    Environment.NewLine +
                    $"StartLabelCode={startCode}";

                File.WriteAllText(FilePath, content, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                error = ex.Message;
            }
        }
    }
}
