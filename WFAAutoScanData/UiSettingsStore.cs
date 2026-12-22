using System;
using System.Drawing;
using System.IO;

namespace WFPAutoScanData // đổi đúng namespace của MainForm
{
    internal sealed class UiPreferences
    {
        public bool ShowScanTime { get; set; } = false;
        public bool ShowDelaySetting { get; set; } = true;
        // Thời gian delay giữa 2 tem (giây), mặc định 15s nếu file chưa có khóa này
        public int DelaySeconds { get; set; } = 15;
    }

    internal static class UiSettingsStore
    {
        internal static readonly string FilePath = Path.Combine(
    AppDomain.CurrentDomain.BaseDirectory,
    "ui_settings.ini");

        public static UiPreferences Load()
        {
            var prefs = new UiPreferences();

            try
            {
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
                var safePrefs = prefs ?? new UiPreferences();
                string content =
                        $"ShowScanTime={(safePrefs.ShowScanTime ? "true" : "false")}" +
                        Environment.NewLine +
                        $"ShowDelaySetting={(safePrefs.ShowDelaySetting ? "true" : "false")}" +
                        Environment.NewLine +
                        $"DelaySeconds={Math.Max(0, safePrefs.DelaySeconds)}";

                File.WriteAllText(FilePath, content);
            }
            catch (Exception ex)
            {
                // Bỏ qua nếu thư mục không cho ghi
                error = ex.Message;
            }
        }

    }
}
