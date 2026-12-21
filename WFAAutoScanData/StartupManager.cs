using Microsoft.Win32;
using System;
using System.Diagnostics;

internal static class StartupManager
{
    private const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string AppName = "WFPAutoScanData";

    private static string GetExePath()
    {
        return System.Windows.Forms.Application.ExecutablePath;
    }

    public static bool IsEnabled()
    {
        using (var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, writable: false))
        {
            return key?.GetValue(AppName) != null;
        }
    }

    public static bool SetEnabled(bool enable, out string error)
    {
        error = null;
        try
        {
            using (var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, writable: true))
            {
                if (key == null)
                {
                    error = "Không mở được Registry Run key.";
                    return false;
                }

                if (enable)
                    key.SetValue(AppName, $"\"{GetExePath()}\"");
                else
                    key.DeleteValue(AppName, throwOnMissingValue: false);

                return true;
            }
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }
}
