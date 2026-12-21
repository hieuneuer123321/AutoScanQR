using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Management;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace WFAAutoScanData
{
    public static class OfflineLicenseManager
    {
        // PHẢI KHỚP 100% với SecretKey trong KeyGenApplication
        private const string SecretKey = "hieuneuer08022000@gmail.com";

        private static readonly string AppDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData),
            "ScanLineApp");

        private static readonly string LicenseFilePath = Path.Combine(AppDataDir, "license.key");
        private static readonly string LastRunFilePath = Path.Combine(AppDataDir, "state.dat");

        public static string GetMachineId()
        {
            try
            {
                string cpuId = string.Empty;
                using (var searcher = new ManagementObjectSearcher("SELECT ProcessorId FROM Win32_Processor"))
                {
                    foreach (var obj in searcher.Get())
                    {
                        cpuId = obj["ProcessorId"]?.ToString()?.Trim() ?? string.Empty;
                        break;
                    }
                }

                string raw = $"{Environment.MachineName}|{cpuId}";
                using (var sha = SHA256.Create())
                {
                    byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
                    return BitConverter.ToString(hash).Replace("-", "").Substring(0, 12);
                }
            }
            catch
            {
                return Environment.MachineName;
            }
        }

        public static bool ValidateAndSaveKey(string base64Key, out string message)
        {
            if (!TryParseAndVerify(base64Key, out DateTime expireDate, out string boundMachineId, out message))
                return false;

            if (DateTime.Today > expireDate.Date)
            {
                message = $"Key đã hết hạn vào ngày {expireDate:dd/MM/yyyy}. Vui lòng liên hệ cấp key mới.";
                return false;
            }

            string currentMachine = GetMachineId();
            if (!string.Equals(boundMachineId, "ANY", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(boundMachineId, currentMachine, StringComparison.OrdinalIgnoreCase))
            {
                message = $"Key không khớp với máy hiện tại (Mã máy: {currentMachine}).";
                return false;
            }

            Directory.CreateDirectory(AppDataDir);
            File.WriteAllText(LicenseFilePath, base64Key.Trim(), Encoding.UTF8);
            SaveLastRunTime(DateTime.Now);

            message = $"Kích hoạt thành công. Hạn sử dụng đến: {expireDate:dd/MM/yyyy}";
            return true;
        }

        public static bool IsLicenseValid(out string statusMessage, out DateTime expireDate)
        {
            expireDate = DateTime.MinValue;

            if (!File.Exists(LicenseFilePath))
            {
                statusMessage = "Chưa kích hoạt bản quyền (chưa có key).";
                return false;
            }

            string savedKey = File.ReadAllText(LicenseFilePath, Encoding.UTF8).Trim();
            if (!TryParseAndVerify(savedKey, out expireDate, out string boundMachineId, out statusMessage))
                return false;

            string currentMachine = GetMachineId();
            if (!string.Equals(boundMachineId, "ANY", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(boundMachineId, currentMachine, StringComparison.OrdinalIgnoreCase))
            {
                statusMessage = $"Key không hợp lệ cho máy này (Mã máy: {currentMachine}).";
                return false;
            }

            // Chống lùi đồng hồ hệ thống
            if (TryGetLastRunTime(out DateTime lastRun) && DateTime.Now < lastRun.AddMinutes(-5))
            {
                statusMessage = $"Phát hiện đồng hồ hệ thống bị lùi ({DateTime.Now:dd/MM/yyyy HH:mm} < {lastRun:dd/MM/yyyy HH:mm}).";
                return false;
            }

            if (DateTime.Today > expireDate.Date)
            {
                statusMessage = $"Bản quyền đã hết hạn ngày {expireDate:dd/MM/yyyy}. Vui lòng đổi key mới.";
                return false;
            }

            SaveLastRunTime(DateTime.Now);
            int daysLeft = (expireDate.Date - DateTime.Today).Days;
            statusMessage = $"Bản quyền hợp lệ — Hết hạn: {expireDate:dd/MM/yyyy} (còn {daysLeft} ngày)";
            return true;
        }

        private static bool TryParseAndVerify(
            string base64Key,
            out DateTime expireDate,
            out string boundMachineId,
            out string error)
        {
            expireDate = DateTime.MinValue;
            boundMachineId = string.Empty;
            error = string.Empty;

            if (string.IsNullOrWhiteSpace(base64Key))
            {
                error = "Key trống.";
                return false;
            }

            string decoded;
            try
            {
                decoded = Encoding.UTF8.GetString(Convert.FromBase64String(base64Key.Trim()));
            }
            catch
            {
                error = "Định dạng key không hợp lệ.";
                return false;
            }

            string[] parts = decoded.Split('|');
            if (parts.Length != 3)
            {
                error = "Cấu trúc key không hợp lệ.";
                return false;
            }

            string expStr = parts[0].Trim();
            boundMachineId = parts[1].Trim();
            string sig = parts[2].Trim();

            if (!DateTime.TryParseExact(expStr, "yyyyMMdd", null, System.Globalization.DateTimeStyles.None, out expireDate))
            {
                error = "Ngày hết hạn trong key không hợp lệ.";
                return false;
            }

            string expectedSig = ComputeHmacShort($"{expStr}|{boundMachineId}");
            if (!string.Equals(sig, expectedSig, StringComparison.OrdinalIgnoreCase))
            {
                error = "Key bị giả mạo hoặc sai chữ ký.";
                return false;
            }

            return true;
        }

        private static string ComputeHmacShort(string payload)
        {
            using (var hmac = new HMACSHA256(Encoding.UTF8.GetBytes(SecretKey)))
            {
                byte[] hash = hmac.ComputeHash(Encoding.UTF8.GetBytes(payload));
                return BitConverter.ToString(hash).Replace("-", "").Substring(0, 16);
            }
        }

        private static void SaveLastRunTime(DateTime dt)
        {
            try
            {
                Directory.CreateDirectory(AppDataDir);
                string raw = dt.ToBinary().ToString();
                string sig = ComputeHmacShort(raw);
                File.WriteAllText(LastRunFilePath, $"{raw}|{sig}", Encoding.UTF8);
            }
            catch { }
        }

        private static bool TryGetLastRunTime(out DateTime dt)
        {
            dt = DateTime.MinValue;
            try
            {
                if (!File.Exists(LastRunFilePath))
                    return false;

                string[] parts = File.ReadAllText(LastRunFilePath, Encoding.UTF8).Split('|');
                if (parts.Length != 2)
                    return false;

                if (!string.Equals(parts[1], ComputeHmacShort(parts[0]), StringComparison.Ordinal))
                    return false;

                if (!long.TryParse(parts[0], out long binary))
                    return false;

                dt = DateTime.FromBinary(binary);
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
