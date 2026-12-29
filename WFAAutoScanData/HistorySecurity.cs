using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;

namespace WFAAutoScanData
{
    /// <summary>
    /// Lớp bảo mật cấp cao: Mã hóa AES-256 và Chữ ký toàn vẹn HMAC-SHA256
    /// </summary>
    public static class HistorySecurity
    {
        // Khóa bí mật nội bộ chỉ có trong mã nguồn (32 bytes cho AES-256 & 16 bytes cho IV)
        private static readonly byte[] AesKey = Encoding.UTF8.GetBytes("SanFang_AutoScan_QC_Key_2026_32B");
        private static readonly byte[] AesIV = Encoding.UTF8.GetBytes("SanFang_IV_16B!!");
        private static readonly byte[] HmacKey = Encoding.UTF8.GetBytes("SanFang_HMAC_Integrity_Secret_2026");

        /// <summary>
        /// Tạo chữ ký HMAC-SHA256 ngắn gọn (8 ký tự) cho chuỗi dữ liệu
        /// </summary>
        public static string Sign(string content)
        {
            using (var hmac = new HMACSHA256(HmacKey))
            {
                byte[] hash = hmac.ComputeHash(Encoding.UTF8.GetBytes(content ?? string.Empty));
                return BitConverter.ToString(hash).Replace("-", "").Substring(0, 8);
            }
        }

        /// <summary>
        /// Xác thực tính toàn vẹn của dữ liệu với chữ ký
        /// </summary>
        public static bool Verify(string content, string sign)
        {
            if (string.IsNullOrEmpty(sign)) return false;
            return string.Equals(Sign(content), sign.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Mã hóa nội dung dòng văn bản sang dạng chuỗi bảo mật AES-256
        /// </summary>
        public static string EncryptLine(string plainText)
        {
            if (string.IsNullOrEmpty(plainText)) return string.Empty;
            try
            {
                using (var aes = Aes.Create())
                {
                    aes.Key = AesKey;
                    aes.IV = AesIV;
                    using (var encryptor = aes.CreateEncryptor(aes.Key, aes.IV))
                    using (var ms = new MemoryStream())
                    {
                        using (var cs = new CryptoStream(ms, encryptor, CryptoStreamMode.Write))
                        using (var sw = new StreamWriter(cs, Encoding.UTF8))
                        {
                            sw.Write(plainText);
                        }
                        return "SF#" + Convert.ToBase64String(ms.ToArray());
                    }
                }
            }
            catch
            {
                return plainText;
            }
        }

        /// <summary>
        /// Giải mã dòng văn bản AES-256 (Tự động tương thích với cả dữ liệu cũ chưa mã hóa)
        /// </summary>
        public static string DecryptLine(string cipherText)
        {
            if (string.IsNullOrWhiteSpace(cipherText)) return string.Empty;
            // Nếu là dữ liệu cũ trước đây chưa mã hóa -> Trả về nguyên bản
            if (!cipherText.StartsWith("SF#")) return cipherText;

            try
            {
                string base64 = cipherText.Substring(3);
                byte[] buffer = Convert.FromBase64String(base64);
                using (var aes = Aes.Create())
                {
                    aes.Key = AesKey;
                    aes.IV = AesIV;
                    using (var decryptor = aes.CreateDecryptor(aes.Key, aes.IV))
                    using (var ms = new MemoryStream(buffer))
                    using (var cs = new CryptoStream(ms, decryptor, CryptoStreamMode.Read))
                    using (var sr = new StreamReader(cs, Encoding.UTF8))
                    {
                        return sr.ReadToEnd();
                    }
                }
            }
            catch
            {
                // Can thiệp sai định dạng / bị phá hoại
                return null;
            }
        }
    }
}
