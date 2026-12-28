using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace WFAAutoScanData
{
    public static class BarcodeHelper
    {
        private static readonly string[] ErrorMarkers = { "ERR", "ERROR", "NG", "FAIL", "BAD" };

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

        #region Xử Lý Thứ Tự Tuần Tự (A001 -> Z999)

        public static int CodeToSequenceIndex(string code)
        {
            if (string.IsNullOrWhiteSpace(code) || code.Length < 4) return -1;
            char letter = char.ToUpperInvariant(code[0]);
            if (letter < 'A' || letter > 'Z') return -1;
            if (!int.TryParse(code.Substring(1, 3), out int num) || num < 1 || num > 999) return -1;
            return (letter - 'A') * 999 + (num - 1);
        }

        public static string SequenceIndexToCode(int index)
        {
            if (index < 0) index = 0;
            index = index % (26 * 999);
            char letter = (char)('A' + (index / 999));
            int num = (index % 999) + 1;
            return $"{letter}{num:D3}";
        }

        public static string GetNextSequenceCode(string code)
        {
            int idx = CodeToSequenceIndex(code);
            if (idx < 0) return "A001";
            return SequenceIndexToCode(idx + 1);
        }

        public static int GetSequenceDistance(string fromCode, string toCode)
        {
            int fromIdx = CodeToSequenceIndex(fromCode);
            int toIdx = CodeToSequenceIndex(toCode);
            if (fromIdx < 0 || toIdx < 0) return 0;
            return toIdx - fromIdx;
        }

        #endregion

        #region Phân Tích Mã Vạch & Chuẩn Hóa Thời Gian

        public static string ExtractCodeKey(string trimmedCode)
        {
            if (string.IsNullOrWhiteSpace(trimmedCode)) return string.Empty;
            string head = trimmedCode.Split('/')[0].Trim().ToUpperInvariant();
            int qrIdx = head.IndexOf("QRVNL", StringComparison.OrdinalIgnoreCase);
            return qrIdx >= 4 ? head.Substring(qrIdx - 4, 4) : head;
        }

        public static (string RawKey, string NormalizedKey) ExtractTimeKeys(string trimmedCode)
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

        public static string DecodeSingleTimePart(string rawPart)
        {
            if (string.IsNullOrWhiteSpace(rawPart)) return string.Empty;
            string s = rawPart.Trim().ToUpperInvariant();

            if (s.Length >= 14 && DateTime.TryParseExact(s.Substring(0, 14), "yyyyMMddHHmmss",
                null, DateTimeStyles.None, out DateTime dt14))
            {
                return dt14.ToString("yyyy-MM-dd HH:mm:ss");
            }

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

        public static bool IsErrorCode(string code)
        {
            if (string.IsNullOrWhiteSpace(code)) return true;
            string u = code.Trim().ToUpperInvariant();
            return ErrorMarkers.Any(m => u.StartsWith(m + "_") || u.StartsWith(m + "-") || u == m);
        }

        public static bool IsInvalidLabel(string code)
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

        public static string FormatDateKeyForExcel(string dateKey)
        {
            if (string.IsNullOrWhiteSpace(dateKey)) return string.Empty;
            string digitsOnly = dateKey.Trim();
            if (DateTime.TryParseExact(digitsOnly, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime dt))
            {
                return dt.ToString("dd/MM/yyyy");
            }
            return digitsOnly;
        }

        #endregion
    }
}
