using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace WFAAutoScanData
{
    using System;

    namespace WFAAutoScanData
    {
        /// <summary>
        /// Model hiển thị từng dòng trên DataGridView và xuất báo cáo Excel
        /// </summary>
        public class ScannedRow
        {
            public int STT { get; set; }           // Số thứ tự
            public string MaDon { get; set; }      // Cột Mã đơn (Mã ngắn: A246, A247...)
            public string ThoiGian { get; set; }   // Thời gian quét (yyyy-MM-dd HH:mm:ss)
            public string MaTem { get; set; }      // Chuỗi mã vạch đầy đủ dài
            public string TrangThai { get; set; }  // Trạng thái: OK, Nợ tem, Đã trả nợ, Tem Mờ / Lỗi...
        }

        /// <summary>
        /// Bản ghi lưu trữ lịch sử quét tổng thể trong file history_all.txt ở ổ C
        /// </summary>
        public class HistoryItem
        {
            public string DateKey { get; set; }    // Ngày định dạng yyyyMMdd (vd: 20261228)
            public string Code { get; set; }       // Chuỗi mã tem
            public string Status { get; set; }     // Trạng thái (ok, no_tem, TraNo_OK...)
            public string ScanTime { get; set; } // 👉 Lưu mốc giờ quét thực tế dd/MM/yyyy HH:mm:ss
        }

        /// <summary>
        /// Bản ghi lưu vết trong bộ nhớ để so trùng mã trong ngày
        /// </summary>
        public sealed class ScanRecord
        {
            public string FullCode { get; set; }       // Chuỗi mã vạch nguyên bản
            public string RawTimeKey { get; set; }     // Chuỗi thời gian thô (vd: 2026C2172525)
            public string NormTimeKey { get; set; }    // Chuỗi thời gian chuẩn hóa
            public DateTime FirstSeenAt { get; set; }  // Thời điểm quét đầu tiên
        }
    }

}
