using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>BM-QTXLN.01 – đề xuất biện pháp xử lý nợ (khởi kiện, thu giữ, bán đấu giá…).</summary>
    public class SoSanhMau01 : SoSanhToTrinh
    {
        public SoSanhMau01(SoSanhContext ctx) : base(ctx) { }

        /// <summary>Mẫu 01: Địa chỉ, Ngành nghề; NLQ lấy từ V/v / Tên KH (không có cột CCCD, năm sinh).</summary>
        protected override void SoSanhGiayToDiaChi(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            CompareField(dgv, fileName, "Địa chỉ", word.DiaChi, excel.DiaChi);
            CompareField(dgv, fileName, "Ngành nghề", word.NganhNghe, excel.NganhNghe);

            // Người liên quan trên tờ trình 01 (trong V/v / Tên KH) ↔ mã NLQ đã merge thẻ trên Excel
            var wordNLQ = !string.IsNullOrWhiteSpace(word.VoChong_Ten)
                ? word.VoChong_Ten
                : word.VoChong_DDPL;
            var excelNLQ = !string.IsNullOrWhiteSpace(excel.VoChong_Ten)
                ? excel.VoChong_Ten
                : excel.VoChong_DDPL;
            if (!string.IsNullOrWhiteSpace(wordNLQ) || !string.IsNullOrWhiteSpace(excelNLQ) ||
                !string.IsNullOrWhiteSpace(word.VoChong_MaKH) || !string.IsNullOrWhiteSpace(excel.VoChong_MaKH))
            {
                CompareField(dgv, fileName, "Người liên quan", wordNLQ ?? "", excelNLQ ?? "");
                if (!string.IsNullOrWhiteSpace(word.VoChong_MaKH) || !string.IsNullOrWhiteSpace(excel.VoChong_MaKH))
                    CompareField(dgv, fileName, "Mã người liên quan", word.VoChong_MaKH ?? "", excel.VoChong_MaKH ?? "");
            }
        }
    }
}
