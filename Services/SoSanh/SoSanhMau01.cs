using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>BM-QTXLN.01 – đề xuất biện pháp xử lý nợ (khởi kiện, thu giữ, bán đấu giá…).</summary>
    public class SoSanhMau01 : SoSanhToTrinh
    {
        public SoSanhMau01(SoSanhContext ctx) : base(ctx) { }

        /// <summary>Mẫu 01 chỉ có Địa chỉ và Ngành nghề (không có CCCD, năm sinh, vợ chồng).</summary>
        protected override void SoSanhGiayToDiaChi(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            CompareField(dgv, fileName, "Địa chỉ", word.DiaChi, excel.DiaChi);
            CompareField(dgv, fileName, "Ngành nghề", word.NganhNghe, excel.NganhNghe);
        }
    }
}
