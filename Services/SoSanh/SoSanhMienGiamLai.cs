using System.Drawing;
using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>
    /// BM-QTXLN.06 / 07 – miễn giảm lãi (cá nhân / doanh nghiệp).
    /// Cũng là bộ so sánh tạm cho 03, 04 và tờ trình chưa nhận ra mẫu (hành vi như trước khi tách).
    /// </summary>
    public class SoSanhMienGiamLai : SoSanhToTrinh
    {
        public SoSanhMienGiamLai(SoSanhContext ctx) : base(ctx) { }

        protected override void SoSanhPhanRieng(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            // Số đề xuất miễn giảm không có trong Excel → chỉ hiển thị
            foreach (var (truong, giaTri) in new[]
            {
                ("Tỷ lệ (Đề xuất)", word.TyLeMienGiam ?? ""),
                ("Lãi trong hạn (Đề xuất)", word.LaiTrongHan_MienGiam_Table.ToString("N0")),
                ("Lãi quá hạn (Đề xuất)", word.LaiQuaHan_MienGiam_Table.ToString("N0")),
                ("Thẻ tín dụng (Đề xuất)", word.TheTinDung_MienGiam_Table.ToString("N0")),
                ("Tổng số (Đề xuất)", word.TongSo_MienGiam.ToString("N0")),
            })
            {
                var rowDX = dgv.Rows.Add(fileName, truong, giaTri, "", "Info");
                dgv.Rows[rowDX].DefaultCellStyle.BackColor = Color.LightGreen;
            }

            // Cấp duyệt: luôn hiện cho MGL CN + DN (kể cả Tổng số đề xuất = 0)
            var tongMienGiamCap = word.TongSo_MienGiam > 0 ? word.TongSo_MienGiam : word.SoTienMienGiam;
            {
                var capDuyet = GetCapDuyet(tongMienGiamCap);
                var rowIndex = dgv.Rows.Add(fileName, "📋 Cấp duyệt", capDuyet, "", "Info");
                dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.LightGreen;
            }

            if (word.SoTienMienGiam > 0 && word.TongSo_MienGiam > 0 && word.SoTienMienGiam != word.TongSo_MienGiam)
            {
                var rowIndex = dgv.Rows.Add(fileName, "⚠️ Cảnh báo", $"Số tiền miễn giảm text ({word.SoTienMienGiam:N0}) ≠ Bảng ({word.TongSo_MienGiam:N0})", "", "Lệch");
                dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.Orange;
            }

            if (word.LaiTrongHan_MienGiam > 0 && word.LaiTrongHan_MienGiam_Table > 0 && word.LaiTrongHan_MienGiam != word.LaiTrongHan_MienGiam_Table)
            {
                var rowIndex = dgv.Rows.Add(fileName, "⚠️ Cảnh báo", $"Lãi trong hạn text ({word.LaiTrongHan_MienGiam:N0}) ≠ Bảng ({word.LaiTrongHan_MienGiam_Table:N0})", "", "Lệch");
                dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.Orange;
            }

            if (word.LaiQuaHan_MienGiam > 0 && word.LaiQuaHan_MienGiam_Table > 0 && word.LaiQuaHan_MienGiam != word.LaiQuaHan_MienGiam_Table)
            {
                var rowIndex = dgv.Rows.Add(fileName, "⚠️ Cảnh báo", $"Lãi quá hạn text ({word.LaiQuaHan_MienGiam:N0}) ≠ Bảng ({word.LaiQuaHan_MienGiam_Table:N0})", "", "Lệch");
                dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.Orange;
            }

            CheckConsistency(dgv, fileName, word);
        }
    }
}
