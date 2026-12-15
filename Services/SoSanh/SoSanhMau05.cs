using System.Drawing;
using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>BM-QTXLN.05 – thu nợ giải chấp một phần tài sản. "Dư nợ hiện tại" = dư nợ gốc (không thẻ) theo TSBĐ.</summary>
    public class SoSanhMau05 : SoSanhToTrinh
    {
        // Cộng "Dư nợ hiện tại" theo Excel của từng TSBĐ để so với dòng Tổng cộng
        private decimal _tongNoGocExcel;

        public SoSanhMau05(SoSanhContext ctx) : base(ctx) { }

        /// <summary>Mẫu 05: "Căn cứ" là nội dung tự nhập (không tô vàng) → không so sánh.</summary>
        protected override void SoSanhCanCu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel) { }

        protected override void SoSanhNghiaVuKhongCoExcel(DataGridView dgv, string fileName, string prefix, TSBDData wordTSBD)
        {
            CompareField(dgv, fileName, $"{prefix} - Dư nợ hiện tại", wordTSBD.NghiaVu_NoGoc.ToString("N0"), "");
        }

        protected override void SoSanhNghiaVu(DataGridView dgv, string fileName, string prefix, TSBDData wordTSBD,
            string excelNvGoc, string excelNvLth, string excelNvLqh, string excelNvTong)
        {
            CompareField(dgv, fileName, $"{prefix} - Dư nợ hiện tại", wordTSBD.NghiaVu_NoGoc.ToString("N0"), excelNvGoc);
            if (decimal.TryParse(excelNvGoc, System.Globalization.NumberStyles.Number, System.Globalization.CultureInfo.CurrentCulture, out var nvGocVal))
                _tongNoGocExcel += nvGocVal;
        }

        protected override void SoSanhTongCongNghiaVu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            if (word.HasTSBD_TongCongNghiaVu)
                CompareField(dgv, fileName, "Tổng cộng - Dư nợ hiện tại", word.TSBD_TongCong_NoGoc.ToString("N0"), _tongNoGocExcel.ToString("N0"));
            CheckTongCong05(dgv, fileName, word);
        }

        protected override void SoSanhPhanRieng(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            // Các trường tô xanh trong mẫu 05 chỉ hiển thị thông tin
                foreach (var (truong, giaTri) in new[]
                {
                    ("Số tiền KH nộp (đề xuất)", word.SoTienDeNghiThu > 0 ? word.SoTienDeNghiThu.ToString("N0") : ""),
                    ("Thời hạn thực hiện", word.ThoiHanThucHien ?? ""),
                })
                {
                    var rowInfo = dgv.Rows.Add(fileName, truong, giaTri, "", "Info");
                    dgv.Rows[rowInfo].DefaultCellStyle.BackColor = Color.LightGreen;
                }
            CheckConsistency(dgv, fileName, word);
        }

        /// <summary>
        /// Dòng Tổng cộng bảng TSBĐ (Nợ gốc / LTH / LQH / Tổng) so với tổng dư nợ Excel (khoản vay + thẻ).
        /// Bảng ĐVT triệu đồng đã làm tròn → lệch dưới 1 triệu vẫn coi là khớp.
        /// </summary>
        /// <summary>Mẫu 05: dòng TỔNG CỘNG phải bằng cộng các dòng tài sản trong chính bảng (bắt lỗi cộng sai).</summary>
        private void CheckTongCong05(DataGridView dgv, string fileName, CustomerData word)
        {
            if (word.TSBDs == null || word.TSBDs.Count == 0) return;
            decimal tol = word.TSBD_TrieuDong ? 1_000_000m : 1m;

            void Check(string label, decimal tong, decimal tongCacDong)
            {
                if (Math.Abs(tong - tongCacDong) < tol) return;
                var row = dgv.Rows.Add(fileName, "⚠️ Cảnh báo",
                    $"{label}: Tổng cộng ({tong:N0}) ≠ cộng các dòng ({tongCacDong:N0})", "", "Lệch");
                dgv.Rows[row].DefaultCellStyle.BackColor = Color.Orange;
            }

            Check("ĐG cho vay", word.TSBD_TongCong, word.TSBDs.Sum(t => t.DinhGiaChoVay));
            if (word.HasTSBD_TongCongNghiaVu)
                Check("Dư nợ hiện tại", word.TSBD_TongCong_NoGoc, word.TSBDs.Sum(t => t.NghiaVu_NoGoc));
        }
    }
}
