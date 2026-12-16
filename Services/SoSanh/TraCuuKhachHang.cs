using System.Drawing;
using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>
    /// Tab "Tìm kiếm KH": hiển thị toàn bộ thông tin của khách hàng lấy từ các file Excel
    /// (Khách hàng, Khoản nợ, TSĐB) — cùng các trường như bảng kiểm tra tờ trình nhưng chỉ có giá trị Excel.
    /// </summary>
    public static class TraCuuKhachHang
    {
        public static void HienThi(DataGridView dgv, IEnumerable<CustomerData> khachHang, SoSanhContext ctx)
        {
            TaoCot(dgv);
            foreach (var kh in khachHang)
                ThemKhachHang(dgv, kh, ctx);
        }

        public static void ThongBaoKhongThay(DataGridView dgv, string maKH)
        {
            var r = dgv.Rows.Add(maKH, "Mã KH", "(Không có trong Excel)");
            dgv.Rows[r].DefaultCellStyle.BackColor = Color.LightYellow;
        }

        private static void TaoCot(DataGridView dgv)
        {
            dgv.Columns.Clear();
            dgv.Columns.Add("MaKH", "Mã KH");
            dgv.Columns.Add("Truong", "Trường thông tin");
            dgv.Columns.Add("GiaTriExcel", "Giá trị Excel");
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

            dgv.Columns["MaKH"].FillWeight = 17;
            dgv.Columns["Truong"].FillWeight = 25;
            dgv.Columns["GiaTriExcel"].FillWeight = 58;

            dgv.Columns["MaKH"].MinimumWidth = 100;
            dgv.Columns["Truong"].MinimumWidth = 120;
            dgv.Columns["GiaTriExcel"].MinimumWidth = 250;

            dgv.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        }

        private static string So(decimal v) => v.ToString("N0");

        private static void ThemKhachHang(DataGridView dgv, CustomerData kh, SoSanhContext ctx)
        {
            string ma = kh.MaKH;
            void Them(string truong, string? giaTri) => dgv.Rows.Add(ma, truong, giaTri?.Trim() ?? "");

            bool dn = kh.LoaiKH == "DoanhNghiep";

            // ---------- Thông tin khách hàng
            var rowLoai = dgv.Rows.Add(ma, "Loại KH", dn ? "Doanh nghiệp" : "Cá nhân");
            dgv.Rows[rowLoai].DefaultCellStyle.BackColor = Color.LightGreen;
            Them("Mã KH", kh.MaKH);
            Them("Tên KH", kh.TenKH);
            Them(dn ? "MST/MSDN" : "CCCD", kh.CCCD_MST);
            Them(dn ? "Năm thành lập" : "Năm sinh", kh.NamSinh_ThanhLap);
            Them("Địa chỉ", kh.DiaChi);
            Them(dn ? "Người ĐDPL" : "Vợ/chồng", kh.VoChong_DDPL);
            if (dn) Them("Ngành nghề", kh.NganhNghe);
            Them("Tên bộ phận", kh.TenBoPhan);
            Them("Chi nhánh", kh.ChiNhanh);
            Them("CBXLN", kh.CBXLN);

            // ---------- Căn cứ HĐTD / HĐTC, ngày dư nợ
            Them("Căn cứ HĐTD", string.IsNullOrEmpty(kh.CanCuHDTD) && kh.LoanTheoMaKH != null ? "(Thiếu COMMITMENT_ID)" : kh.CanCuHDTD);
            Them("Căn cứ HĐTC", kh.CanCuHDTC);
            Them("Ngày dư nợ", kh.NgayDuNo);

            // ---------- Từng khoản vay
            var loans = kh.Loans?
                .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
                .ToList() ?? new List<LoanData>();
            if (loans.Count == 0 && kh.LoanTheoMaKH != null) loans.Add(kh.LoanTheoMaKH);

            for (int i = 0; i < loans.Count; i++)
            {
                var l = loans[i];
                var p = $"Khoản {i + 1}";
                Them($"{p} - HĐTD", l.TheoMaKH && string.IsNullOrEmpty(l.SoHDTD) ? "(Thiếu COMMITMENT_ID – tính theo mã KH)" : l.SoHDTD);
                Them($"{p} - Ngày ký", l.NgayKy);
                Them($"{p} - Số tiền GN", So(l.SoTienGiaiNgan));
                Them($"{p} - Lãi suất", l.LaiSuat);
                Them($"{p} - Thời hạn", l.ThoiHan);
                Them($"{p} - Mục đích", l.MucDich);
                Them($"{p} - Ngày QH", l.NgayQuaHan);
                Them($"{p} - Nhóm nợ", kh.NhomNo);
                Them($"{p} - Tình trạng", l.TinhTrangNo);
                Them($"{p} - DPRR đã trích", So(l.DPRR_DaTrich));
                Them($"{p} - Nợ gốc", So(l.NoGoc));
                Them($"{p} - Lãi trong hạn", So(l.LaiTrongHan));
                Them($"{p} - Lãi quá hạn", So(l.LaiQuaHan));
                Them($"{p} - Tổng dư nợ KV", So(l.NoGoc + l.LaiTrongHan + l.LaiQuaHan));
            }

            // ---------- Thẻ tín dụng + tổng nghĩa vụ nợ
            var the = kh.TheTinDungs ?? new List<TheTinDungData>();
            for (int i = 0; i < the.Count; i++)
            {
                var t = the[i];
                var p = $"Thẻ {i + 1}";
                var soHd = t.SoHopDong ?? "";
                if (!string.IsNullOrEmpty(t.MaKHChuThe) && !t.MaKHChuThe.Equals(kh.MaKH, StringComparison.OrdinalIgnoreCase))
                    soHd += $" – mã KH {t.MaKHChuThe}";
                Them($"{p} - Số HĐ", soHd);
                Them($"{p} - Nợ gốc", So(t.NoGoc));
                Them($"{p} - Lãi phí", So(t.LaiPhi));
                Them($"{p} - Tổng", So(t.Tong > 0 ? t.Tong : t.NoGoc + t.LaiPhi));
            }
            Them("Tổng nghĩa vụ nợ của KH", So(kh.TongDuNo));

            // ---------- Tài sản bảo đảm và nghĩa vụ theo từng TSBĐ
            var tsbds = kh.TSBDs ?? new List<TSBDData>();
            for (int i = 0; i < tsbds.Count; i++)
            {
                var ts = tsbds[i];
                var thuaSo = ExtractThuaSo(ts.MoTa);
                var p = !string.IsNullOrEmpty(thuaSo) ? $"Thửa {thuaSo}" : $"TSBĐ {i + 1}";

                Them($"{p} - Mô tả", ts.MoTa);
                Them($"{p} - Chủ TS", ts.ChuTS);
                Them($"{p} - ĐG cho vay", So(ts.DinhGiaChoVay));

                string goc = "", lth = "", lqh = "", tong = "";
                if (!string.IsNullOrEmpty(ts.MaCoreT24) && !string.IsNullOrEmpty(ctx.KhoanNoFile))
                {
                    var ldIds = ctx.HdvayData
                        .Where(h => h.CollateralId == ts.MaCoreT24 && h.CustomerCde == kh.MaKH)
                        .Select(h => h.LdId.Replace("PD", "").Replace("LD", ""))
                        .Distinct()
                        .ToList();
                    if (ldIds.Count > 0)
                    {
                        var (g, th, qh) = ctx.ExcelService.TinhDuNoTheoLD(ctx.KhoanNoFile, kh.MaKH, ldIds);
                        goc = So(g); lth = So(th); lqh = So(qh); tong = So(g + th + qh);
                    }
                    else goc = "(Không tìm thấy LD)";
                }
                else if (ts.NghiaVu_Tong > 0 || ts.NghiaVu_NoGoc > 0)
                {
                    goc = So(ts.NghiaVu_NoGoc); lth = So(ts.NghiaVu_LaiTrongHan);
                    lqh = So(ts.NghiaVu_LaiQuaHan); tong = So(ts.NghiaVu_Tong);
                }
                Them($"{p} - NV Nợ gốc", goc);
                Them($"{p} - NV Lãi TH", lth);
                Them($"{p} - NV Lãi QH", lqh);
                Them($"{p} - NV Tổng", tong);
            }

            if (tsbds.Count > 0)
                Them("Tổng cộng - ĐG cho vay", So(kh.TSBD_TongCong));

            // ---------- Tổng cộng nghĩa vụ TSBĐ = cộng từng TS (không cộng thẻ), cùng tạo tờ trình 01/06/07
            decimal tongGoc = 0, tongLth = 0, tongLqh = 0;
            foreach (var ts in tsbds)
            {
                if (!string.IsNullOrEmpty(ts.MaCoreT24) && !string.IsNullOrEmpty(ctx.KhoanNoFile))
                {
                    var ldIds = ctx.HdvayData
                        .Where(h => h.CollateralId == ts.MaCoreT24 && h.CustomerCde == kh.MaKH)
                        .Select(h => h.LdId.Replace("PD", "").Replace("LD", ""))
                        .Distinct()
                        .ToList();
                    if (ldIds.Count > 0)
                    {
                        var (g, th, qh) = ctx.ExcelService.TinhDuNoTheoLD(ctx.KhoanNoFile, kh.MaKH, ldIds);
                        tongGoc += g; tongLth += th; tongLqh += qh;
                        continue;
                    }
                }
                if (ts.NghiaVu_Tong > 0 || ts.NghiaVu_NoGoc > 0)
                {
                    tongGoc += ts.NghiaVu_NoGoc;
                    tongLth += ts.NghiaVu_LaiTrongHan;
                    tongLqh += ts.NghiaVu_LaiQuaHan;
                }
            }

            Them("Tổng cộng - Nợ gốc", So(tongGoc));
            Them("Tổng cộng - Lãi trong hạn", So(tongLth));
            Them("Tổng cộng - Lãi quá hạn", So(tongLqh));
            Them("Tổng cộng - Tổng", So(tongGoc + tongLth + tongLqh));
        }
    }
}
