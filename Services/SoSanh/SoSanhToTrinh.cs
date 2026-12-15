using System.Drawing;
using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>
    /// Khung so sánh một khách hàng trên tờ trình với dữ liệu Excel. Mỗi bước là một hàm virtual;
    /// mỗi mẫu tờ trình (SoSanhMauXX) chỉ ghi đè phần khác biệt của mình.
    /// Mỗi khách hàng dùng một đối tượng riêng (có thể giữ trạng thái tạm trong lúc so sánh).
    /// </summary>
    public abstract partial class SoSanhToTrinh
    {
        protected readonly SoSanhContext Ctx;

        protected SoSanhToTrinh(SoSanhContext ctx) => Ctx = ctx;

        /// <summary>Chọn bộ so sánh theo mẫu tờ trình. 03, 04 và mẫu chưa nhận ra tạm dùng bộ của miễn giảm lãi (như trước đây).</summary>
        public static SoSanhToTrinh Tao(CustomerData word, SoSanhContext ctx)
        {
            if (word.MauSo == "01") return new SoSanhMau01(ctx);
            if (word.MauSo == "05") return new SoSanhMau05(ctx);
            if (MauToTrinhInfo.NhanDien(word) == MauToTrinhId.Mau02) return new SoSanhMau02(ctx);
            return new SoSanhMienGiamLai(ctx);
        }

        public void ThucHien(DataGridView dgv, string fileName, CustomerData word)
        {
            var excel = Ctx.ExcelData.FirstOrDefault(x => x.MaKH == word.MaKH);
            if (excel == null)
            {
                KhongCoTrongExcel(dgv, fileName, word);
                return;
            }

            HienThiDauToTrinh(dgv, fileName, word, excel);
            SoSanhThongTinKhachHang(dgv, fileName, word, excel);
            SoSanhCanCu(dgv, fileName, word, excel);
            SoSanhNgayDuNo(dgv, fileName, word, excel);
            SoSanhKhoanVay(dgv, fileName, word, excel);
            SoSanhTheVaTongNghiaVu(dgv, fileName, word, excel);
            SoSanhTSBD(dgv, fileName, word, excel);
            SoSanhBangDeXuatVaHeThong(dgv, fileName, word, excel);
            SoSanhPhanRieng(dgv, fileName, word, excel);
        }

        protected static string NhanCCCD(CustomerData word) => word.LoaiKH == "DoanhNghiep" ? "MST/MSDN" : "CCCD";
        protected static string NhanNam(CustomerData word) => word.LoaiKH == "DoanhNghiep" ? "Năm thành lập" : "Năm sinh";
        protected static string NhanVC(CustomerData word) => word.LoaiKH == "DoanhNghiep" ? "Người ĐDPL" : "Vợ/chồng";

        // ---------- Khách hàng không có trong Excel
        protected virtual void KhongCoTrongExcel(DataGridView dgv, string fileName, CustomerData word)
        {
            string labelCCCD = NhanCCCD(word);
            string labelNam = NhanNam(word);
            string labelVC = NhanVC(word);
                CompareField(dgv, fileName, "Mã KH", word.MaKH, "(Không có trong Excel)");
                CompareField(dgv, fileName, "Tên KH", word.TenKH, "");
                CompareField(dgv, fileName, labelCCCD, word.CCCD_MST, "");
                CompareField(dgv, fileName, labelNam, word.NamSinh_ThanhLap, "");
                CompareField(dgv, fileName, "Địa chỉ", word.DiaChi, "");
                CompareField(dgv, fileName, labelVC, word.VoChong_DDPL, "");
        }

        // ---------- Dòng đầu: Loại tờ trình + Số tờ trình
        protected virtual void HienThiDauToTrinh(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            var cbxlnText = string.IsNullOrWhiteSpace(excel.CBXLN) ? "" : $"CBXLN: {excel.CBXLN}";
            var tenMau = MauToTrinhInfo.TenHienThi(word);
            var rowLoai = dgv.Rows.Add(fileName, "Loại tờ trình", tenMau, cbxlnText, "Info");
            dgv.Rows[rowLoai].DefaultCellStyle.BackColor = Color.LightGreen;

            // Số tờ trình: dòng thứ 2 của kết quả
            var rowSo = dgv.Rows.Add(fileName, "Số tờ trình", word.SoToTrinh ?? "", "", "Info");
            dgv.Rows[rowSo].DefaultCellStyle.BackColor = Color.LightGreen;
        }

        // ---------- Thông tin khách hàng (Loại KH, Mã KH, Tên KH, giấy tờ/địa chỉ, bộ phận, chi nhánh)
        protected virtual void SoSanhThongTinKhachHang(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            CompareField(dgv, fileName, "Loại KH",
                word.LoaiKH == "DoanhNghiep" ? "Doanh nghiệp" : "Cá nhân",
                excel.LoaiKH == "DoanhNghiep" ? "Doanh nghiệp" : "Cá nhân");
            CompareField(dgv, fileName, "Mã KH", word.MaKH, excel.MaKH);
            CompareField(dgv, fileName, "Tên KH", word.TenKH, excel.TenKH);
            SoSanhGiayToDiaChi(dgv, fileName, word, excel);
            var khopBP = CompareTenBoPhan(word.TenBoPhan, excel.TenBoPhan);
            var rowBP = dgv.Rows.Add(fileName, "Tên bộ phận", word.TenBoPhan, excel.TenBoPhan, khopBP ? "Khớp" : "Sai");
            if (!khopBP) dgv.Rows[rowBP].DefaultCellStyle.BackColor = Color.LightYellow;
            CompareField(dgv, fileName, "Chi nhánh", word.ChiNhanh, excel.ChiNhanh);
        }

        /// <summary>Mặc định: CCCD/MST, năm sinh/thành lập, địa chỉ, vợ chồng/ĐDPL, ngành nghề (DN).</summary>
        protected virtual void SoSanhGiayToDiaChi(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            string labelCCCD = NhanCCCD(word);
            string labelNam = NhanNam(word);
            string labelVC = NhanVC(word);

            CompareField(dgv, fileName, labelCCCD, word.CCCD_MST, excel.CCCD_MST);
            CompareField(dgv, fileName, labelNam, word.NamSinh_ThanhLap, excel.NamSinh_ThanhLap);
            CompareField(dgv, fileName, "Địa chỉ", word.DiaChi, excel.DiaChi);
            if (word.LoaiKH != "DoanhNghiep" && !string.IsNullOrEmpty(excel.VoChong_Ten))
            {
                // Word ghi "Tên – năm sinh – mã KH" tùy CV → chỉ cần chứa đúng tên vợ/chồng
                var khopVC = RemoveDiacritics(word.VoChong_DDPL ?? "").ToLower()
                    .Contains(RemoveDiacritics(excel.VoChong_Ten).ToLower());
                var rowVC = dgv.Rows.Add(fileName, labelVC, word.VoChong_DDPL, excel.VoChong_DDPL, khopVC ? "Khớp" : "Sai");
                if (!khopVC) dgv.Rows[rowVC].DefaultCellStyle.BackColor = Color.LightYellow;
            }
            else
                CompareField(dgv, fileName, labelVC, word.VoChong_DDPL, excel.VoChong_DDPL);

            if (word.LoaiKH == "DoanhNghiep")
                CompareField(dgv, fileName, "Ngành nghề", word.NganhNghe, excel.NganhNghe);
        }

        // ---------- Căn cứ HĐTD / HĐTC
        protected virtual void SoSanhCanCu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            if (string.IsNullOrEmpty(excel.CanCuHDTD) && excel.LoanTheoMaKH != null)
            {
                var rowCC = dgv.Rows.Add(fileName, "Căn cứ HĐTD", word.CanCuHDTD, "(Thiếu COMMITMENT_ID)", "Info");
                dgv.Rows[rowCC].DefaultCellStyle.BackColor = Color.LightGreen;
            }
            else
                CompareField(dgv, fileName, "Căn cứ HĐTD", word.CanCuHDTD, excel.CanCuHDTD);
            CompareField(dgv, fileName, "Căn cứ HĐTC", word.CanCuHDTC, excel.CanCuHDTC);
        }

        // ---------- Ngày dư nợ
        protected virtual void SoSanhNgayDuNo(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            var ngayDuNo = word.Loans.FirstOrDefault(l => !string.IsNullOrEmpty(l.NgayDuNo))?.NgayDuNo;
            if (string.IsNullOrEmpty(ngayDuNo)) ngayDuNo = word.NgayDuNo ?? "";
            if (string.IsNullOrEmpty(excel.NgayDuNo))
            {
                var rowIndexNDN = dgv.Rows.Add(fileName, "Ngày dư nợ", ngayDuNo, "", "Info");
                dgv.Rows[rowIndexNDN].DefaultCellStyle.BackColor = Color.LightGreen;
            }
            else
            {
                string[] fmts = { "d/M/yyyy", "dd/MM/yyyy" };
                bool khopNDN = DateTime.TryParseExact(ngayDuNo.Trim(), fmts, null, System.Globalization.DateTimeStyles.None, out var dWord)
                               && DateTime.TryParseExact(excel.NgayDuNo, fmts, null, System.Globalization.DateTimeStyles.None, out var dExcel)
                               && dWord == dExcel;
                var rowIndexNDN = dgv.Rows.Add(fileName, "Ngày dư nợ", ngayDuNo, excel.NgayDuNo, khopNDN ? "Khớp" : "Sai");
                if (!khopNDN)
                {
                    // Ngày dư nợ sai kéo theo sai toàn bộ số liệu dư nợ → tô đỏ nổi bật
                    dgv.Rows[rowIndexNDN].DefaultCellStyle.BackColor = Color.Red;
                    dgv.Rows[rowIndexNDN].DefaultCellStyle.ForeColor = Color.White;
                    dgv.Rows[rowIndexNDN].DefaultCellStyle.SelectionBackColor = Color.DarkRed;
                    dgv.Rows[rowIndexNDN].DefaultCellStyle.SelectionForeColor = Color.White;
                    dgv.Rows[rowIndexNDN].DefaultCellStyle.Font = new Font(dgv.Font, FontStyle.Bold);
                }
            }
        }

        // ---------- Từng khoản vay (theo HĐTD)
        protected virtual void SoSanhKhoanVay(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            // Chỉ so sánh các trường theo HĐTD
            for (int i = 0; i < word.Loans.Count; i++)
            {
                var wordLoan = word.Loans[i];
                var prefix = $"Khoản {i + 1}";
                var excelLoan = excel.Loans?.FirstOrDefault(l =>
                    !string.IsNullOrEmpty(l.SoHDTD) &&
                    string.Equals(l.SoHDTD.Trim(), wordLoan.SoHDTD?.Trim(), StringComparison.OrdinalIgnoreCase));

                if (excelLoan != null)
                {
                    CompareField(dgv, fileName, $"{prefix} - HĐTD", wordLoan.SoHDTD, excelLoan.SoHDTD);
                }
                else if (!string.IsNullOrEmpty(wordLoan.SoHDTD) &&
                         (excelLoan = FindLoanByHdtdBase(excel.Loans, wordLoan.SoHDTD)) != null)
                {
                    // "202025563522/0" (Excel) và "202025563522/01" (Word): cùng số HĐTD, khác hậu tố
                    var rowHD = dgv.Rows.Add(fileName, $"{prefix} - HĐTD", wordLoan.SoHDTD,
                        $"{excelLoan.SoHDTD} (cùng số HĐTD, khác hậu tố)", "Info");
                    dgv.Rows[rowHD].DefaultCellStyle.BackColor = Color.LightGreen;
                }
                else if (word.Loans.Count == 1 && excel.LoanTheoMaKH != null)
                {
                    // Excel thiếu COMMITMENT_ID: Word chỉ 1 HĐTD → so với tổng nợ vay (trừ thẻ) theo mã KH
                    excelLoan = excel.LoanTheoMaKH;
                    var rowHD = dgv.Rows.Add(fileName, $"{prefix} - HĐTD", wordLoan.SoHDTD,
                        "(Thiếu COMMITMENT_ID – tính theo mã KH)", "Info");
                    dgv.Rows[rowHD].DefaultCellStyle.BackColor = Color.LightGreen;
                }

                if (excelLoan == null)
                {
                    CompareField(dgv, fileName, $"{prefix} - HĐTD", wordLoan.SoHDTD, "(Không có trong Excel)");
                    CompareField(dgv, fileName, $"{prefix} - Ngày ký", wordLoan.NgayKy, "");
                    CompareField(dgv, fileName, $"{prefix} - Số tiền GN", wordLoan.SoTienGiaiNganText, "");
                    CompareField(dgv, fileName, $"{prefix} - Lãi suất", wordLoan.LaiSuat, "");
                    CompareField(dgv, fileName, $"{prefix} - Thời hạn", wordLoan.ThoiHan, "");
                    CompareField(dgv, fileName, $"{prefix} - Mục đích", wordLoan.MucDich, "");
                    CompareField(dgv, fileName, $"{prefix} - Ngày QH", wordLoan.NgayQuaHan, "");
                    CompareField(dgv, fileName, $"{prefix} - Nhóm nợ", wordLoan.NhomNo, excel.NhomNo);
                    CompareField(dgv, fileName, $"{prefix} - Tình trạng", wordLoan.TinhTrangNo, "");
                    CompareField(dgv, fileName, $"{prefix} - DPRR đã trích", wordLoan.DPRR_DaTrichText, "");
                    CompareField(dgv, fileName, $"{prefix} - Nợ gốc", wordLoan.NoGocText, excelLoan?.NoGoc.ToString("N0") ?? "");
                    CompareField(dgv, fileName, $"{prefix} - Lãi trong hạn", wordLoan.LaiTrongHanText, excelLoan?.LaiTrongHan.ToString("N0") ?? "");
                    CompareField(dgv, fileName, $"{prefix} - Lãi quá hạn", wordLoan.LaiQuaHanText, excelLoan?.LaiQuaHan.ToString("N0") ?? "");
                    CompareField(dgv, fileName, $"{prefix} - Tổng dư nợ KV", wordLoan.TongDuNoKhoanVayText, "");
                    //CompareField(dgv, fileName, $"{prefix} - Ngày dư nợ", wordLoan.NgayDuNo, "");
                    //CompareField(dgv, fileName, $"{prefix} - Nợ phải TT", wordLoan.NoPhaiThanhToanText, "");
                    //CompareField(dgv, fileName, $"{prefix} - Nợ gốc", wordLoan.NoGocText, "");
                    //CompareField(dgv, fileName, $"{prefix} - Lãi trong hạn", wordLoan.LaiTrongHanText, "");
                    //CompareField(dgv, fileName, $"{prefix} - Lãi quá hạn", wordLoan.LaiQuaHanText, "");
                    //CompareField(dgv, fileName, $"{prefix} - LPG Tổng", wordLoan.LaiPhatGoc_TongText, "");
                    //CompareField(dgv, fileName, $"{prefix} - LPG 100%", wordLoan.LaiPhatGoc_100.ToString("N0"), "");
                    //CompareField(dgv, fileName, $"{prefix} - LPG 50%", wordLoan.LaiPhatGoc_50.ToString("N0"), "");
                    //CompareField(dgv, fileName, $"{prefix} - Lãi phạt lãi", wordLoan.LaiPhatLaiText, "");
                    //CompareField(dgv, fileName, $"{prefix} - TTD Tổng", wordLoan.TheTinDung_Tong.ToString("N0"), "");
                    //CompareField(dgv, fileName, $"{prefix} - TTD Nợ gốc", wordLoan.TheTinDung_NoGoc.ToString("N0"), "");
                    //CompareField(dgv, fileName, $"{prefix} - TTD Lãi phí", wordLoan.TheTinDung_LaiPhi.ToString("N0"), "");
                }
                else
                {
                    CompareField(dgv, fileName, $"{prefix} - Ngày ký", wordLoan.NgayKy, excelLoan.NgayKy);
                    CompareField(dgv, fileName, $"{prefix} - Số tiền GN", wordLoan.SoTienGiaiNganText, excelLoan.SoTienGiaiNgan.ToString("N0"));
                    CompareLaiSuat(dgv, fileName, $"{prefix} - Lãi suất", wordLoan.LaiSuat, excelLoan.LaiSuat);
                    CompareField(dgv, fileName, $"{prefix} - Thời hạn", wordLoan.ThoiHan, excelLoan.ThoiHan);
                    CompareField(dgv, fileName, $"{prefix} - Mục đích", wordLoan.MucDich, excelLoan.MucDich);
                    CompareField(dgv, fileName, $"{prefix} - Ngày QH", wordLoan.NgayQuaHan, excelLoan.NgayQuaHan);
                    CompareField(dgv, fileName, $"{prefix} - Nhóm nợ", wordLoan.NhomNo, excel.NhomNo);
                    CompareField(dgv, fileName, $"{prefix} - Tình trạng", wordLoan.TinhTrangNo, excelLoan.TinhTrangNo);
                    CompareField(dgv, fileName, $"{prefix} - DPRR đã trích", wordLoan.DPRR_DaTrichText, excelLoan.DPRR_DaTrich.ToString("N0"));
                    // Trong vòng lặp loan, thêm sau các trường khác:
                    CompareField(dgv, fileName, $"{prefix} - Nợ gốc", wordLoan.NoGocText, excelLoan?.NoGoc.ToString("N0") ?? "");
                    CompareField(dgv, fileName, $"{prefix} - Lãi trong hạn", wordLoan.LaiTrongHanText, excelLoan?.LaiTrongHan.ToString("N0") ?? "");
                    CompareField(dgv, fileName, $"{prefix} - Lãi quá hạn", wordLoan.LaiQuaHanText, excelLoan?.LaiQuaHan.ToString("N0") ?? "");
                    // Trong vòng lặp loan, sửa dòng Tổng dư nợ KV:
                    var tongDuNoExcel = (excelLoan?.NoGoc ?? 0) + (excelLoan?.LaiTrongHan ?? 0) + (excelLoan?.LaiQuaHan ?? 0);
                    CompareField(dgv, fileName, $"{prefix} - Tổng dư nợ KV", wordLoan.TongDuNoKhoanVayText, tongDuNoExcel.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - Ngày dư nợ", wordLoan.NgayDuNo, excelLoan.NgayDuNo);
                    //CompareField(dgv, fileName, $"{prefix} - Nợ phải TT", wordLoan.NoPhaiThanhToanText, excelLoan.NoPhaiThanhToan.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - Nợ gốc", wordLoan.NoGocText, excelLoan.NoGoc.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - Lãi trong hạn", wordLoan.LaiTrongHanText, excelLoan.LaiTrongHan.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - Lãi quá hạn", wordLoan.LaiQuaHanText, excelLoan.LaiQuaHan.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - LPG Tổng", wordLoan.LaiPhatGoc_TongText, excelLoan.LaiPhatGoc_Tong.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - LPG 100%", wordLoan.LaiPhatGoc_100.ToString("N0"), excelLoan.LaiPhatGoc_100.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - LPG 50%", wordLoan.LaiPhatGoc_50.ToString("N0"), excelLoan.LaiPhatGoc_50.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - Lãi phạt lãi", wordLoan.LaiPhatLaiText, excelLoan.LaiPhatLai.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - TTD Tổng", wordLoan.TheTinDung_Tong.ToString("N0"), excelLoan.TheTinDung_Tong.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - TTD Nợ gốc", wordLoan.TheTinDung_NoGoc.ToString("N0"), excelLoan.TheTinDung_NoGoc.ToString("N0"));
                    //CompareField(dgv, fileName, $"{prefix} - TTD Lãi phí", wordLoan.TheTinDung_LaiPhi.ToString("N0"), excelLoan.TheTinDung_LaiPhi.ToString("N0"));
                }
            }
        }

        // ---------- Thẻ tín dụng + tổng nghĩa vụ nợ
        protected virtual void SoSanhTheVaTongNghiaVu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            // So sánh thẻ tín dụng (Word ↔ Excel) — DN và CN
            CompareTheTinDungFields(dgv, fileName, word, excel);
            CompareField(dgv, fileName, "Tổng nghĩa vụ nợ của KH", word.TongDuNo.ToString("N0"), excel.TongDuNo.ToString("N0"));
        }

        // ---------- Tài sản bảo đảm (thửa số / địa chỉ / STT), dư nợ (nghĩa vụ) theo TSBĐ
        protected virtual void SoSanhTSBD(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            var excelTsbdPool = excel.TSBDs?.ToList() ?? new List<TSBDData>();
            foreach (var wordTSBD in word.TSBDs)
            {
                var thuaSoWord = ExtractThuaSo(wordTSBD.MoTa);
                var chuTSWord = ExtractChuTS(wordTSBD.MoTa);
                var tsbdIndex = word.TSBDs.IndexOf(wordTSBD);

                TSBDData? excelTSBD = null;

                if (!string.IsNullOrEmpty(thuaSoWord))
                {
                    excelTSBD = excelTsbdPool.FirstOrDefault(t => MatchThuaSo(thuaSoWord, ExtractThuaSo(t.MoTa)));
                }

                if (excelTSBD == null && !string.IsNullOrEmpty(wordTSBD.MoTa))
                {
                    excelTSBD = excelTsbdPool.FirstOrDefault(t =>
                    {
                        if (!string.IsNullOrEmpty(t.DiaChiBDS) && t.DiaChiBDS != "-")
                            return MatchAddress(wordTSBD.MoTa, t.DiaChiBDS);
                        if (!string.IsNullOrEmpty(t.MoTa))
                            return MatchAddress(wordTSBD.MoTa, t.MoTa);
                        return false;
                    });
                }

                // Fallback theo thứ tự STT (DN thường khớp theo TS1/TS2)
                if (excelTSBD == null && tsbdIndex >= 0 && tsbdIndex < excelTsbdPool.Count)
                    excelTSBD = excelTsbdPool[tsbdIndex];

                if (excelTSBD != null)
                    excelTsbdPool.Remove(excelTSBD);

                var prefix = !string.IsNullOrEmpty(thuaSoWord)
                    ? $"Thửa {thuaSoWord}"
                    : $"TSBĐ {tsbdIndex + 1}";

                if (excelTSBD == null)
                {
                    CompareField(dgv, fileName, $"{prefix} - Mô tả", wordTSBD.MoTa, "(Không có)");
                    CompareField(dgv, fileName, $"{prefix} - Chủ TS", chuTSWord, "");
                    CompareField(dgv, fileName, $"{prefix} - ĐG cho vay", wordTSBD.DinhGiaChoVay.ToString("N0"), "");
                    SoSanhNghiaVuKhongCoExcel(dgv, fileName, prefix, wordTSBD);
                }
                else
                {
                    var chuTSWordNorm = NormalizeChuTS(chuTSWord);
                    var chuTSExcelNorm = NormalizeChuTS(excelTSBD.ChuTS);
                    var khop = chuTSWordNorm == chuTSExcelNorm ? "Khớp" : "Sai";

                    CompareField(dgv, fileName, $"{prefix} - Mô tả", wordTSBD.MoTa, excelTSBD.MoTa);
                    dgv.Rows.Add(fileName, $"{prefix} - Chủ TS", chuTSWord, excelTSBD.ChuTS, khop);
                    CompareField(dgv, fileName, $"{prefix} - ĐG cho vay", wordTSBD.DinhGiaChoVay.ToString("N0"), excelTSBD.DinhGiaChoVay.ToString("N0"));

                    string excelNvGoc = "";
                    string excelNvLth = "";
                    string excelNvLqh = "";
                    string excelNvTong = "";

                    if (!string.IsNullOrEmpty(excelTSBD.MaCoreT24) && !string.IsNullOrEmpty(Ctx.KhoanNoFile))
                    {
                        var ldIds = Ctx.HdvayData
                            .Where(h => h.CollateralId == excelTSBD.MaCoreT24 && h.CustomerCde == excel.MaKH)
                            .Select(h => h.LdId.Replace("PD", "").Replace("LD", ""))
                            .Distinct()
                            .ToList();

                        if (ldIds.Count > 0)
                        {
                            var (noGoc, laiTH, laiQH) = Ctx.ExcelService.TinhDuNoTheoLD(Ctx.KhoanNoFile, excel.MaKH, ldIds);
                            excelNvGoc = noGoc.ToString("N0");
                            excelNvLth = laiTH.ToString("N0");
                            excelNvLqh = laiQH.ToString("N0");
                            excelNvTong = (noGoc + laiTH + laiQH).ToString("N0");
                        }
                        else
                        {
                            excelNvGoc = "(Không tìm thấy LD)";
                        }
                    }
                    else if (excelTSBD.NghiaVu_Tong > 0 || excelTSBD.NghiaVu_NoGoc > 0)
                    {
                        excelNvGoc = excelTSBD.NghiaVu_NoGoc.ToString("N0");
                        excelNvLth = excelTSBD.NghiaVu_LaiTrongHan.ToString("N0");
                        excelNvLqh = excelTSBD.NghiaVu_LaiQuaHan.ToString("N0");
                        excelNvTong = excelTSBD.NghiaVu_Tong.ToString("N0");
                    }

                    SoSanhNghiaVu(dgv, fileName, prefix, wordTSBD, excelNvGoc, excelNvLth, excelNvLqh, excelNvTong);
                }
            }

            CompareField(dgv, fileName, "Tổng cộng - ĐG cho vay", word.TSBD_TongCong.ToString("N0"), excel.TSBD_TongCong.ToString("N0"));
            SoSanhTongCongNghiaVu(dgv, fileName, word, excel);
        }

        /// <summary>Dòng nghĩa vụ của một TSBĐ khi không tìm thấy TSBĐ tương ứng trong Excel.</summary>
        protected virtual void SoSanhNghiaVuKhongCoExcel(DataGridView dgv, string fileName, string prefix, TSBDData wordTSBD)
        {
            CompareField(dgv, fileName, $"{prefix} - NV Nợ gốc", wordTSBD.NghiaVu_NoGoc.ToString("N0"), "");
            CompareField(dgv, fileName, $"{prefix} - NV Lãi TH", wordTSBD.NghiaVu_LaiTrongHan.ToString("N0"), "");
            CompareField(dgv, fileName, $"{prefix} - NV Lãi QH", wordTSBD.NghiaVu_LaiQuaHan.ToString("N0"), "");
            CompareField(dgv, fileName, $"{prefix} - NV Tổng", wordTSBD.NghiaVu_Tong.ToString("N0"), "");
        }

        /// <summary>Dòng nghĩa vụ của một TSBĐ khi đã khớp TSBĐ trong Excel.</summary>
        protected virtual void SoSanhNghiaVu(DataGridView dgv, string fileName, string prefix, TSBDData wordTSBD,
            string excelNvGoc, string excelNvLth, string excelNvLqh, string excelNvTong)
        {
            CompareField(dgv, fileName, $"{prefix} - NV Nợ gốc", wordTSBD.NghiaVu_NoGoc.ToString("N0"), excelNvGoc);
            CompareField(dgv, fileName, $"{prefix} - NV Lãi TH", wordTSBD.NghiaVu_LaiTrongHan.ToString("N0"), excelNvLth);
            CompareField(dgv, fileName, $"{prefix} - NV Lãi QH", wordTSBD.NghiaVu_LaiQuaHan.ToString("N0"), excelNvLqh);
            CompareField(dgv, fileName, $"{prefix} - NV Tổng", wordTSBD.NghiaVu_Tong.ToString("N0"), excelNvTong);
        }

        /// <summary>Dòng "Tổng cộng" nghĩa vụ của bảng TSBĐ.</summary>
        protected virtual void SoSanhTongCongNghiaVu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            if (word.HasTSBD_TongCongNghiaVu)
                CompareTSBDTongCongNghiaVu(dgv, fileName, word, excel);
        }

        // ---------- Bảng đề xuất DN / cột "Số liệu theo hệ thống" (chỉ chạy khi tờ trình có các bảng này)
        protected virtual void SoSanhBangDeXuatVaHeThong(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            // Bảng đề xuất DN (Khoản mục / Tổng nghĩa vụ) — Excel dựng từ dư nợ
            if (word.DeXuats != null && word.DeXuats.Count > 0 && excel != null)
            {
                PopulateExcelDeXuatDoanhNghiep(excel);
                var excelPool = excel.DeXuats.ToList();
                foreach (var wordDX in word.DeXuats)
                {
                    var key = NormalizeDeXuatLabel(wordDX.KhoanMuc);
                    if (key.StartsWith("tên kh")) continue;

                    var excelDX = excelPool.FirstOrDefault(d =>
                        NormalizeDeXuatLabel(d.KhoanMuc) == key);
                    if (excelDX != null)
                        excelPool.Remove(excelDX);

                    CompareField(dgv, fileName, wordDX.KhoanMuc,
                        wordDX.TongNghiaVu.ToString("N0"),
                        excelDX != null ? excelDX.TongNghiaVu.ToString("N0") : "");
                }
            }

            // BM06: cột "Số liệu theo hệ thống" so với dư nợ Excel (cùng công thức khi tạo tờ trình)
            if (word.HasHeThongTable)
            {
                var htLoans = excel.Loans?
                    .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
                    .ToList() ?? new List<LoanData>();
                var htNoGoc = htLoans.Sum(l => l.NoGoc);
                var htLaiTH = htLoans.Sum(l => l.LaiTrongHan);
                var htLaiQH = htLoans.Sum(l => l.LaiQuaHan);
                var htThe = excel.TheTinDung_Tong;

                CompareField(dgv, fileName, "Nợ gốc (Hệ thống)", word.HeThong_NoGoc.ToString("N0"), htNoGoc.ToString("N0"));
                CompareField(dgv, fileName, "Lãi trong hạn (Hệ thống)", word.HeThong_LaiTrongHan.ToString("N0"), htLaiTH.ToString("N0"));
                CompareField(dgv, fileName, "Lãi quá hạn (Hệ thống)", word.HeThong_LaiQuaHan.ToString("N0"), htLaiQH.ToString("N0"));
                CompareField(dgv, fileName, "Thẻ tín dụng (Hệ thống)", word.HeThong_TheTinDung.ToString("N0"), htThe.ToString("N0"));
                CompareField(dgv, fileName, "Tổng số (Hệ thống)", word.HeThong_TongSo.ToString("N0"),
                    (htNoGoc + htLaiTH + htLaiQH + htThe).ToString("N0"));
            }
        }

        /// <summary>Phần riêng của từng mẫu (cuối cùng). Mặc định chỉ kiểm tra tính nhất quán.</summary>
        protected virtual void SoSanhPhanRieng(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            CheckConsistency(dgv, fileName, word);
        }
    }
}
