using System.Drawing;
using System.Text.RegularExpressions;
using static KiemTraToTrinh.Services.SoSanh.VanBanSoSanh;

namespace KiemTraToTrinh.Services.SoSanh
{
    public abstract partial class SoSanhToTrinh
    {
        protected void CompareField(DataGridView dgv, string file, string truong, string wordVal, string excelVal)
        {
            wordVal = wordVal?.Trim() ?? "";
            excelVal = excelVal?.Trim() ?? "";

            bool khop;
            if (string.IsNullOrEmpty(wordVal) && string.IsNullOrEmpty(excelVal))
                khop = true;
            else if (string.IsNullOrEmpty(wordVal) || string.IsNullOrEmpty(excelVal))
                khop = false;
            else
            {
                var wordNum = Regex.Replace(wordVal, @"[^\d]", "");
                var excelNum = Regex.Replace(excelVal, @"[^\d]", "");

                if (!string.IsNullOrEmpty(wordNum) && !string.IsNullOrEmpty(excelNum) &&
                    long.TryParse(wordNum, out var wNum) && long.TryParse(excelNum, out var eNum))
                {
                    bool numEqual = wNum == eNum;
                    bool formatValid = IsValidNumberFormat(wordVal);
                    khop = numEqual && formatValid;
                }
                else
                {
                    var wordNorm = RemoveDiacritics(wordVal).ToLower();
                    var excelNorm = RemoveDiacritics(excelVal).ToLower();
                    khop = wordNorm.Equals(excelNorm) || wordNorm.Contains(excelNorm) || excelNorm.Contains(wordNorm);
                }
            }

            var row = dgv.Rows.Add(file, truong, wordVal, excelVal, khop ? "Khớp" : "Sai");
            if (!khop)
                dgv.Rows[row].DefaultCellStyle.BackColor = Color.LightYellow;
        }

        protected void CompareLaiSuat(DataGridView dgv, string file, string truong, string wordVal, string excelVal)
        {
            static List<decimal> Rates(string? s) => Regex.Matches(s ?? "", @"\d+(?:[.,]\d+)?")
                .Select(m => decimal.TryParse(m.Value.Replace(',', '.'), System.Globalization.NumberStyles.Number,
                    System.Globalization.CultureInfo.InvariantCulture, out var v) ? v : -1)
                .Where(v => v >= 0).ToList();
            var w = Rates(wordVal);
            var e = Rates(excelVal);
            if (w.Count > 0 && e.Count > 0 && e.All(x => w.Contains(x)))
            {
                dgv.Rows.Add(file, truong, wordVal?.Trim() ?? "", excelVal?.Trim() ?? "", "Khớp");
                return;
            }
            CompareField(dgv, file, truong, wordVal, excelVal);
        }

        protected void CheckConsistency(DataGridView dgv, string fileName, CustomerData word)
        {
            if (!string.IsNullOrEmpty(word.ChiNhanh) && !string.IsNullOrEmpty(word.TenKH))
            {
                if (word.ChiNhanh.Contains(word.TenKH))
                {
                    var rowIndex = dgv.Rows.Add(fileName, "⚠️ Cảnh báo", "Chi nhánh có thể bị lấy sai (chứa tên KH)", "", "Cần kiểm tra");
                    dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.Orange;
                }
            }
        }

        protected void CompareTheTinDungFields(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            var wordCards = word.TheTinDungs ?? new List<TheTinDungData>();
            var excelCards = excel.TheTinDungs?.ToList() ?? new List<TheTinDungData>();

            bool IsOwnCard(TheTinDungData t) =>
                string.IsNullOrEmpty(t.MaKHChuThe) || t.MaKHChuThe.Equals(excel.MaKH, StringComparison.OrdinalIgnoreCase);

            // Word ghi "Thẻ tín dụng doanh nghiệp" = tổng các thẻ của DN → gộp thẻ DN trong Excel thành 1
            bool wordHasDnCard = wordCards.Any(t => IsDnCardLabel(t.SoHopDong));
            var ownCards = excelCards.Where(IsOwnCard).ToList();
            TheTinDungData? dnGop = null;
            if (wordHasDnCard && ownCards.Count > 0)
            {
                dnGop = new TheTinDungData
                {
                    SoHopDong = string.Join(" + ", ownCards.Select(t => t.SoHopDong)),
                    MaKHChuThe = excel.MaKH,
                    NoGoc = ownCards.Sum(t => t.NoGoc),
                    LaiPhi = ownCards.Sum(t => t.LaiPhi),
                    Tong = ownCards.Sum(t => t.Tong > 0 ? t.Tong : t.NoGoc + t.LaiPhi)
                };
                excelCards = new List<TheTinDungData> { dnGop }.Concat(excelCards.Where(t => !IsOwnCard(t))).ToList();
            }

            var usedExcel = new HashSet<int>();

            for (int i = 0; i < wordCards.Count; i++)
            {
                var the = wordCards[i];
                var prefix = $"Thẻ {i + 1}";

                int exIdx = -1;
                if (dnGop != null && IsDnCardLabel(the.SoHopDong) && !usedExcel.Contains(0))
                    exIdx = 0;
                if (exIdx < 0 && !string.IsNullOrWhiteSpace(the.SoHopDong))
                    exIdx = excelCards.FindIndex(t => t.SoHopDong == the.SoHopDong);
                // "Thẻ tín dụng của bà <tên KH>" → thẻ của chính KH
                if (exIdx < 0 && !string.IsNullOrWhiteSpace(excel.TenKH) &&
                    RemoveDiacriticsStatic(the.SoHopDong ?? "").ToLower().Contains(RemoveDiacriticsStatic(excel.TenKH).ToLower().Trim()))
                {
                    for (int j = 0; j < excelCards.Count; j++)
                        if (!usedExcel.Contains(j) && IsOwnCard(excelCards[j])) { exIdx = j; break; }
                }
                if (exIdx < 0 && IsPersonalCardLabel(the.SoHopDong))
                {
                    // "Thẻ tín dụng cá nhân ông…" → thẻ của người liên quan / vợ chồng
                    for (int j = 0; j < excelCards.Count; j++)
                        if (!usedExcel.Contains(j) && !IsOwnCard(excelCards[j])) { exIdx = j; break; }
                }
                if (exIdx < 0)
                {
                    for (int j = 0; j < excelCards.Count; j++)
                    {
                        if (!usedExcel.Contains(j))
                        {
                            exIdx = j;
                            break;
                        }
                    }
                }

                TheTinDungData? ex = exIdx >= 0 ? excelCards[exIdx] : null;
                if (exIdx >= 0) usedExcel.Add(exIdx);

                var wordTong = the.Tong > 0 ? the.Tong : the.NoGoc + the.LaiPhi;
                var wordTongText = !string.IsNullOrWhiteSpace(the.TongText)
                    ? the.TongText
                    : wordTong.ToString("N0");
                var excelTong = ex == null ? "" : (ex.Tong > 0 ? ex.Tong : ex.NoGoc + ex.LaiPhi).ToString("N0");

                // Word ghi tên loại thẻ thay vì số thẻ → không so số HĐ, chỉ hiển thị
                if (ex != null && !Regex.IsMatch(the.SoHopDong ?? "", @"\d{6,}"))
                {
                    var note = ex == dnGop ? $"{ex.SoHopDong} (gộp {ownCards.Count} thẻ DN)" : ex.SoHopDong;
                    if (!string.IsNullOrEmpty(ex.MaKHChuThe) && !IsOwnCard(ex))
                        note += $" – mã KH {ex.MaKHChuThe}";
                    var rowSo = dgv.Rows.Add(fileName, $"{prefix} - Số HĐ", the.SoHopDong ?? "", note, "Info");
                    dgv.Rows[rowSo].DefaultCellStyle.BackColor = Color.LightGreen;
                }
                else
                    CompareField(dgv, fileName, $"{prefix} - Số HĐ", the.SoHopDong ?? "", ex?.SoHopDong ?? "");
                CompareField(dgv, fileName, $"{prefix} - Nợ gốc", the.NoGoc.ToString("N0"), ex?.NoGoc.ToString("N0") ?? "");
                CompareField(dgv, fileName, $"{prefix} - Lãi phí", the.LaiPhi.ToString("N0"), ex?.LaiPhi.ToString("N0") ?? "");
                CompareField(dgv, fileName, $"{prefix} - Tổng", wordTongText, excelTong);
            }

            // Thẻ có trong Excel nhưng Word không có
            for (int i = 0; i < excelCards.Count; i++)
            {
                if (usedExcel.Contains(i)) continue;
                var ex = excelCards[i];
                var prefix = $"Thẻ Excel {i + 1}";
                var excelTong = (ex.Tong > 0 ? ex.Tong : ex.NoGoc + ex.LaiPhi).ToString("N0");
                CompareField(dgv, fileName, $"{prefix} - Số HĐ", "(Không có trong Word)", ex.SoHopDong ?? "");
                CompareField(dgv, fileName, $"{prefix} - Nợ gốc", "", ex.NoGoc.ToString("N0"));
                CompareField(dgv, fileName, $"{prefix} - Lãi phí", "", ex.LaiPhi.ToString("N0"));
                CompareField(dgv, fileName, $"{prefix} - Tổng", "", excelTong);
            }
        }

        /// <summary>
        /// Dòng Tổng cộng nghĩa vụ TSBĐ: Excel = cộng nghĩa vụ từng TS (theo LD gắn TSBĐ),
        /// không cộng thẻ tín dụng — cùng cách tạo tờ trình mẫu 01/06/07.
        /// </summary>
        protected void CompareTSBDTongCongNghiaVu(DataGridView dgv, string fileName, CustomerData word, CustomerData excel)
        {
            var (excelGoc, excelLth, excelLqh) = TinhTongNghiaVuTsbdExcel(excel);

            // Chỉ ghi "làm tròn trđ" khi bảng Word thật sự ĐVT triệu đồng (HasTrieuDongUnit).
            // Mẫu 01/06/07 ghi đồng nguyên — lệch số lẻ từ công thức lãi Excel (PE×2/3) → vẫn "Khớp".
            bool bangTrieuDong = word.TSBD_TrieuDong;
            decimal tolerance = bangTrieuDong ? 1_000_000m : 0m;
            var items = new (string Label, decimal Word, decimal Excel)[]
            {
                ("Tổng cộng - Nợ gốc", word.TSBD_TongCong_NoGoc, excelGoc),
                ("Tổng cộng - Lãi trong hạn", word.TSBD_TongCong_LaiTrongHan, excelLth),
                ("Tổng cộng - Lãi quá hạn", word.TSBD_TongCong_LaiQuaHan, excelLqh),
                ("Tổng cộng - Tổng", word.TSBD_TongCong_Tong, excelGoc + excelLth + excelLqh),
            };

            foreach (var (label, rawW, rawE) in items)
            {
                var w = Math.Round(rawW, 0, MidpointRounding.AwayFromZero);
                var e = Math.Round(rawE, 0, MidpointRounding.AwayFromZero);
                var diff = Math.Abs(w - e);
                bool exact = diff == 0;
                bool khop = exact || (bangTrieuDong && diff < tolerance);
                var ketQua = !khop ? "Sai"
                    : (exact || !bangTrieuDong ? "Khớp" : "Khớp (làm tròn trđ)");
                var row = dgv.Rows.Add(fileName, label, w.ToString("N0"), e.ToString("N0"), ketQua);
                if (!khop)
                    dgv.Rows[row].DefaultCellStyle.BackColor = Color.LightYellow;
            }
        }

        /// <summary>Cộng nghĩa vụ từng TSBĐ Excel (LD theo MaCoreT24; không gồm thẻ).</summary>
        protected (decimal NoGoc, decimal LaiTH, decimal LaiQH) TinhTongNghiaVuTsbdExcel(CustomerData excel)
        {
            decimal goc = 0, lth = 0, lqh = 0;
            foreach (var ts in excel.TSBDs ?? new List<TSBDData>())
            {
                if (!string.IsNullOrEmpty(ts.MaCoreT24) && !string.IsNullOrEmpty(Ctx.KhoanNoFile))
                {
                    var ldIds = Ctx.HdvayData
                        .Where(h => h.CollateralId == ts.MaCoreT24 && h.CustomerCde == excel.MaKH)
                        .Select(h => h.LdId.Replace("PD", "").Replace("LD", ""))
                        .Distinct()
                        .ToList();
                    if (ldIds.Count > 0)
                    {
                        var (ng, th, qh) = Ctx.ExcelService.TinhDuNoTheoLD(Ctx.KhoanNoFile, excel.MaKH, ldIds);
                        goc += ng;
                        lth += th;
                        lqh += qh;
                        continue;
                    }
                }

                goc += ts.NghiaVu_NoGoc;
                lth += ts.NghiaVu_LaiTrongHan;
                lqh += ts.NghiaVu_LaiQuaHan;
            }

            return (goc, lth, lqh);
        }

        /// <summary>
        /// Dựng bảng đề xuất DN từ dư nợ Excel (cùng công thức FillDeXuatDoanhNghiepTable).
        /// </summary>
        protected static void PopulateExcelDeXuatDoanhNghiep(CustomerData excel)
        {
            var loans = excel.Loans?
                .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
                .ToList() ?? new List<LoanData>();

            var noGoc = loans.Sum(l => l.NoGoc);
            var laiTH = loans.Sum(l => l.LaiTrongHan);
            var laiQH = loans.Sum(l => l.LaiQuaHan);
            var khoanVay = noGoc + laiTH + laiQH;

            var theTong = excel.TheTinDung_Tong;
            var theNoGoc = excel.TheTinDung_NoGoc > 0 ? excel.TheTinDung_NoGoc : theTong;
            var theLaiPhi = excel.TheTinDung_LaiPhi;
            if (theLaiPhi == 0 && theTong > theNoGoc)
                theLaiPhi = theTong - theNoGoc;

            excel.DeXuats = new List<DeXuatData>
            {
                new() { KhoanMuc = "Khoản vay:", TongNghiaVu = khoanVay },
                new() { KhoanMuc = "Nợ gốc", TongNghiaVu = noGoc },
                new() { KhoanMuc = "Lãi trong hạn (LTH)", TongNghiaVu = laiTH },
                new() { KhoanMuc = "Lãi quá hạn (LQH)", TongNghiaVu = laiQH },
                new() { KhoanMuc = "Thẻ tín dụng:", TongNghiaVu = theTong },
                new() { KhoanMuc = "Nợ gốc", TongNghiaVu = theNoGoc },
                new() { KhoanMuc = "Nợ lãi, phí thuế", TongNghiaVu = theLaiPhi },
                new() { KhoanMuc = "Tổng nợ gốc", TongNghiaVu = noGoc + theNoGoc },
                new() { KhoanMuc = "Tổng lãi trong hạn", TongNghiaVu = laiTH + theLaiPhi },
                new() { KhoanMuc = "Tổng lãi quá hạn", TongNghiaVu = laiQH },
                new() { KhoanMuc = "Tổng", TongNghiaVu = khoanVay + theTong },
            };
        }
    }
}
