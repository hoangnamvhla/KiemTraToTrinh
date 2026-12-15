using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>Một khách hàng trên tờ trình đã duyệt + dữ liệu Excel tương ứng.</summary>
public class BaoCaoKhachHang
{
    public CustomerData Word { get; set; } = new();
    public CustomerData? Excel { get; set; }
    public string PhuongAn { get; set; } = "";
    public List<(LoanData Word, LoanData? Excel)> Loans { get; set; } = new();
}

/// <summary>
/// Xuất báo cáo theo mẫu "Theo dõi tờ trình SBA.xlsx": mỗi khoản vay một dòng,
/// thông tin KH / thẻ / đề xuất gộp ô theo khách hàng. Số liệu ưu tiên tờ trình, thiếu thì lấy Excel;
/// IN, PE, PS, Dự thu chỉ có ở file Khoản nợ.
/// </summary>
public static class BaoCaoService
{
    private const int FirstDataRow = 3;
    private const int LastColumn = 43; // AQ

    // Cột gộp theo khách hàng: A–I (thông tin KH), AB–AQ (thẻ, tổng nghĩa vụ, đề xuất, QTCL)
    private static readonly int[] MergeColumns =
        Enumerable.Range(1, 9).Concat(Enumerable.Range(28, LastColumn - 27)).ToArray();

    /// <param name="boCotToTrinh">true: bỏ các cột thông tin tờ trình / đề xuất / QTCL (dùng cho xuất Excel ở tab Tìm kiếm KH).</param>
    public static void Export(string templatePath, string outputPath, List<BaoCaoKhachHang> items, bool boCotToTrinh = false)
    {
        using var wb = new XLWorkbook(templatePath);
        var ws = wb.Worksheet(1);

        foreach (var m in ws.MergedRanges.Where(m => m.RangeAddress.LastAddress.RowNumber >= FirstDataRow).ToList())
            m.Unmerge();
        var lastUsed = ws.LastRowUsed()?.RowNumber() ?? FirstDataRow - 1;
        if (lastUsed >= FirstDataRow)
            ws.Rows(FirstDataRow, lastUsed).Delete();

        int row = FirstDataRow;
        foreach (var item in items)
        {
            var w = item.Word;
            var x = item.Excel;
            var loans = item.Loans.Count > 0 ? item.Loans : new List<(LoanData, LoanData?)> { (new LoanData(), null) };
            int start = row;

            // Thông tin KH
            Set(ws, row, 1, First(w.MaKH, x?.MaKH));
            Set(ws, row, 2, First(w.TenKH, x?.TenKH));
            Set(ws, row, 3, w.SoToTrinh);
            Set(ws, row, 4, First(w.TenBoPhan, x?.TenBoPhan));
            Set(ws, row, 5, First(w.CCCD_MST, x?.CCCD_MST));
            Set(ws, row, 6, First(w.NamSinh_ThanhLap, x?.NamSinh_ThanhLap));
            Set(ws, row, 7, First(w.DiaChi, x?.DiaChi));
            var (tenVC, namVC) = TachVoChong(w, x);
            Set(ws, row, 8, tenVC);
            Set(ws, row, 9, namVC);

            decimal tongKhoanVay = 0;
            foreach (var (wl, xl) in loans)
            {
                Set(ws, row, 10, First(wl.SoHDTD, xl?.SoHDTD));
                Set(ws, row, 11, First(wl.NgayKy, xl?.NgayKy));
                SetNum(ws, row, 12, Num(wl.SoTienGiaiNgan, wl.SoTienGiaiNganText, xl?.SoTienGiaiNgan));
                Set(ws, row, 13, First(wl.LaiSuat, xl?.LaiSuat));
                Set(ws, row, 14, First(wl.ThoiHan, xl?.ThoiHan));
                Set(ws, row, 15, First(wl.MucDich, xl?.MucDich));
                var soNgay = First(SoNgayQuaHan(wl.TinhTrangNo), SoNgayQuaHan(xl?.TinhTrangNo));
                if (int.TryParse(soNgay, out var nQH)) ws.Cell(row, 16).Value = nQH;
                Set(ws, row, 17, First(wl.NhomNo, xl?.NhomNo, w.NhomNo, x?.NhomNo));
                SetNum(ws, row, 18, Num(wl.DPRR_DaTrich, wl.DPRR_DaTrichText, xl?.DPRR_DaTrich));

                Set(ws, row, 19, First(wl.NgayDuNo, x?.NgayDuNo));
                var noGoc = Num(wl.NoGoc, wl.NoGocText, xl?.NoGoc);
                var lth = Num(wl.LaiTrongHan, wl.LaiTrongHanText, xl?.LaiTrongHan);
                var lqh = Num(wl.LaiQuaHan, wl.LaiQuaHanText, xl?.LaiQuaHan);
                SetNum(ws, row, 20, noGoc);
                // IN, PE, PS, Dự thu chỉ có ở file Khoản nợ; KH 1 khoản vay mà không khớp HĐTD thì lấy tổng theo mã KH
                var lai = xl ?? (loans.Count == 1 ? x?.LoanTheoMaKH ?? x?.Loans.FirstOrDefault() : null);
                if (lai != null)
                {
                    SetNum(ws, row, 21, lai.LaiIN, true);
                    SetNum(ws, row, 22, lai.LaiPE, true);
                    SetNum(ws, row, 23, lai.LaiPS, true);
                    SetNum(ws, row, 24, lai.LaiDuThu, true);
                }
                SetNum(ws, row, 25, lth);
                SetNum(ws, row, 26, lqh);
                var tong = noGoc + lth + lqh;
                SetNum(ws, row, 27, tong);
                tongKhoanVay += tong;
                row++;
            }

            // Thẻ tín dụng: tờ trình trước, không có thì Excel
            decimal theGoc = w.TheTinDungs.Sum(t => t.NoGoc);
            decimal theLai = w.TheTinDungs.Sum(t => t.LaiPhi);
            decimal theTong = theGoc + theLai > 0 ? theGoc + theLai : w.TheTinDungs.Sum(t => t.Tong);
            if (theTong == 0 && x != null)
            {
                theGoc = x.TheTinDung_NoGoc;
                theLai = x.TheTinDung_LaiPhi;
                theTong = x.TheTinDung_Tong;
            }
            SetNum(ws, start, 28, theGoc);
            SetNum(ws, start, 29, theLai);
            SetNum(ws, start, 30, theTong);
            SetNum(ws, start, 31, tongKhoanVay + theTong);

            // Đề xuất
            Set(ws, start, 32, item.PhuongAn);
            SetNum(ws, start, 33, w.SoTienDeNghiThu);
            Set(ws, start, 34, w.ThoiHanThucHien);
            var mienGiam = w.TongSo_MienGiam > 0 ? w.TongSo_MienGiam : w.SoTienMienGiam;
            if (mienGiam > 0) Set(ws, start, 35, $"Số tiền miễn giảm: {mienGiam:N0} đồng");
            Set(ws, start, 36, x?.CBXLN ?? "");
            Set(ws, start, 37, Regex.Replace(w.KinhGui ?? "", @"\s*\(.*$", ""));

            int end = row - 1;
            if (end > start)
                foreach (var c in MergeColumns)
                    ws.Range(start, c, end, c).Merge();
        }

        if (row > FirstDataRow)
        {
            var data = ws.Range(FirstDataRow, 1, row - 1, LastColumn);
            data.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
            data.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
            data.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            data.Style.Alignment.WrapText = true;
            data.Style.Font.Bold = false;
            data.Style.Fill.BackgroundColor = XLColor.NoColor;
        }

        if (boCotToTrinh)
            BoCotToTrinh(ws);

        wb.SaveAs(outputPath);
    }

    /// <summary>
    /// Bỏ các cột chỉ có khi theo dõi tờ trình: Tờ trình số (C), Phương án đề xuất → Nội dung chi tiết (AF–AI),
    /// Thẩm quyền duyệt → Trạng thái hoàn thành (AK–AQ). Giữ lại Chuyên viên QL (AJ).
    /// </summary>
    private static void BoCotToTrinh(IXLWorksheet ws)
    {
        // Tiêu đề nhóm "Thông tin đề xuất" nằm ở AF1 → chuyển sang AJ1 (cột còn lại của nhóm)
        var nhom = ws.Cell(1, 32);
        var dich = ws.Cell(1, 36);
        dich.Value = nhom.Value;
        dich.Style = nhom.Style;

        // Xóa từ phải sang trái để không lệch chỉ số cột
        ws.Columns(37, LastColumn).Delete();
        ws.Columns(32, 35).Delete();
        ws.Column(3).Delete();
    }

    private static void Set(IXLWorksheet ws, int row, int col, string? value)
    {
        if (!string.IsNullOrWhiteSpace(value))
            ws.Cell(row, col).Value = value.Trim();
    }

    private static void SetNum(IXLWorksheet ws, int row, int col, decimal value, bool writeZero = false)
    {
        if (value == 0 && !writeZero) return;
        var cell = ws.Cell(row, col);
        cell.Value = value;
        cell.Style.NumberFormat.Format = "#,##0";
    }

    private static string First(params string?[] values) =>
        values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v))?.Trim() ?? "";

    /// <summary>Số trên tờ trình (đã parse hoặc từ chữ), không có thì lấy Excel.</summary>
    private static decimal Num(decimal wordValue, string? wordText, decimal? excelValue)
    {
        if (wordValue != 0) return wordValue;
        var digits = Regex.Match(wordText ?? "", @"\d[\d.,]*").Value.Replace(".", "").Replace(",", "");
        if (decimal.TryParse(digits, out var parsed) && parsed != 0) return parsed;
        return excelValue ?? 0;
    }

    private static string SoNgayQuaHan(string? tinhTrang) =>
        Regex.Match(tinhTrang ?? "", @"(\d+)\s*ngày", RegexOptions.IgnoreCase).Groups[1].Value;

    /// <summary>Tên + năm sinh vợ/chồng (KH cá nhân) hoặc người ĐDPL (DN).</summary>
    private static (string Ten, string NamSinh) TachVoChong(CustomerData w, CustomerData? x)
    {
        var raw = First(w.VoChong_DDPL, x?.VoChong_DDPL);
        var nam = Regex.Match(raw, @"\b(19|20)\d{2}\b").Value;
        var ten = !string.IsNullOrWhiteSpace(x?.VoChong_Ten)
            ? x!.VoChong_Ten
            : Regex.Split(raw, @"\s[–-]\s|,|;|\(")[0];
        ten = Regex.Replace(ten, @"^\s*(ông|bà|anh|chị)\s+", "", RegexOptions.IgnoreCase).Trim();
        if (Regex.IsMatch(ten, @"^\d")) ten = "";
        return (ten, nam);
    }
}
