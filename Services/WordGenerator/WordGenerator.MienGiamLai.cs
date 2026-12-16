using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.06 (cá nhân) / BM-QTXLN.07 (doanh nghiệp) — Tờ trình miễn giảm lãi: các bảng đề xuất.</summary>
public partial class WordGenerator
{
    /// <summary>
    /// Bảng b) Thu hồi khoản nợ: điền cột "Số liệu theo hệ thống"
    /// (Nợ gốc, Lãi trong hạn, Lãi quá hạn, Thẻ tín dụng, Tổng số).
    /// </summary>
    private void FillDeXuatHeThongTable(Body body, CustomerData customer)
    {
        var loans = customer.Loans?
            .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
            .ToList() ?? new List<LoanData>();

        var noGoc = loans.Sum(l => l.NoGoc);
        var laiTH = loans.Sum(l => l.LaiTrongHan);
        var laiQH = loans.Sum(l => l.LaiQuaHan);
        var theTinDung = customer.TheTinDung_Tong;
        var tongSo = noGoc + laiTH + laiQH + theTinDung;

        bool inTable = false;
        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var label = NormalizeLabel(GetCellText(cells[0]));

                if (label.Contains("khoản tín dụng") &&
                    NormalizeLabel(GetCellText(cells[1])).Contains("số liệu theo hệ thống"))
                {
                    inTable = true;
                    continue;
                }

                if (!inTable) continue;

                decimal? value = null;
                if (label.Contains("nợ gốc"))
                    value = noGoc;
                else if (label.Contains("lãi trong hạn"))
                    value = laiTH;
                else if (label.Contains("lãi quá hạn"))
                    value = laiQH;
                else if (label.Contains("thẻ tín dụng"))
                    value = theTinDung;
                else if (label.Contains("tổng số"))
                {
                    value = tongSo;
                    inTable = false;
                }

                if (value.HasValue)
                    SetCellText(cells[1], $"{value.Value:N0} đồng");
            }
        }
    }

    /// <summary>
    /// BM-QTXLN.07: bảng Khoản mục / Tổng nghĩa vụ thanh toán.
    /// </summary>
    private void FillDeXuatDoanhNghiepTable(Body body, CustomerData customer)
    {
        var loans = customer.Loans?
            .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
            .ToList() ?? new List<LoanData>();

        var noGoc = loans.Sum(l => l.NoGoc);
        var laiTH = loans.Sum(l => l.LaiTrongHan);
        var laiQH = loans.Sum(l => l.LaiQuaHan);
        var khoanVay = noGoc + laiTH + laiQH;

        var theTong = customer.TheTinDung_Tong;
        var theNoGoc = customer.TheTinDung_NoGoc > 0 ? customer.TheTinDung_NoGoc : theTong;
        // Thẻ DN: gộp LTH+LQH thành 1 dòng "Nợ lãi, phí thuế"
        var theLaiPhi = customer.TheTinDung_LaiPhi;
        if (theLaiPhi == 0 && theTong > theNoGoc)
            theLaiPhi = theTong - theNoGoc;

        var tongNoGoc = noGoc + theNoGoc;
        // Phần lãi thẻ cộng vào Tổng lãi trong hạn (không tách LQH)
        var tongLaiTH = laiTH + theLaiPhi;
        var tongLaiQH = laiQH;
        var tongAll = khoanVay + theTong;

        bool inTable = false;
        // 0 = chưa vào; 1 = khoản vay; 2 = thẻ tín dụng; 3 = tổng
        int section = 0;

        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var label = NormalizeLabel(GetCellText(cells[0]));
                var header2 = NormalizeLabel(GetCellText(cells[1]));

                if (label.Contains("khoản mục") && header2.Contains("tổng nghĩa vụ"))
                {
                    inTable = true;
                    section = 0;
                    continue;
                }

                if (!inTable) continue;

                if (label.Contains("tên kh"))
                {
                    // Mẫu 07 bảng đề xuất: tên Title Case, không ông/bà / ID
                    SetCellText(cells[1], FormatTenKhachHangBangCu(customer));
                    continue;
                }

                if (label.StartsWith("khoản vay"))
                {
                    section = 1;
                    SetCellText(cells[1], $"{khoanVay:N0} đồng");
                    continue;
                }

                if (label.StartsWith("thẻ tín dụng"))
                {
                    section = 2;
                    SetCellText(cells[1], $"{theTong:N0} đồng");
                    continue;
                }

                if (label.StartsWith("tổng nợ gốc"))
                {
                    section = 3;
                    SetCellText(cells[1], $"{tongNoGoc:N0} đồng");
                    continue;
                }

                if (label.StartsWith("tổng lãi trong hạn"))
                {
                    SetCellText(cells[1], $"{tongLaiTH:N0} đồng");
                    continue;
                }

                if (label.StartsWith("tổng lãi quá hạn"))
                {
                    SetCellText(cells[1], $"{tongLaiQH:N0} đồng");
                    continue;
                }

                if (label == "tổng" || label == "tổng.")
                {
                    SetCellText(cells[1], $"{tongAll:N0} đồng");
                    inTable = false;
                    continue;
                }

                decimal? value = null;
                if (section == 2 && (label.Contains("nợ lãi") || label.Contains("phí thuế")))
                    value = theLaiPhi;
                else if (label.Contains("nợ gốc"))
                    value = section == 2 ? theNoGoc : noGoc;
                else if (label.Contains("lãi trong hạn"))
                    // Khoản vay vẫn LTH; mẫu thẻ cũ (nếu còn) cũng nhận LaiPhi
                    value = section == 2 ? theLaiPhi : laiTH;
                else if (label.Contains("lãi quá hạn"))
                    // Khoản vay vẫn LQH; mẫu thẻ cũ → 0 (đã gộp vào LaiPhi)
                    value = section == 2 ? 0m : laiQH;

                if (value.HasValue)
                    SetCellText(cells[1], $"{value.Value:N0} đồng");
            }
        }
    }
}
