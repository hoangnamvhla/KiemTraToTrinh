using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.06 / 07 — Tờ trình miễn giảm lãi: bảng đề xuất, số tiền miễn giảm.</summary>
public partial class WordService
{
    private List<DeXuatData> ExtractDeXuatFromTables(Body body)
    {
        var deXuats = new List<DeXuatData>();
        bool inDeXuatTable = false;

        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var firstCell = GetCellText(cells[0]).Trim();
                var firstLower = firstCell.ToLower();

                if (firstLower.Contains("phê duyệt") || firstLower.Contains("chủ tịch") ||
                    firstLower.Contains("thành viên") || firstLower.Contains("ký số") ||
                    firstLower.Contains("người lập"))
                {
                    inDeXuatTable = false;
                    break;
                }

                if (firstLower.Contains("khoản mục") && GetCellText(cells[1]).ToLower().Contains("nghĩa vụ"))
                {
                    inDeXuatTable = true;
                    continue;
                }

                if (!inDeXuatTable) continue;

                if (!string.IsNullOrEmpty(firstCell) && !firstLower.Contains("khoản mục"))
                {
                    var dx = new DeXuatData
                    {
                        KhoanMuc = firstCell,
                        TongNghiaVu = cells.Count > 1 ? ParseNumber(GetCellText(cells[1])) : 0
                    };
                    if (dx.TongNghiaVu > 0) deXuats.Add(dx);
                }
            }
        }

        return deXuats;
    }

    private void ExtractDeXuatTable(Body body, CustomerData customer)
    {
        // 0 = chưa; 1 = bảng CN (Khoản tín dụng); 2 = bảng DN (Khoản mục / miễn giảm)
        int tableMode = 0;

        foreach (var table in body.Descendants<Table>())
        {
            tableMode = 0;
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 4) continue;

                var firstCell = NormalizeSpaces(GetCellText(cells[0]).Trim().ToLower()).TrimEnd('.', ':', ' ');
                var header1 = NormalizeSpaces(GetCellText(cells[1]).Trim().ToLower());
                var header3 = cells.Count > 3
                    ? NormalizeSpaces(GetCellText(cells[3]).Trim().ToLower())
                    : "";

                // BM06: Khoản tín dụng | ... | Số tiền xin miễn giảm lãi
                if (firstCell.Contains("khoản tín dụng"))
                {
                    tableMode = 1;
                    continue;
                }

                // BM07: Khoản mục | Tổng nghĩa vụ... | ... | Số tiền đề xuất miễn/giảm
                if (firstCell.Contains("khoản mục") &&
                    (header1.Contains("nghĩa vụ") || header3.Contains("miễn")))
                {
                    tableMode = 2;
                    continue;
                }

                if (tableMode == 0) continue;

                // Cột miễn giảm: CN = cells[3]; DN = cells[3]
                var mienGiam = ParseNumber(GetCellText(cells[3]));

                if (tableMode == 1)
                {
                    var heThong = ParseNumber(GetCellText(cells[1]));
                    customer.HasHeThongTable = true;

                    if (firstCell.Contains("tổng số"))
                    {
                        customer.SoTienDeNghiThu = ParseNumber(GetCellText(cells[2]));
                        customer.TongSo_MienGiam = mienGiam;
                        customer.HeThong_TongSo = heThong;
                        customer.TyLeMienGiam = cells.Count > 4 ? GetCellText(cells[4]).Trim() : "";
                    }
                    else if (firstCell.Contains("thẻ tín dụng"))
                    {
                        customer.TheTinDung_MienGiam_Table = mienGiam;
                        customer.HeThong_TheTinDung = heThong;
                    }
                    else if (firstCell.Contains("lãi trong hạn"))
                    {
                        customer.LaiTrongHan_MienGiam_Table = mienGiam;
                        customer.HeThong_LaiTrongHan = heThong;
                    }
                    else if (firstCell.Contains("lãi quá hạn"))
                    {
                        customer.LaiQuaHan_MienGiam_Table = mienGiam;
                        customer.HeThong_LaiQuaHan = heThong;
                    }
                    else if (firstCell.Contains("nợ gốc"))
                    {
                        customer.NoGoc_MienGiam_Table = mienGiam;
                        customer.HeThong_NoGoc = heThong;
                    }
                    else if (firstCell.Contains("phí tất toán"))
                        customer.PhiTatToan_MienGiam = mienGiam;
                }
                else // DN
                {
                    if (firstCell.StartsWith("tổng lãi trong hạn"))
                        customer.LaiTrongHan_MienGiam_Table = mienGiam;
                    else if (firstCell.StartsWith("tổng lãi quá hạn"))
                        customer.LaiQuaHan_MienGiam_Table = mienGiam;
                    else if (firstCell == "tổng" || firstCell == "tổng.")
                    {
                        customer.SoTienDeNghiThu = ParseNumber(GetCellText(cells[2]));
                        customer.TongSo_MienGiam = mienGiam;
                    }
                    else if (firstCell.Contains("lãi trong hạn") && !firstCell.Contains("tổng") &&
                             customer.LaiTrongHan_MienGiam_Table == 0)
                        customer.LaiTrongHan_MienGiam_Table = mienGiam;
                    else if (firstCell.Contains("lãi quá hạn") && !firstCell.Contains("tổng") &&
                             customer.LaiQuaHan_MienGiam_Table == 0)
                        customer.LaiQuaHan_MienGiam_Table = mienGiam;
                }
            }
        }
    }

    private void ExtractMienGiamInfo(string fullText, CustomerData customer)
    {
        // CN: "Đồng ý miễn giảm lãi cho Khách hàng số tiền"
        // DN: "Đồng ý miễn giảm cho: ... số tiền: ... đồng"
        var startIndex = fullText.IndexOf("Đồng ý miễn giảm lãi cho Khách hàng số tiền", StringComparison.OrdinalIgnoreCase);
        if (startIndex < 0)
            startIndex = fullText.IndexOf("Đồng ý miễn giảm cho", StringComparison.OrdinalIgnoreCase);
        if (startIndex < 0)
            startIndex = fullText.IndexOf("đồng ý miễn giảm", StringComparison.OrdinalIgnoreCase);
        if (startIndex < 0) return;

        var endIndex = fullText.IndexOf("cụ thể hạch toán", startIndex, StringComparison.OrdinalIgnoreCase);
        if (endIndex < 0)
            endIndex = fullText.IndexOf("\n", startIndex + 80, StringComparison.OrdinalIgnoreCase);
        if (endIndex < 0) endIndex = Math.Min(startIndex + 600, fullText.Length);

        var mienGiamText = fullText.Substring(startIndex, endIndex - startIndex);

        // Số tiền miễn giảm
        var soTienMatch = Regex.Match(mienGiamText, @"số tiền:\s*([\d.,]+)\s*đồng", RegexOptions.IgnoreCase);
        if (soTienMatch.Success)
            customer.SoTienMienGiam = ParseNumber(soTienMatch.Groups[1].Value);

        // Lãi trong hạn
        var laiTrongHanMatch = Regex.Match(mienGiamText, @"lãi trong hạn:\s*([\d.,]+)\s*đồng", RegexOptions.IgnoreCase);
        if (laiTrongHanMatch.Success)
            customer.LaiTrongHan_MienGiam = ParseNumber(laiTrongHanMatch.Groups[1].Value);

        // Lãi quá hạn / phạt
        var laiQuaHanMatch = Regex.Match(mienGiamText, @"lãi quá hạn[^:]*:\s*([\d.,]+)\s*đồng", RegexOptions.IgnoreCase);
        if (laiQuaHanMatch.Success)
            customer.LaiQuaHan_MienGiam = ParseNumber(laiQuaHanMatch.Groups[1].Value);
    }
}
