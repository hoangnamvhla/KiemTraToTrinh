using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.05 — Tờ trình thu nợ giải chấp một phần tài sản: nhận diện và đọc bảng TSBĐ 5 cột.</summary>
public partial class WordService
{
    /// <summary>
    /// BM-QTXLN.05: bảng TSBĐ 5 cột "Thông tin TSBĐ | Định giá cho vay | Định giá gần nhất | Phạm vi bảo đảm | Dư nợ hiện tại"
    /// (không có cột STT; dư nợ hiện tại = dư nợ gốc không thẻ theo TSBĐ).
    /// </summary>
    private static Table? FindTsbd05Table(Body body) => body.Descendants<Table>().FirstOrDefault(t =>
    {
        var first = t.Elements<TableRow>().FirstOrDefault();
        if (first == null) return false;
        var h = Regex.Replace(string.Concat(first.Descendants<Text>().Select(x => x.Text)).ToLower(), @"\s+", " ");
        return h.Contains("thông tin tsbđ") && h.Contains("phạm vi bảo đảm") && h.Contains("dư nợ hiện tại");
    });

    private void ApplyMau05(Body body, string fullText, CustomerData customer)
    {
        var table = FindTsbd05Table(body);
        if (table == null) return;

        customer.MauSo = "05";
        customer.DeXuats = new List<DeXuatData>();
        customer.TSBDs = ExtractTSBD05(table, customer);

        // Đề xuất: "Đồng ý cho khách hàng/chủ tài sản nộp số tiền là: x đồng"
        var nop = Regex.Match(fullText, @"nộp\s+số\s+tiền\s+là\s*:?\s*(\d[\d.,]*)\s*đồng", RegexOptions.IgnoreCase);
        if (nop.Success) customer.SoTienDeNghiThu = ParseNumber(nop.Groups[1].Value);
    }

    private List<TSBDData> ExtractTSBD05(Table table, CustomerData customer)
    {
        var tsbds = new List<TSBDData>();
        bool trieuDong = HasTrieuDongUnit(table);
        decimal Money(TableCell c) => ParseMoney(GetCellText(c, convertTrieuDong: false), trieuDong);

        foreach (var row in table.Elements<TableRow>().Skip(1))
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count < 2) continue;

            var first = GetCellText(cells[0]).Trim();
            // Giữ xuống dòng giữa các đoạn để tách riêng dòng "CSH: …" khỏi mô tả
            var firstLines = string.Join("\n", cells[0].Descendants<Paragraph>()
                .Select(p => string.Concat(p.Descendants().Select(e => e is Text t ? t.Text : e is Break ? "\n" : ""))
                    .Normalize(System.Text.NormalizationForm.FormC).Replace('\u00A0', ' ').Trim())
                .Where(s => s.Length > 0));
            if (first.ToLower().Contains("tổng cộng"))
            {
                customer.TSBD_TongCong = Money(cells[1]);
                customer.TSBD_TrieuDong = trieuDong;
                if (cells.Count > 4)
                {
                    customer.HasTSBD_TongCongNghiaVu = true;
                    customer.TSBD_TongCong_NoGoc = Money(cells[4]);
                }
                break;
            }

            // Dòng mẫu chưa nhập / dòng trống
            if (string.IsNullOrWhiteSpace(first) || first.StartsWith("Mô tả chi tiết", StringComparison.OrdinalIgnoreCase))
                continue;

            tsbds.Add(new TSBDData
            {
                STT = tsbds.Count + 1,
                MoTa = firstLines,
                DinhGiaChoVay = Money(cells[1]),
                DinhGiaGanNhat = cells.Count > 2 ? Money(cells[2]) : 0,
                PhamViBaoDam = cells.Count > 3 ? GetCellText(cells[3]).Trim() : "",
                NghiaVu_NoGoc = cells.Count > 4 ? Money(cells[4]) : 0
            });
        }
        return tsbds;
    }
}
