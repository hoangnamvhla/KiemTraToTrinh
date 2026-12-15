using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.02 — Tờ trình vụ việc: phần tạo tờ trình.</summary>
public partial class WordGenerator
{
    /// <summary>
    /// BM-QTXLN.02: phần căn cứ (HĐTD, HĐTC, CN/PGD, tên bên được cấp tín dụng / bên bảo đảm), ngày ban hành, ngày dư nợ.
    /// Các ngày biên bản / tờ trình khác giữ nguyên dd/mm/yyyy để CV tự nhập.
    /// </summary>
    private void FillCanCu02(Body body, CustomerData customer, string chiNhanh, string tenKH, string ngayDuNo, string ngayHienTai)
    {
        var loans = GetFillLoans(customer);
        var hdtd = string.Join("; ", loans.Where(l => !string.IsNullOrEmpty(l.SoHDTD) && !l.TheoMaKH)
            .Select(l => string.IsNullOrEmpty(l.NgayKy) ? l.SoHDTD : $"{l.SoHDTD} ngày {l.NgayKy}"));
        var benBaoDam = string.Join("; ", (customer.TSBDs ?? new List<TSBDData>())
            .SelectMany(t => CleanChuTS(t.ChuTS).Split(';'))
            .Select(s => s.Trim())
            .Where(s => s.Length > 0)
            .Distinct(StringComparer.OrdinalIgnoreCase));

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrEmpty(text)) continue;

            if (Regex.IsMatch(text, @"^\s*Dư nợ tính đến ngày", RegexOptions.IgnoreCase))
            {
                ReplaceKeepRuns(para, "dd/mm/yyyy", ngayDuNo);
                continue;
            }
            if (!text.TrimStart().StartsWith("Căn cứ", StringComparison.OrdinalIgnoreCase)) continue;

            var n = text;
            if (hdtd.Length > 0)
                n = Regex.Replace(n, @"(Hợp đồng tín dụng số)\s*[….]+\s*ngày\s*dd/mm/yyyy", m => $"{m.Groups[1].Value} {hdtd}");
            if (!string.IsNullOrWhiteSpace(customer.CanCuHDTC))
                n = Regex.Replace(n, @"(Hợp đồng thế chấp số)\s*[….]+\s*ngày\s*dd/mm/yyyy", m => $"{m.Groups[1].Value} {customer.CanCuHDTC}");
            if (chiNhanh.Length > 0)
                n = Regex.Replace(n, @"CN/PGD\s*[….]{2,}", _ => chiNhanh);
            if (tenKH.Length > 0)
            {
                n = Regex.Replace(n, @"…+\s*\[tên Bên được cấp tín dụng\]", _ => tenKH);
                n = n.Replace("(tên Bên được cấp tín dụng)", tenKH).Replace("[tên Bên được cấp tín dụng]", tenKH);
            }
            if (benBaoDam.Length > 0)
                n = n.Replace("(tên Bên bảo đảm)", benBaoDam);

            if (n != text) SetParagraphText(para, n);
        }

        FillNgayBanHanh(body, ngayHienTai);
    }

    /// <summary>BM-QTXLN.02: bảng "Thông tin chung" (Tên KH, mục đích vay, số tiền vay, tình trạng khoản vay…).</summary>
    private void FillThongTinChung02(Body body, CustomerData customer)
    {
        var table = body.Descendants<Table>().FirstOrDefault(t => t.Elements<TableRow>()
            .Any(r => NormalizeLabel(GetCellText(r.Elements<TableCell>().First())).Contains("tình trạng khoản vay")));
        if (table == null) return;

        var loans = GetFillLoans(customer);
        foreach (var row in table.Elements<TableRow>())
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count < 2) continue;
            var label = NormalizeLabel(GetCellText(cells[0]));
            var cell = cells[1];

            if (label.StartsWith("tên khách hàng"))
            {
                var lines = new List<string> { customer.TenKH ?? "" };
                if (!string.IsNullOrWhiteSpace(customer.CCCD_MST)) lines.Add($"CCCD/MST: {customer.CCCD_MST}");
                if (!string.IsNullOrWhiteSpace(customer.VoChong_DDPL)) lines.Add($"Vợ/chồng/Người ĐDPL: {customer.VoChong_DDPL}");
                SetCellText(cell, string.Join("\n", lines));
            }
            else if (label.StartsWith("mục đích vay"))
            {
                var mucDich = string.Join("; ", loans.Select(l => l.MucDich?.Trim() ?? "").Where(s => s.Length > 0).Distinct());
                SetCellText(cell, mucDich);
            }
            else if (label.StartsWith("số tiền vay"))
            {
                var withAmount = loans.Where(l => l.SoTienGiaiNgan > 0).ToList();
                var value = withAmount.Count == 1
                    ? $"{withAmount[0].SoTienGiaiNgan:N0} đồng"
                    : string.Join("\n", withAmount.Select(l => $"{l.SoHDTD}: {l.SoTienGiaiNgan:N0} đồng"));
                SetCellText(cell, value);
            }
            else if (label.StartsWith("tình trạng khoản vay"))
            {
                var ngayDau = loans
                    .Select(l => DateTime.TryParseExact(l.NgayKy, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out var d) ? d : (DateTime?)null)
                    .Where(d => d.HasValue).OrderBy(d => d).FirstOrDefault();
                var nhom = loans.Select(l => Regex.Match(l.NhomNo ?? "", @"\d").Value)
                    .Where(s => s.Length > 0).Select(int.Parse).DefaultIfEmpty(0).Max();
                var soNgay = loans.Select(l => Regex.Match(l.TinhTrangNo ?? "", @"\d+").Value)
                    .Where(s => s.Length > 0).Select(int.Parse).DefaultIfEmpty(0).Max();

                var parts = new List<string>
                {
                    $"Quan hệ tín dụng từ ngày {(ngayDau.HasValue ? ngayDau.Value.ToString("dd/MM/yyyy") : "dd/mm/yyyy")}",
                    $"nợ nhóm {(nhom > 0 ? nhom.ToString() : "(3 - 5)")}",
                    $"số ngày quá hạn {(soNgay > 0 ? soNgay + " ngày" : "[…]")}"
                };
                SetCellText(cell, string.Join(", ", parts));
            }
        }
    }

    /// <summary>
    /// BM-QTXLN.02: bảng dư nợ "Số khế ước | Tổng nợ gốc | Nợ gốc quá hạn | Tổng nợ lãi | Lãi trong hạn | Lãi quá hạn | Lãi suất".
    /// Dòng "LD" nhân bản theo từng khoản vay; "Nghĩa vụ thẻ" từ dư nợ thẻ; "Tổng nghĩa vụ" cộng lại. Nợ gốc quá hạn / Chi phí XLN để CV nhập.
    /// </summary>
    private void FillDuNoTable02(Body body, CustomerData customer)
    {
        var table = body.Descendants<Table>().FirstOrDefault(t =>
        {
            var first = t.Elements<TableRow>().FirstOrDefault()?.Elements<TableCell>().FirstOrDefault();
            return first != null && NormalizeLabel(GetCellText(first)).StartsWith("số khế ước");
        });
        if (table == null) return;

        var rows = table.Elements<TableRow>().ToList();
        TableRow? Find(Func<string, bool> pred) =>
            rows.FirstOrDefault(r => pred(NormalizeLabel(GetCellText(r.Elements<TableCell>().First()))));
        var ldRow = Find(l => l == "ld");
        var theRow = Find(l => l.StartsWith("nghĩa vụ thẻ"));
        var tongRow = Find(l => l.StartsWith("tổng nghĩa vụ"));

        static string N(decimal v) => v.ToString("N0");
        void Fill(TableRow row, string? first, decimal? goc, decimal? tongLai, decimal? lth, decimal? lqh, string? laiSuat)
        {
            var c = row.Elements<TableCell>().ToList();
            if (first != null && c.Count > 0) SetCellText(c[0], first);
            if (goc.HasValue && c.Count > 1) SetCellText(c[1], N(goc.Value));
            if (tongLai.HasValue && c.Count > 3) SetCellText(c[3], N(tongLai.Value));
            if (lth.HasValue && c.Count > 4) SetCellText(c[4], N(lth.Value));
            if (lqh.HasValue && c.Count > 5) SetCellText(c[5], N(lqh.Value));
            if (laiSuat != null && c.Count > 6) SetCellText(c[6], laiSuat);
        }

        var loans = GetFillLoans(customer);
        if (ldRow != null && loans.Count > 0)
        {
            var proto = (TableRow)ldRow.CloneNode(true);
            OpenXmlElement after = ldRow;
            for (int i = 0; i < loans.Count; i++)
            {
                var row = i == 0 ? ldRow : (TableRow)proto.CloneNode(true);
                if (i > 0) { after.InsertAfterSelf(row); after = row; }
                var l = loans[i];
                var soKheUoc = !string.IsNullOrEmpty(l.SoHDTD) && !l.TheoMaKH ? l.SoHDTD : (string.IsNullOrEmpty(l.LdId) ? "LD" : l.LdId);
                Fill(row, soKheUoc, l.NoGoc, l.LaiTrongHan + l.LaiQuaHan, l.LaiTrongHan, l.LaiQuaHan, l.LaiSuat);
            }
        }

        var theGoc = customer.TheTinDung_NoGoc;
        var theLai = customer.TheTinDung_LaiPhi;
        if (theRow != null && customer.TheTinDung_Tong > 0)
            Fill(theRow, null, theGoc, theLai, null, null, null);

        if (tongRow != null && (loans.Count > 0 || customer.TheTinDung_Tong > 0))
            Fill(tongRow, null,
                loans.Sum(l => l.NoGoc) + theGoc,
                loans.Sum(l => l.LaiTrongHan + l.LaiQuaHan) + theLai,
                loans.Sum(l => l.LaiTrongHan),
                loans.Sum(l => l.LaiQuaHan),
                null);
    }

    /// <summary>BM-QTXLN.02: ô "Tài sản bảo đảm" — mỗi TS: mô tả + chủ TS, định giá lúc cho vay, định giá gần nhất.</summary>
    private void FillTSBD02(Body body, CustomerData customer)
    {
        var tsbds = customer.TSBDs ?? new List<TSBDData>();
        if (tsbds.Count == 0) return;

        var row = body.Descendants<TableRow>().FirstOrDefault(r =>
        {
            var c = r.Elements<TableCell>().ToList();
            return c.Count == 2 && NormalizeLabel(GetCellText(c[0])) == "tài sản bảo đảm";
        });
        if (row == null) return;

        var lines = new List<string>();
        for (int i = 0; i < tsbds.Count; i++)
        {
            var ts = tsbds[i];
            var prefix = tsbds.Count > 1 ? $"TS{i + 1}: " : "";
            var chu = CleanChuTS(ts.ChuTS);
            lines.Add($"{prefix}{ts.MoTa}{(chu.Length > 0 ? $" – Chủ TS: {chu}" : "")}");
            lines.Add($"Định giá lúc cho vay: {(ts.DinhGiaChoVay > 0 ? ts.DinhGiaChoVay.ToString("N0") + " đồng" : "……")}");
            lines.Add($"Giá trị định giá tại thời điểm (gần nhất): {(ts.DinhGiaGanNhat > 0 ? ts.DinhGiaGanNhat.ToString("N0") + " đồng" : "……")}");
        }
        lines.Add("Đánh giá về hiện trạng TSBĐ: ……");
        SetCellText(row.Elements<TableCell>().ElementAt(1), string.Join("\n", lines));
    }

    /// <summary>Các bước riêng của mẫu 02 chạy sau các bảng chung.</summary>
    private void HoanThienMau02(Body body, CustomerData customer)
    {
        FillThongTinChung02(body, customer);
        FillDuNoTable02(body, customer);
        FillTSBD02(body, customer);
    }
}
