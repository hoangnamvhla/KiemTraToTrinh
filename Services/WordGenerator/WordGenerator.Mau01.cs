using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.01 — Tờ trình đề xuất biện pháp xử lý nợ (khởi kiện, thu giữ, bán đấu giá…): phần tạo tờ trình.</summary>
public partial class WordGenerator
{
    /// <summary>
    /// BM-QTXLN.01: bảng giới thiệu KH (số tiền vay, tổng nghĩa vụ, lãi suất, tình trạng), bảng TSBĐ
    /// (dòng Tổng cộng nằm trên các dòng TS), ô "Nhận tài sản" và số tiền khởi kiện.
    /// </summary>
    private void FillToTrinh01(Body body, CustomerData customer, string tenKH, string ngayDuNo)
    {
        var loans = GetFillLoans(customer);
        var noGoc = loans.Sum(l => l.NoGoc);
        var lth = loans.Sum(l => l.LaiTrongHan);
        var lqh = loans.Sum(l => l.LaiQuaHan);
        var the = customer.TheTinDung_Tong;
        static string D(decimal v) => $"{v:N0} đồng";
        var ngayQH = loans
            .Select(l => DateTime.TryParseExact(l.NgayQuaHan, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out var d) ? d : (DateTime?)null)
            .Where(d => d.HasValue).OrderBy(d => d).FirstOrDefault()?.ToString("dd/MM/yyyy") ?? "";

        foreach (var row in body.Descendants<TableRow>().ToList())
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count != 2) continue;
            var label = NormalizeLabel(GetCellText(cells[0]));
            var cell = cells[1];

            if (label.StartsWith("tên khách hàng"))
            {
                var parts = new List<string> { customer.TenKH ?? "" };
                if (!string.IsNullOrWhiteSpace(customer.CCCD_MST))
                    parts.Add($"{(customer.LoaiKH == "DoanhNghiep" ? "MST" : "CCCD")}: {customer.CCCD_MST}");
                if (!string.IsNullOrWhiteSpace(customer.MaKH)) parts.Add($"Mã KH: {customer.MaKH}");
                SetCellText(cell, string.Join(" – ", parts));
            }
            else if (label.StartsWith("số tiền vay"))
            {
                var lines = loans.Where(l => l.SoTienGiaiNgan > 0 || !string.IsNullOrEmpty(l.SoHDTD)).Select(l =>
                {
                    var s = D(l.SoTienGiaiNgan);
                    if (!string.IsNullOrEmpty(l.SoHDTD) && !l.TheoMaKH) s += $" theo HĐTD số {l.SoHDTD}";
                    if (!string.IsNullOrEmpty(l.NgayKy)) s += $" ngày {l.NgayKy}";
                    if (!string.IsNullOrEmpty(l.ThoiHan)) s += $". Thời gian vay: {l.ThoiHan}";
                    return s;
                }).ToList();
                if (lines.Count > 0) SetCellText(cell, string.Join("\n", lines));
            }
            else if (label.StartsWith("mục đích vay"))
            {
                var mucDich = string.Join("; ", loans.Select(l => l.MucDich?.Trim() ?? "").Where(s => s.Length > 0).Distinct());
                if (mucDich.Length > 0) SetCellText(cell, mucDich);
            }
            else if (label.StartsWith("tổng nghĩa vụ nợ"))
            {
                SetCellText(cells[0], $"Tổng nghĩa vụ nợ (đến ngày {ngayDuNo})");
                var lines = new List<string>
                {
                    $"Tổng dư nợ: {D(noGoc + lth + lqh + the)}, trong đó:",
                    $"- Nợ gốc: {D(noGoc)}.",
                    $"- Tổng lãi tồn đọng {D(lth + lqh)}, cụ thể:",
                    $"+ Lãi trong hạn: {D(lth)}",
                    $"+ Lãi quá hạn: {D(lqh)}"
                };
                if (the > 0)
                    lines.Add($"- Dư nợ thẻ tín dụng: {D(the)} (nợ gốc {D(customer.TheTinDung_NoGoc)}, lãi phí {D(customer.TheTinDung_LaiPhi)})");
                SetCellText(cell, string.Join("\n", lines));
            }
            else if (label.StartsWith("lãi suất đang áp dụng"))
            {
                var laiSuat = string.Join("; ", loans.Select(l => l.LaiSuat?.Trim() ?? "").Where(s => s.Length > 0 && s != "%/năm").Distinct());
                if (laiSuat.Length > 0) SetCellText(cell, laiSuat);
            }
            else if (label.StartsWith("tình trạng khoản nợ"))
            {
                var nhom = loans.Select(l => Regex.Match(l.NhomNo ?? "", @"\d").Value)
                    .Where(s => s.Length > 0).Select(int.Parse).DefaultIfEmpty(0).Max();
                var soNgay = loans.Select(l => Regex.Match(l.TinhTrangNo ?? "", @"\d+").Value)
                    .Where(s => s.Length > 0).Select(int.Parse).DefaultIfEmpty(0).Max();
                var dprr = loans.Sum(l => l.DPRR_DaTrich);
                SetCellText(cell, string.Join("\n",
                    $"Nợ nhóm {(nhom > 0 ? nhom.ToString() : "…")}, quá hạn {(soNgay > 0 ? soNgay.ToString() : "[...]")} ngày.",
                    $"Phát sinh NQH ngày {(ngayQH.Length > 0 ? ngayQH : "dd/mm/yyyy")}.",
                    $"DPRR cụ thể đã trích lập: {(dprr > 0 ? D(dprr) : "[...] triệu đồng")}."));
            }
            else if (label.StartsWith("nhận tài sản") && customer.TSBDs?.Count > 0)
            {
                SetCellText(cell, string.Join("\n", customer.TSBDs.Select((t, i) =>
                    (customer.TSBDs.Count > 1 ? $"TS{i + 1}: " : "") + t.MoTa)));
            }
        }

        FillTSBDTable01(body, customer, ngayDuNo);

        // Khởi kiện: "Vốn gốc: […] đồng" / "Lãi, Lãi phạt quá hạn: […] đồng"; "Khách hàng ……. (tên Bên được cấp tín dụng)"
        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            if (para.Ancestors<Table>().Any()) continue;
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrEmpty(text)) continue;
            var n = text;
            if (Regex.IsMatch(n, @"^\s*Vốn gốc\s*:", RegexOptions.IgnoreCase))
                n = Regex.Replace(n, @"\[…\]\s*đồng|\[\.\.\.\]\s*đồng", D(noGoc));
            else if (Regex.IsMatch(n, @"^\s*Lãi, Lãi phạt quá hạn\s*:", RegexOptions.IgnoreCase))
                n = Regex.Replace(n, @"\[…\]\s*đồng|\[\.\.\.\]\s*đồng", D(lth + lqh));
            if (tenKH.Length > 0)
                n = Regex.Replace(n, @"…+\.?\s*\(tên Bên được cấp tín dụng\)", _ => tenKH);
            if (!string.IsNullOrWhiteSpace(customer.TenBoPhan))
                n = Regex.Replace(n, @"\(Tên Đơn vị\s*…*\)", _ => customer.TenBoPhan);
            if (ngayQH.Length > 0 && Regex.IsMatch(n, @"^\s*Ngày dd/mm/yyyy, Khách hàng .* phát sinh quá hạn"))
                n = n.Replace("dd/mm/yyyy", ngayQH);
            if (n != text) SetParagraphText(para, n);
        }
    }

    /// <summary>BM-QTXLN.01: STT | TSBĐ | ĐG cấp TD | ĐG hiện nay | Vốn | LTH | LQH | Tổng — dòng "Tổng cộng" đứng trước TS1.</summary>
    private void FillTSBDTable01(Body body, CustomerData customer, string ngayDuNo)
    {
        var table = body.Descendants<Table>().FirstOrDefault(t =>
        {
            var cells = t.Elements<TableRow>().FirstOrDefault()?.Elements<TableCell>().ToList();
            return cells != null && cells.Count >= 2 && NormalizeLabel(GetCellText(cells[1])).StartsWith("tài sản bảo đảm");
        });
        if (table == null) return;

        foreach (var cell in table.Elements<TableRow>().First().Elements<TableCell>())
            foreach (var p in cell.Descendants<Paragraph>())
                if (string.Concat(p.Descendants<Text>().Select(t => t.Text)).Contains("Nghĩa vụ nợ đến hết ngày"))
                    ReplaceKeepRuns(p, "dd/mm/yyyy", ngayDuNo);

        var tsbds = customer.TSBDs ?? new List<TSBDData>();
        if (tsbds.Count == 0) return;

        var rows = table.Elements<TableRow>().ToList();
        var totalRow = rows.FirstOrDefault(r => r.Elements<TableCell>().Any(c => NormalizeLabel(GetCellText(c)) == "tổng cộng"));
        var tsRows = rows.Where(r => NormalizeLabel(GetCellText(r.Elements<TableCell>().First())).StartsWith("ts")).ToList();
        if (tsRows.Count == 0) return;

        var proto = tsRows[0];
        foreach (var extra in tsRows.Skip(1)) extra.Remove();

        OpenXmlElement after = proto;
        for (int i = 0; i < tsbds.Count; i++)
        {
            var ts = tsbds[i];
            var row = i == 0 ? proto : (TableRow)proto.CloneNode(true);
            if (i > 0) { after.InsertAfterSelf(row); after = row; }
            var c = row.Elements<TableCell>().ToList();
            var chu = CleanChuTS(ts.ChuTS);
            SetCellText(c[0], $"TS{i + 1}");
            if (c.Count > 1) SetCellText(c[1], chu.Length > 0 ? $"{ts.MoTa}\nCSH: {chu}" : ts.MoTa ?? "");
            if (c.Count > 2) SetCellText(c[2], FormatMoney(ts.DinhGiaChoVay));
            if (c.Count > 3) SetCellText(c[3], FormatMoney(ts.DinhGiaGanNhat));
            if (c.Count > 4) SetCellText(c[4], FormatMoney(ts.NghiaVu_NoGoc));
            if (c.Count > 5) SetCellText(c[5], FormatMoney(ts.NghiaVu_LaiTrongHan));
            if (c.Count > 6) SetCellText(c[6], FormatMoney(ts.NghiaVu_LaiQuaHan));
            if (c.Count > 7) SetCellText(c[7], FormatMoney(ts.NghiaVu_Tong));
        }

        if (totalRow != null)
        {
            var c = totalRow.Elements<TableCell>().ToList();
            int off = c.Count >= 8 ? 0 : 8 - c.Count;
            void Set(int col, decimal v) { if (col - off >= 0 && col - off < c.Count) SetCellText(c[col - off], FormatMoney(v)); }
            Set(2, tsbds.Sum(t => t.DinhGiaChoVay));
            Set(3, tsbds.Sum(t => t.DinhGiaGanNhat));
            Set(4, tsbds.Sum(t => t.NghiaVu_NoGoc));
            Set(5, tsbds.Sum(t => t.NghiaVu_LaiTrongHan));
            Set(6, tsbds.Sum(t => t.NghiaVu_LaiQuaHan));
            Set(7, tsbds.Sum(t => t.NghiaVu_Tong));
        }
    }
}
