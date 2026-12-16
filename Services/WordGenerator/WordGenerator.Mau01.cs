using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.01 — Tờ trình đề xuất biện pháp xử lý nợ (khởi kiện, tố tụng, thi hành án, bán tài sản, thu giữ…): phần tạo tờ trình.</summary>
public partial class WordGenerator
{
    /// <summary>
    /// BM-QTXLN.01: dòng V/v, căn cứ HĐTD/HĐTC, bảng giới thiệu KH (số tiền vay = giải ngân – HĐTD – ngày ký),
    /// bảng TSBĐ (dòng Tổng cộng nằm trên các dòng TS), ô "Nhận tài sản" và số tiền khởi kiện.
    /// </summary>
    private void FillToTrinh01(Body body, CustomerData customer, string tenKH, string chiNhanh, string ngayDuNo)
    {
        FillVv01(body, customer, tenKH, chiNhanh);
        FillCanCu01(body, customer);

        var loans = GetFillLoans(customer);
        var noGoc = loans.Sum(l => l.NoGoc);
        var lth = loans.Sum(l => l.LaiTrongHan);
        var lqh = loans.Sum(l => l.LaiQuaHan);
        // Tổng thẻ = cộng từng chủ thẻ (KH + NLQ), không chỉ 1 dòng gộp
        var theGroups = GroupTheTinDungTheoChu(customer);
        var the = theGroups.Sum(g => g.Tong);
        static string D(decimal v) => $"{v:N0} đồng";
        // "Phát sinh NQH ngày …" = Ngày quá hạn (OVERDUE_DT) sớm nhất trong các khoản vay
        var ngayQH = loans
            .Select(l => ParseNgayQuaHan01(l.NgayQuaHan))
            .Where(d => d.HasValue)
            .OrderBy(d => d)
            .FirstOrDefault()?.ToString("dd/MM/yyyy")
            ?? loans.Select(l => (l.NgayQuaHan ?? "").Trim()).FirstOrDefault(s => s.Length > 0) ?? "";

        foreach (var row in body.Descendants<TableRow>().ToList())
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count != 2) continue;
            var label = NormalizeLabel(GetCellText(cells[0]));
            var cell = cells[1];

            if (label.StartsWith("tên khách hàng"))
            {
                // Cùng định dạng mọi mẫu: Ông/Bà + tên + (ID: mã); không ghi CCCD
                SetCellText(cell, string.IsNullOrWhiteSpace(tenKH) ? FormatDanhSachKhachHang(customer) : tenKH);
            }
            else if (label.StartsWith("địa chỉ") || label.StartsWith("địa chỉ/trụ sở"))
            {
                if (!string.IsNullOrWhiteSpace(customer.DiaChi))
                    SetCellText(cell, customer.DiaChi);
            }
            else if (label.StartsWith("ngành nghề"))
            {
                if (!string.IsNullOrWhiteSpace(customer.NganhNghe))
                    SetCellText(cell, customer.NganhNghe);
            }
            else if (label.StartsWith("số tiền vay"))
            {
                // Mẫu: "[…] đồng theo HĐTD số [...] ngày [...] Thời gian vay: …"
                // Nguồn: số tiền giải ngân (ORIG) tại thời điểm phát vay – số HĐTD – ngày ký
                var lines = loans
                    .Where(l => l.SoTienGiaiNgan > 0 || !string.IsNullOrEmpty(l.SoHDTD))
                    .Select(FormatSoTienVay01)
                    .Where(s => s.Length > 0)
                    .ToList();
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
                lines.AddRange(FormatDongTheTinDung01(customer, D));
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

        // Đồng nhất với mẫu 05/06: bỏ highlight vàng/xanh còn sót trong file mẫu
        foreach (var h in body.Descendants<Highlight>().ToList())
            h.Remove();
    }

    /// <summary>Đọc ngày quá hạn từ Excel (nhiều định dạng ngày).</summary>
    private static DateTime? ParseNgayQuaHan01(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        string[] fmts = { "dd/MM/yyyy", "d/M/yyyy", "dd/M/yyyy", "d/MM/yyyy", "yyyy-MM-dd", "M/d/yyyy" };
        if (DateTime.TryParseExact(raw.Trim(), fmts, null, System.Globalization.DateTimeStyles.None, out var d))
            return d;
        if (DateTime.TryParse(raw.Trim(), System.Globalization.CultureInfo.GetCultureInfo("vi-VN"),
                System.Globalization.DateTimeStyles.None, out d))
            return d;
        return null;
    }

    /// <summary>
    /// V/v: "Đề xuất... đối với khách hàng {Ông/Bà Tên (ID) và …} - tại chi nhánh …"
    /// (tenKH đã format sẵn từ FormatDanhSachKhachHang).
    /// </summary>
    private void FillVv01(Body body, CustomerData customer, string tenKH, string chiNhanh)
    {
        var ten = string.IsNullOrWhiteSpace(tenKH) ? FormatDanhSachKhachHang(customer) : tenKH.Trim();
        var cn = Regex.Replace(chiNhanh ?? "", @"^\s*chi\s*nhánh\s*", "", RegexOptions.IgnoreCase).Trim();
        var noiDung = ten.Length > 0
            ? $"Đề xuất... đối với khách hàng {ten} - tại chi nhánh {cn}"
            : $"Đề xuất... đối với khách hàng (ID: {customer.MaKH}) - tại chi nhánh {cn}";

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrEmpty(text)) continue;
            if (!text.TrimStart().StartsWith("V/v", StringComparison.OrdinalIgnoreCase)) continue;

            if (text.Contains("[Tên nội dung tờ trình]", StringComparison.OrdinalIgnoreCase))
            {
                ReplaceKeepRuns(para, "[Tên nội dung tờ trình]", noiDung);
                return;
            }

            // Fallback: thay toàn bộ phần sau "V/v:"
            var n = Regex.Replace(text, @"(V/v\s*:\s*).+$", m => m.Groups[1].Value + noiDung,
                RegexOptions.IgnoreCase | RegexOptions.Singleline);
            if (n != text) SetParagraphText(para, n);
            return;
        }
    }

    /// <summary>
    /// Một dòng "Số tiền vay": số tiền giải ngân tại thời điểm phát vay theo HĐTD số … ngày … (+ thời gian vay nếu có).
    /// </summary>
    private static string FormatSoTienVay01(LoanData l)
    {
        if (l.SoTienGiaiNgan <= 0 && string.IsNullOrEmpty(l.SoHDTD)) return "";
        var s = $"{l.SoTienGiaiNgan:N0} đồng";
        if (!string.IsNullOrEmpty(l.SoHDTD) && !l.TheoMaKH)
            s += $" theo HĐTD số {l.SoHDTD}";
        if (!string.IsNullOrEmpty(l.NgayKy))
            s += $" ngày {l.NgayKy}";
        if (!string.IsNullOrEmpty(l.ThoiHan))
            s += $". Thời gian vay: {l.ThoiHan}";
        return s;
    }

    /// <summary>
    /// Mẫu mới: "- Căn cứ HĐTD..... và các Văn bản sửa đổi bổ sung (nếu có);"
    /// và tương tự HĐTC. Nhiều HĐTD → chèn thêm dòng căn cứ.
    /// </summary>
    private void FillCanCu01(Body body, CustomerData customer)
    {
        var loans = GetFillLoans(customer)
            .Where(l => !string.IsNullOrEmpty(l.SoHDTD) && !l.TheoMaKH)
            .ToList();
        var hdtc = (customer.CanCuHDTC ?? "").Trim();

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            if (para.Ancestors<Table>().Any()) continue;
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrEmpty(text)) continue;

            // Chỉ dòng căn cứ đầu tờ trình: "- Căn cứ HĐTD....." / "- Căn cứ HĐTC....."
            // (bỏ qua các đoạn "Căn cứ điểm x khoản y…" ở phần đề xuất)
            var mHdtd = Regex.Match(text, @"^\s*[-–]?\s*Căn cứ\s+HĐTD\s*[.…\-\s]*", RegexOptions.IgnoreCase);
            var mHdtc = Regex.Match(text, @"^\s*[-–]?\s*Căn cứ\s+HĐTC\s*[.…\-\s]*", RegexOptions.IgnoreCase);
            if (!mHdtd.Success && !mHdtc.Success) continue;

            if (mHdtd.Success)
            {
                if (loans.Count == 0) continue;
                var first = loans[0];
                var n = $"- Căn cứ HĐTD số {first.SoHDTD}" +
                        (string.IsNullOrEmpty(first.NgayKy) ? "" : $" ngày {first.NgayKy}") +
                        " và các Văn bản sửa đổi bổ sung (nếu có);";
                SetParagraphText(para, n);

                var parent = para.Parent;
                if (parent != null && loans.Count > 1)
                {
                    var last = para;
                    for (int i = 1; i < loans.Count; i++)
                    {
                        var loan = loans[i];
                        var clone = (Paragraph)para.CloneNode(true);
                        SetParagraphText(clone,
                            $"- Căn cứ HĐTD số {loan.SoHDTD}" +
                            (string.IsNullOrEmpty(loan.NgayKy) ? "" : $" ngày {loan.NgayKy}") +
                            " và các Văn bản sửa đổi bổ sung (nếu có);");
                        parent.InsertAfter(clone, last);
                        last = clone;
                    }
                }
            }
            else if (hdtc.Length > 0)
            {
                SetParagraphText(para,
                    $"- Căn cứ HĐTC số {hdtc} và các Văn bản sửa đổi bổ sung (nếu có);");
            }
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
            // Cột "định giá hiện nay" để trống — CV tự điền
            if (c.Count > 3) SetCellText(c[3], "");
            // Vốn / LTH / LQH / Tổng: chỉ dư nợ khoản vay theo TSBĐ (không cộng thẻ tín dụng)
            if (c.Count > 4) SetCellText(c[4], FormatMoney(ts.NghiaVu_NoGoc));
            if (c.Count > 5) SetCellText(c[5], FormatMoney(ts.NghiaVu_LaiTrongHan));
            if (c.Count > 6) SetCellText(c[6], FormatMoney(ts.NghiaVu_LaiQuaHan));
            if (c.Count > 7) SetCellText(c[7], FormatMoney(ts.NghiaVu_Tong));
        }

        if (totalRow != null)
        {
            var c = totalRow.Elements<TableCell>().ToList();
            int off = c.Count >= 8 ? 0 : 8 - c.Count;
            void Set(int col, string text)
            {
                if (col - off >= 0 && col - off < c.Count) SetCellText(c[col - off], text);
            }
            Set(2, FormatMoney(tsbds.Sum(t => t.DinhGiaChoVay)));
            Set(3, ""); // không điền định giá hiện nay
            Set(4, FormatMoney(tsbds.Sum(t => t.NghiaVu_NoGoc)));
            Set(5, FormatMoney(tsbds.Sum(t => t.NghiaVu_LaiTrongHan)));
            Set(6, FormatMoney(tsbds.Sum(t => t.NghiaVu_LaiQuaHan)));
            Set(7, FormatMoney(tsbds.Sum(t => t.NghiaVu_Tong)));
        }
    }
}
