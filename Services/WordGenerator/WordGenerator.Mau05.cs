using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.05 — Tờ trình thu nợ giải chấp một phần tài sản: phần tạo tờ trình.</summary>
public partial class WordGenerator
{
    /// <summary>
    /// BM-QTXLN.05: tên KH (ô FORMTEXT "Thông tin KH theo HĐTD"), "(ID: […])" và "chi nhánh […]" trong dòng V/v — điền theo từng run để giữ định dạng.
    /// </summary>
    private void FillKhachHang05(Body body, CustomerData customer, string tenKH, string chiNhanh)
    {
        var cnValue = Regex.Replace(chiNhanh ?? "", @"^\s*chi\s*nhánh\s*", "", RegexOptions.IgnoreCase).Trim();

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            var full = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (full.Contains("Thông tin KH theo HĐTD"))
                ReplaceKeepRuns(para, "Thông tin KH theo HĐTD", tenKH);

            if (!full.TrimStart().StartsWith("V/v", StringComparison.OrdinalIgnoreCase)) continue;

            var texts = para.Descendants<Text>().ToList();
            // Điền "[…]" (3 run: "[", "…", "]") đứng sau run có chữ anchor — phải làm trước khi gộp đoạn
            void FillBracket(Func<string, bool> anchor, string value)
            {
                if (string.IsNullOrWhiteSpace(value)) return;
                int a = texts.FindIndex(t => anchor(t.Text.Trim()));
                if (a < 0) return;
                int b = texts.FindIndex(a + 1, t => t.Text.Trim() == "[");
                if (b < 0 || b + 2 >= texts.Count) return;
                texts[b].Text = value;
                texts[b].Space = SpaceProcessingModeValues.Preserve;
                if (texts[b + 1].Text.Trim() is "…" or "...") texts[b + 1].Text = "";
                if (texts[b + 2].Text.Trim() == "]") texts[b + 2].Text = "";
            }

            // Điền chi nhánh […] khi cấu trúc run còn nguyên
            FillBracket(t => t.Equals("chi nhánh", StringComparison.OrdinalIgnoreCase), cnValue);
            // Chỉ điền ID riêng khi tên chưa kèm ID
            if (!tenKH.Contains("(ID:", StringComparison.OrdinalIgnoreCase))
                FillBracket(t => t.Equals("ID", StringComparison.OrdinalIgnoreCase), customer.MaKH ?? "");

            // tenKH đã có "(ID: …)" → bỏ placeholder "(ID: […])" của mẫu (sau khi đã điền chi nhánh)
            full = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            var n = full;
            if (tenKH.Contains("(ID:", StringComparison.OrdinalIgnoreCase))
                n = Regex.Replace(n, @"\s*\(\s*ID\s*:\s*\[?\s*…?\s*\]?\s*\)", "", RegexOptions.IgnoreCase);
            // Fallback nếu FillBracket không bắt được (run bị gộp / khác cấu trúc)
            if (cnValue.Length > 0 && Regex.IsMatch(n, @"chi\s*nhánh\s*\[\s*(?:…|\.{2,3})\s*\]", RegexOptions.IgnoreCase))
                n = Regex.Replace(n, @"chi\s*nhánh\s*\[\s*(?:…|\.{2,3})\s*\]", $"chi nhánh {cnValue}", RegexOptions.IgnoreCase);
            if (n != full) SetParagraphText(para, n);
        }
    }

    /// <summary>BM-QTXLN.05: bảng "Số tiền KH đã trả nợ" chưa có dữ liệu → ẩn (xóa dòng tiêu đề + bảng).</summary>
    private static void RemoveSoTienDaTra05(Body body)
    {
        var para = body.Descendants<Paragraph>().FirstOrDefault(p =>
            string.Concat(p.Descendants<Text>().Select(t => t.Text)).TrimStart()
                .StartsWith("Số tiền KH đã trả nợ", StringComparison.OrdinalIgnoreCase));
        if (para == null) return;
        if (para.NextSibling() is Table table)
            table.Remove();
        para.Remove();
    }

    /// <summary>
    /// BM-QTXLN.05: bảng TSBĐ "Thông tin TSBĐ | ĐG cho vay | ĐG gần nhất | Phạm vi bảo đảm | Dư nợ hiện tại" + TỔNG CỘNG.
    /// Nghĩa vụ (dư nợ hiện tại) đã được tính trong FillTSBDTable → TinhNghiaVuTSBD.
    /// </summary>
    private void FillTSBDTable05(Body body, CustomerData customer)
    {
        Table? table = null;
        foreach (var t in body.Descendants<Table>())
        {
            var first = t.Elements<TableRow>().FirstOrDefault();
            if (first == null) continue;
            var headerText = NormalizeLabel(string.Concat(first.Descendants<Text>().Select(x => x.Text)));
            if (headerText.StartsWith("thông tin tsbđ") && headerText.Contains("phạm vi bảo đảm"))
            {
                table = t;
                break;
            }
        }
        if (table == null) return;

        var rows = table.Elements<TableRow>().ToList();
        var totalRow = rows.FirstOrDefault(r => NormalizeLabel(GetCellText(r.Elements<TableCell>().First())).Contains("tổng cộng"));
        var dataRows = rows.Skip(1).TakeWhile(r => r != totalRow).ToList();
        if (dataRows.Count == 0) return;

        var tsbds = customer.TSBDs ?? new List<TSBDData>();
        var templateRow = dataRows[0];
        foreach (var r in dataRows.Skip(1))
            r.Remove();
        if (tsbds.Count == 0) return;

        OpenXmlElement insertAfter = templateRow;
        var protoRow = (TableRow)templateRow.CloneNode(true);
        for (int i = 0; i < tsbds.Count; i++)
        {
            var row = i == 0 ? templateRow : (TableRow)protoRow.CloneNode(true);
            if (i > 0)
            {
                insertAfter.InsertAfterSelf(row);
                insertAfter = row;
            }

            var ts = tsbds[i];
            var cells = row.Elements<TableCell>().ToList();
            var chu = CleanChuTS(ts.ChuTS);
            if (cells.Count > 0) SetCellText(cells[0], chu.Length > 0 ? $"{ts.MoTa}\nCSH: {chu}" : ts.MoTa ?? "");
            if (cells.Count > 1) SetCellText(cells[1], FormatMoney(ts.DinhGiaChoVay));
            // Cột "Định giá gần nhất" và "Phạm vi bảo đảm của tài sản": để trống cho chuyên viên nhập
            if (cells.Count > 2) SetCellText(cells[2], "");
            if (cells.Count > 3) SetCellText(cells[3], "");
            // Dư nợ hiện tại = dư nợ gốc (không thẻ) theo TSBĐ
            if (cells.Count > 4) SetCellText(cells[4], FormatMoney(ts.NghiaVu_NoGoc));
        }

        if (totalRow != null)
        {
            var cells = totalRow.Elements<TableCell>().ToList();
            if (cells.Count > 1) SetCellText(cells[1], FormatMoney(tsbds.Sum(t => t.DinhGiaChoVay)));
            if (cells.Count > 2) SetCellText(cells[2], "");
            if (cells.Count > 4) SetCellText(cells[4], FormatMoney(tsbds.Sum(t => t.NghiaVu_NoGoc)));
        }
    }

    /// <summary>
    /// BM-QTXLN.05: "Bảng so sánh thông tin dư nợ, TSBĐ trước và sau giải chấp" — điền phần Trước giải chấp
    /// (dư nợ khoản vay, tổng ĐG cho vay TSBĐ, tỷ lệ). Phần Sau giải chấp phụ thuộc số tiền nộp / TS giải chấp → để CV nhập.
    /// </summary>
    private void FillSoSanhGiaiChap05(Body body, CustomerData customer)
    {
        var table = body.Descendants<Table>().FirstOrDefault(t =>
            NormalizeLabel(string.Concat(t.Descendants<Text>().Select(x => x.Text))).Contains("bảng so sánh thông tin dư nợ"));
        if (table == null) return;

        var duNo = GetFillLoans(customer).Sum(l => l.NoGoc + l.LaiTrongHan + l.LaiQuaHan);
        var giaTriTS = customer.TSBDs?.Sum(t => t.DinhGiaChoVay) ?? 0;

        bool truoc = false;
        foreach (var row in table.Elements<TableRow>())
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count < 2) continue;

            var first = NormalizeLabel(GetCellText(cells[0]));
            if (first.Contains("trước giải chấp")) truoc = true;
            else if (first.Contains("sau giải chấp")) truoc = false;
            if (!truoc) continue;

            var label = NormalizeLabel(GetCellText(cells[^2]));
            var valueCell = cells[^1];
            if (label.Contains("dư nợ") && !label.Contains("tỷ lệ"))
                SetCellText(valueCell, FormatMoney(duNo));
            else if (label.Contains("giá trị tsbđ"))
                SetCellText(valueCell, FormatMoney(giaTriTS));
            else if (label.Contains("tỷ lệ") && giaTriTS > 0)
                SetCellText(valueCell, (duNo / giaTriTS * 100).ToString("N2") + "%");
        }
    }

    /// <summary>
    /// Chuyển các ô nhập FORMTEXT (tên KH…) thành chữ thường: bỏ nền xám của ô nhập, giữ nguyên chữ đã điền.
    /// </summary>
    private static void BoOFormText05(Body body)
    {
        var runs = body.Descendants<Run>().ToList();
        var remove = new List<Run>();
        for (int i = 0; i < runs.Count; i++)
        {
            if (runs[i].GetFirstChild<FieldChar>()?.FieldCharType?.Value != FieldCharValues.Begin) continue;

            int sep = -1, end = -1;
            var instr = new StringBuilder();
            for (int j = i + 1; j < runs.Count; j++)
            {
                var fc = runs[j].GetFirstChild<FieldChar>()?.FieldCharType?.Value;
                if (fc == FieldCharValues.Separate && sep < 0) sep = j;
                else if (fc == FieldCharValues.End) { end = j; break; }
                else if (fc == FieldCharValues.Begin) break; // field lồng nhau: bỏ qua
                if (sep < 0) instr.Append(string.Concat(runs[j].Elements<FieldCode>().Select(f => f.Text)));
            }
            if (end < 0 || sep < 0 || !instr.ToString().Contains("FORMTEXT", StringComparison.OrdinalIgnoreCase)) continue;

            for (int k = i; k <= sep; k++) remove.Add(runs[k]);
            remove.Add(runs[end]);
            i = end;
        }
        foreach (var r in remove) r.Remove();
    }

    /// <summary>Các bước riêng của mẫu 05 chạy sau các bảng chung.</summary>
    private void HoanThienMau05(Body body, CustomerData customer)
    {
        // bảng TSBĐ 5 cột (Phạm vi bảo đảm / Dư nợ hiện tại) + bảng so sánh trước/sau giải chấp
        FillTSBDTable05(body, customer);
        // Bảng so sánh trước/sau giải chấp (mục 2.1): chưa có dữ liệu → để trống (FillSoSanhGiaiChap05 tạm chưa dùng)
        RemoveSoTienDaTra05(body);
        BoOFormText05(body);
        // Tô vàng / xanh trong mẫu chỉ là ghi chú trường so sánh → bỏ khỏi tờ trình xuất ra
        foreach (var h in body.Descendants<Highlight>().ToList())
            h.Remove();
    }
}
