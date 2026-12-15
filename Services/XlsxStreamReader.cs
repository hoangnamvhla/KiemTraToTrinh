using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace KiemTraToTrinh.Services;

/// <summary>
/// Đọc file Excel rất lớn (hàng trăm MB, nhiều sheet) theo luồng — không nạp cả workbook vào RAM như ClosedXML.
/// Chỉ giữ các dòng có cột khóa thuộc danh sách mã cần tìm; các sheet đọc lần lượt và dừng khi đã thấy đủ mã.
/// </summary>
internal static class XlsxStreamReader
{
    private readonly record struct RawCell(int Col, string? Type, string Value);

    /// <summary>
    /// Trả về các dòng khớp (tên cột → giá trị chuỗi). Ô số trả về dạng InvariantCulture (số nguyên không có ".0").
    /// Sheet không có dòng tiêu đề (dữ liệu nối tiếp sheet trước) dùng lại tiêu đề của sheet trước.
    /// </summary>
    public static List<Dictionary<string, string>> ReadRows(
        string path, string keyColumn, IReadOnlyCollection<string> wantedColumns, HashSet<string> keys)
    {
        var result = new List<Dictionary<string, string>>();
        if (keys.Count == 0) return result;

        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var doc = SpreadsheetDocument.Open(fs, false);
        var wbPart = doc.WorkbookPart;
        if (wbPart?.Workbook.Sheets == null) return result;

        var sheetParts = wbPart.Workbook.Sheets.Elements<Sheet>()
            .Select(s => s.Id?.Value is string id ? wbPart.GetPartById(id) as WorksheetPart : null)
            .Where(p => p != null)
            .Cast<WorksheetPart>()
            .ToList();
        var sstPart = wbPart.SharedStringTablePart;

        // B1: dòng đầu mỗi sheet (để nhận diện tiêu đề)
        var firstRows = sheetParts.Select(ReadFirstRow).ToList();

        // B2: một lượt bảng chuỗi dùng chung — dịch tiêu đề + tìm chỉ số chuỗi chứa mã cần tìm
        var headerIdx = new HashSet<int>(firstRows.SelectMany(r => r).Where(c => c.Type == "s")
            .Select(c => int.TryParse(c.Value, out var i) ? i : -1));
        var sst = new Dictionary<int, string>();
        var keyIdx = new HashSet<int>();
        ScanSharedStrings(sstPart, (i, text) =>
        {
            if (headerIdx.Contains(i)) sst[i] = text;
            if (ContainsKey(text, keys)) keyIdx.Add(i);
        });

        // B3: quét từng sheet, giữ dòng có cột khóa khớp
        Dictionary<string, int>? colMap = null;
        var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var matchedRows = new List<(List<RawCell> Cells, Dictionary<string, int> Map)>();

        for (int si = 0; si < sheetParts.Count; si++)
        {
            var headerMap = BuildHeaderMap(firstRows[si], sst);
            bool hasHeader = headerMap.ContainsKey(keyColumn);
            if (hasHeader) colMap = headerMap;
            if (colMap == null || !colMap.TryGetValue(keyColumn, out var keyCol)) continue;
            var map = colMap;

            bool first = true;
            int startCount = matchedRows.Count;
            var keepCols = wantedColumns.Append(keyColumn)
                .Where(map.ContainsKey).Select(n => map[n]).ToHashSet();
            ForEachRow(sheetParts[si], keepCols, cells =>
            {
                if (first) { first = false; if (hasHeader) return true; }
                var keyCell = cells.FirstOrDefault(c => c.Col == keyCol);
                if (keyCell.Value == null) return true;

                bool hit = keyCell.Type == "s"
                    ? int.TryParse(keyCell.Value, out var idx) && keyIdx.Contains(idx)
                    : ContainsKey(NormalizeNumber(keyCell.Value, keyCell.Type), keys);
                if (hit) matchedRows.Add((cells, map));
                return true;
            });

            // Dịch mã của các dòng vừa khớp để biết đã đủ chưa (mã thường là chuỗi dùng chung)
            if (si == sheetParts.Count - 1) break;
            var newRows = matchedRows.Skip(startCount).ToList();
            foreach (var (cells, m) in newRows)
            {
                var kc = cells.FirstOrDefault(c => c.Col == m[keyColumn]);
                if (kc.Type == "s") continue;
                foreach (var t in SplitKeys(NormalizeNumber(kc.Value, kc.Type)))
                    if (keys.Contains(t)) found.Add(t);
            }
            var pendingIdx = newRows.Select(r => r.Cells.FirstOrDefault(c => c.Col == r.Map[keyColumn]))
                .Where(c => c.Type == "s" && int.TryParse(c.Value, out _)).Select(c => int.Parse(c.Value)).ToHashSet();
            if (pendingIdx.Count > 0)
                ScanSharedStrings(sstPart, (i, text) =>
                {
                    if (!pendingIdx.Contains(i)) return;
                    foreach (var t in SplitKeys(text))
                        if (keys.Contains(t)) found.Add(t);
                });

            if (keys.All(found.Contains)) break;
        }

        if (matchedRows.Count == 0) return result;

        // B4: dịch các ô chuỗi của dòng khớp
        var need = new HashSet<int>(matchedRows.SelectMany(r => r.Cells).Where(c => c.Type == "s")
            .Select(c => int.TryParse(c.Value, out var i) ? i : -1));
        need.ExceptWith(sst.Keys);
        if (need.Count > 0)
            ScanSharedStrings(sstPart, (i, text) => { if (need.Contains(i)) sst[i] = text; });

        foreach (var (cells, map) in matchedRows)
        {
            var row = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var name in wantedColumns.Append(keyColumn))
            {
                if (!map.TryGetValue(name, out var col)) continue;
                var cell = cells.FirstOrDefault(c => c.Col == col);
                row[name] = cell.Value == null ? "" : Resolve(cell, sst);
            }
            result.Add(row);
        }
        return result;
    }

    /// <summary>Tên các cột có trong dòng tiêu đề của sheet đầu tiên.</summary>
    public static HashSet<string> ReadHeader(string path)
    {
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var doc = SpreadsheetDocument.Open(fs, false);
        var wbPart = doc.WorkbookPart;
        var sheet = wbPart?.Workbook.Sheets?.Elements<Sheet>().FirstOrDefault();
        if (wbPart == null || sheet?.Id?.Value == null || wbPart.GetPartById(sheet.Id.Value) is not WorksheetPart ws)
            return new HashSet<string>();
        var first = ReadFirstRow(ws);
        var idx = first.Where(c => c.Type == "s").Select(c => int.Parse(c.Value)).ToHashSet();
        var sst = new Dictionary<int, string>();
        ScanSharedStrings(wbPart.SharedStringTablePart, (i, t) => { if (idx.Contains(i)) sst[i] = t; });
        return BuildHeaderMap(first, sst).Keys.ToHashSet(StringComparer.OrdinalIgnoreCase);
    }

    private static Dictionary<string, int> BuildHeaderMap(List<RawCell> cells, Dictionary<int, string> sst)
    {
        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in cells)
        {
            // Trùng tên cột: lấy cột sau cùng (giống cách đọc ClosedXML cũ)
            var name = Resolve(c, sst).Trim();
            if (name.Length > 0) map[name] = c.Col;
        }
        return map;
    }

    private static string Resolve(RawCell c, Dictionary<int, string> sst)
    {
        if (c.Type == "s")
            return int.TryParse(c.Value, out var i) && sst.TryGetValue(i, out var s) ? s.Trim() : "";
        if (c.Type == "b") return c.Value == "1" ? "TRUE" : "FALSE";
        return NormalizeNumber(c.Value, c.Type).Trim();
    }

    private static string NormalizeNumber(string value, string? type)
    {
        if (type is "str" or "inlineStr" or "s" or "e") return value;
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var d) &&
            !double.IsNaN(d) && !double.IsInfinity(d))
        {
            if (Math.Abs(d % 1) < 1e-9 && Math.Abs(d) < 9e15)
                return ((long)Math.Truncate(d)).ToString(CultureInfo.InvariantCulture);
            return d.ToString(CultureInfo.InvariantCulture);
        }
        return value;
    }

    private static IEnumerable<string> SplitKeys(string text) =>
        text.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries).Select(t => t.Trim()).Where(t => t.Length > 0);

    private static bool ContainsKey(string text, HashSet<string> keys)
    {
        if (string.IsNullOrEmpty(text) || text.Length > 400) return false;
        foreach (var t in SplitKeys(text))
            if (keys.Contains(t)) return true;
        return false;
    }

    private static readonly System.Xml.XmlReaderSettings XmlSettings = new()
    {
        DtdProcessing = System.Xml.DtdProcessing.Prohibit,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        CloseInput = true
    };

    /// <summary>Đọc nội dung &lt;si&gt;/&lt;is&gt; (gộp các &lt;t&gt;, bỏ phiên âm &lt;rPh&gt;); reader đang ở thẻ mở, kết thúc tại thẻ đóng.</summary>
    private static string ReadRichText(System.Xml.XmlReader reader, System.Text.StringBuilder sb)
    {
        sb.Clear();
        if (reader.IsEmptyElement) return "";
        int depth = reader.Depth;
        reader.Read();
        while (!(reader.NodeType == System.Xml.XmlNodeType.EndElement && reader.Depth == depth) && !reader.EOF)
        {
            if (reader.NodeType == System.Xml.XmlNodeType.Element && reader.LocalName == "rPh") { reader.Skip(); continue; }
            if (reader.NodeType == System.Xml.XmlNodeType.Element && reader.LocalName == "t")
            {
                sb.Append(reader.ReadElementContentAsString());
                continue;
            }
            reader.Read();
        }
        return sb.ToString();
    }

    private static void ScanSharedStrings(SharedStringTablePart? part, Action<int, string> onItem)
    {
        if (part == null) return;
        using var reader = System.Xml.XmlReader.Create(part.GetStream(FileMode.Open, FileAccess.Read), XmlSettings);
        var sb = new System.Text.StringBuilder();
        int i = 0;
        while (reader.Read())
        {
            if (reader.NodeType == System.Xml.XmlNodeType.Element && reader.LocalName == "si")
                onItem(i++, ReadRichText(reader, sb));
        }
    }

    private static List<RawCell> ReadFirstRow(WorksheetPart part)
    {
        List<RawCell>? first = null;
        ForEachRow(part, null, cells => { first = cells; return false; });
        return first ?? new List<RawCell>();
    }

    /// <summary>
    /// Duyệt dòng theo luồng (XmlReader thô — nhanh hơn nhiều so với OpenXmlReader); onRow trả false để dừng.
    /// keepCols: chỉ giữ giá trị các cột này (null = giữ tất cả).
    /// </summary>
    private static void ForEachRow(WorksheetPart part, HashSet<int>? keepCols, Func<List<RawCell>, bool> onRow)
    {
        using var reader = System.Xml.XmlReader.Create(part.GetStream(FileMode.Open, FileAccess.Read), XmlSettings);
        var sb = new System.Text.StringBuilder();
        List<RawCell>? cells = null;
        int col = 0;
        string? type = null;

        while (reader.Read())
        {
            if (reader.NodeType == System.Xml.XmlNodeType.Element)
            {
                switch (reader.LocalName)
                {
                    case "row":
                        cells = new List<RawCell>();
                        col = 0;
                        if (reader.IsEmptyElement)
                        {
                            if (!onRow(cells)) return;
                            cells = null;
                        }
                        break;
                    case "c":
                        type = reader.GetAttribute("t");
                        var refCol = ColumnFromRef(reader.GetAttribute("r"));
                        col = refCol > 0 ? refCol : col + 1;
                        break;
                    case "v":
                        if (cells != null && (keepCols == null || keepCols.Contains(col)))
                            cells.Add(new RawCell(col, type, reader.ReadElementContentAsString()));
                        break;
                    case "is":
                        if (cells != null && (keepCols == null || keepCols.Contains(col)))
                            cells.Add(new RawCell(col, "inlineStr", ReadRichText(reader, sb)));
                        break;
                }
            }
            else if (reader.NodeType == System.Xml.XmlNodeType.EndElement && reader.LocalName == "row" && cells != null)
            {
                if (!onRow(cells)) return;
                cells = null;
            }
        }
    }

    private static int ColumnFromRef(string? cellRef)
    {
        if (string.IsNullOrEmpty(cellRef)) return 0;
        int col = 0;
        foreach (var ch in cellRef)
        {
            if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 'A' + 1);
            else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 'a' + 1);
            else break;
        }
        return col;
    }
}
