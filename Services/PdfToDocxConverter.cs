using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using PdfPage = UglyToad.PdfPig.Content.Page;
using PdfWord = UglyToad.PdfPig.Content.Word;

namespace KiemTraToTrinh.Services;

/// <summary>
/// Dựng lại tờ trình PDF (xuất từ Word) thành .docx: bảng được tái tạo từ các đường kẻ ô,
/// phần chữ ngoài bảng thành đoạn văn — để WordService đọc như file Word.
/// </summary>
public static class PdfToDocxConverter
{
    private const double LineTol = 2.5;
    private const double EdgeTol = 1.5;

    private sealed record VSeg(double X, double Bottom, double Top);

    private sealed class RowItem
    {
        public double Top;
        public double Bottom;
        public List<List<string>> Cells = new();
    }

    private sealed class TextItem
    {
        public double Top;
        public string Text = "";
    }

    public static string Convert(string pdfPath)
    {
        var tempDocx = Path.Combine(Path.GetTempPath(), $"pdf_{Guid.NewGuid():N}.docx");

        using var pdf = PdfDocument.Open(pdfPath);
        using var doc = WordprocessingDocument.Create(tempDocx, WordprocessingDocumentType.Document);
        var mainPart = doc.AddMainDocumentPart();
        var body = new Body();
        mainPart.Document = new Document(body);

        Table? lastTable = null;
        double lastRowBottom = 0;

        foreach (var page in pdf.GetPages())
        {
            var items = ReadPage(page);
            bool firstOnPage = true;

            foreach (var item in items)
            {
                if (item is TextItem text)
                {
                    body.AppendChild(MakeParagraph(text.Text));
                    lastTable = null;
                }
                else if (item is RowItem row)
                {
                    // Cùng bảng nếu dòng liền kề, hoặc bảng nối tiếp từ trang trước
                    bool continues = lastTable != null &&
                        (firstOnPage || Math.Abs(lastRowBottom - row.Top) <= 3);
                    if (!continues)
                    {
                        lastTable = new Table();
                        body.AppendChild(lastTable);
                    }
                    lastTable!.AppendChild(MakeRow(row));
                    lastRowBottom = row.Bottom;
                }
                firstOnPage = false;
            }
        }

        mainPart.Document.Save();
        return tempDocx;
    }

    private static List<object> ReadPage(PdfPage page)
    {
        var (vSegs, yBounds) = ReadRulings(page);

        // Bỏ header/footer lặp lại của trang
        var words = page.GetWords()
            .Where(w => !string.IsNullOrWhiteSpace(w.Text))
            .Where(w => w.BoundingBox.Bottom < page.Height * 0.935 && w.BoundingBox.Top > 60)
            .ToList();
        words = RemoveFootnotes(words);

        var rows = new List<RowItem>();
        var used = new HashSet<PdfWord>();

        for (int i = 0; i + 1 < yBounds.Count; i++)
        {
            double top = yBounds[i], bottom = yBounds[i + 1];
            if (top - bottom < 4) continue;
            double mid = (top + bottom) / 2;

            var xs = ClusterValues(vSegs
                .Where(v => v.Bottom - EdgeTol <= mid && v.Top + EdgeTol >= mid)
                .Select(v => v.X), 2.0);
            if (xs.Count < 2) continue;

            var row = new RowItem { Top = top, Bottom = bottom };
            for (int c = 0; c + 1 < xs.Count; c++)
            {
                double left = xs[c], right = xs[c + 1];
                if (right - left < 3) continue;

                var cellWords = words.Where(w =>
                {
                    var cx = (w.BoundingBox.Left + w.BoundingBox.Right) / 2;
                    var cy = (w.BoundingBox.Bottom + w.BoundingBox.Top) / 2;
                    return cx >= left && cx < right && cy <= top && cy > bottom;
                }).ToList();

                foreach (var w in cellWords) used.Add(w);
                row.Cells.Add(GroupLines(cellWords));
            }
            if (row.Cells.Count > 0)
                rows.Add(row);
        }

        var texts = GroupLinesWithTop(words.Where(w => !used.Contains(w)))
            .Select(l => new TextItem { Top = l.Top, Text = l.Text });

        return rows.Cast<object>()
            .Concat(texts)
            .OrderByDescending(o => o is RowItem r ? r.Top : ((TextItem)o).Top)
            .ToList();
    }

    private static double FontSize(PdfWord w) => w.Letters.Count > 0 ? w.Letters.Average(l => l.PointSize) : 0;

    /// <summary>
    /// Bỏ số chú thích (chữ nhỏ ¹²³ trong ô/nhãn) và đoạn chú thích cuối trang — nếu không,
    /// số chú thích lẫn vào giá trị ô và đoạn chú thích chen giữa làm bảng sang trang bị cắt đôi.
    /// </summary>
    private static List<PdfWord> RemoveFootnotes(List<PdfWord> words)
    {
        if (words.Count == 0) return words;

        double bodySize = words.SelectMany(w => w.Letters)
            .GroupBy(l => Math.Round(l.PointSize, 1))
            .OrderByDescending(g => g.Count())
            .First().Key;
        if (bodySize <= 0) return words;

        var bodyWords = words.Where(w => FontSize(w) >= bodySize * 0.9).ToList();
        double bodyBottom = bodyWords.Count > 0 ? bodyWords.Min(w => w.BoundingBox.Bottom) : 0;

        return words.Where(w =>
        {
            var size = FontSize(w);
            if (size >= bodySize * 0.9) return true;
            if (size < bodySize * 0.75 && w.Text.Length <= 2 && w.Text.All(char.IsDigit)) return false;
            return w.BoundingBox.Top >= bodyBottom;
        }).ToList();
    }

    /// <summary>
    /// Viền ô bảng trong PDF xuất từ Word là các hình chữ nhật rất mảnh (ngang/dọc).
    /// </summary>
    private static (List<VSeg> VSegs, List<double> YBounds) ReadRulings(PdfPage page)
    {
        var vSegs = new List<VSeg>();
        var ys = new List<double>();
        var hSegs = new List<(double Y, double Left, double Right)>();

        foreach (var path in page.ExperimentalAccess.Paths)
        {
            foreach (var sub in path)
            {
                var bb = sub.GetBoundingRectangle();
                if (bb == null) continue;
                var r = bb.Value;

                if (r.Width < 2 && r.Height > 3)
                    vSegs.Add(new VSeg((r.Left + r.Right) / 2, r.Bottom, r.Top));
                else if (r.Height < 2 && r.Width > 3)
                    hSegs.Add(((r.Bottom + r.Top) / 2, r.Left, r.Right));
            }
        }

        foreach (var v in vSegs)
        {
            ys.Add(v.Bottom);
            ys.Add(v.Top);
        }

        // Chỉ lấy đường ngang nằm trong vùng có đường dọc (bỏ đường header/footer)
        foreach (var h in hSegs)
        {
            if (vSegs.Any(v => v.X >= h.Left - EdgeTol && v.X <= h.Right + EdgeTol &&
                               h.Y >= v.Bottom - EdgeTol && h.Y <= v.Top + EdgeTol))
                ys.Add(h.Y);
        }

        var bounds = ClusterValues(ys, EdgeTol);
        bounds.Reverse();
        return (vSegs, bounds);
    }

    private static List<double> ClusterValues(IEnumerable<double> values, double tol)
    {
        var sorted = values.OrderBy(v => v).ToList();
        var result = new List<double>();
        foreach (var v in sorted)
        {
            if (result.Count == 0 || v - result[^1] > tol)
                result.Add(v);
        }
        return result;
    }

    private static List<string> GroupLines(IEnumerable<PdfWord> words)
        => GroupLinesWithTop(words).Select(l => l.Text).ToList();

    private static List<(double Top, string Text)> GroupLinesWithTop(IEnumerable<PdfWord> words)
    {
        var lines = new List<(double Baseline, double Top, List<PdfWord> Words)>();
        foreach (var w in words.OrderByDescending(w => w.BoundingBox.Bottom))
        {
            var idx = lines.FindIndex(l => Math.Abs(l.Baseline - w.BoundingBox.Bottom) <= LineTol);
            if (idx < 0)
                lines.Add((w.BoundingBox.Bottom, w.BoundingBox.Top, new List<PdfWord> { w }));
            else
                lines[idx].Words.Add(w);
        }

        // PDF có thể chứa dấu tiếng Việt dạng tách rời (a + dấu sắc) — chuẩn hóa để so chuỗi đúng
        return lines
            .OrderByDescending(l => l.Baseline)
            .Select(l => (l.Top, string.Join(" ", l.Words.OrderBy(w => w.BoundingBox.Left).Select(w => w.Text))
                .Normalize(System.Text.NormalizationForm.FormC)))
            .ToList();
    }

    private static Paragraph MakeParagraph(string text)
        => new(new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve }));

    private static TableRow MakeRow(RowItem row)
    {
        var tr = new TableRow();
        foreach (var cellLines in row.Cells)
        {
            var tc = new TableCell();
            if (cellLines.Count == 0)
                tc.AppendChild(new Paragraph());
            else
                foreach (var line in cellLines)
                    tc.AppendChild(MakeParagraph(line));
            tr.AppendChild(tc);
        }
        return tr;
    }
}
