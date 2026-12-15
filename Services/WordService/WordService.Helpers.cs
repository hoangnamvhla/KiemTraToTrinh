using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>Hàm dùng chung: đọc số tiền / ngày, chuẩn hóa chữ, đọc bảng.</summary>
public partial class WordService
{
    private static Dictionary<int, TableCell> CellsByGridColumn(List<TableCell> cells)
    {
        var map = new Dictionary<int, TableCell>();
        int col = 0;
        foreach (var c in cells)
        {
            map[col] = c;
            col += Math.Max(1, c.TableCellProperties?.GridSpan?.Val?.Value ?? 1);
        }
        return map;
    }

    /// <summary>
    /// Bảng có ghi "ĐVT: Triệu đồng" (trong vài đoạn ngay trước bảng hoặc dòng đầu bảng).
    /// </summary>
    private bool HasTrieuDongUnit(Table table)
    {
        static bool IsUnit(string t)
        {
            var s = Regex.Replace(t.Normalize(System.Text.NormalizationForm.FormC).ToLower(), @"\s+", " ");
            return Regex.IsMatch(s, @"(đvt|đơn vị tính|đơn vị)\s*:?\s*(triệu|trđ|tr\.?\s*đ)")
                || Regex.IsMatch(s, @"\(\s*(trđ|tr\.?\s*đ|triệu đồng)\s*\)");
        }

        int checkedParas = 0;
        for (var el = table.PreviousSibling(); el != null && checkedParas < 3; el = el.PreviousSibling())
        {
            if (el is Table) break;
            if (el is not Paragraph p) continue;
            var text = string.Concat(p.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (IsUnit(text)) return true;
            checkedParas++;
        }

        return table.Elements<TableRow>().Take(2)
            .Any(r => IsUnit(string.Concat(r.Descendants<Text>().Select(t => t.Text))));
    }

    /// <summary>
    /// Số tiền trong ô: "x trđ" luôn đổi ra đồng; bảng ĐVT triệu đồng thì nhân 1.000.000.
    /// </summary>
    private decimal ParseMoney(string rawText, bool trieuDong)
    {
        if (string.IsNullOrWhiteSpace(rawText)) return 0;
        if (TrieuDongRegex.IsMatch(rawText))
            return ParseNumber(ConvertTrieuDong(rawText));
        if (!trieuDong)
            return ParseNumber(rawText);

        var num = Regex.Match(rawText, @"\d[\d.,]*").Value.TrimEnd('.', ',');
        return TryParseVietnameseNumber(num, out var trieu) ? Math.Round(trieu * 1_000_000m, 0) : 0;
    }

    private string GetTextWithLineBreaks(Body body)
    {
        var sb = new StringBuilder();
        foreach (var element in body.Elements())
        {
            if (element is Paragraph para)
            {
                var text = string.Join("", para.Descendants<Text>().Select(t => t.Text)).Trim();
                if (!string.IsNullOrWhiteSpace(text)) sb.AppendLine(text);
            }
            else if (element is Table table)
            {
                foreach (var row in table.Elements<TableRow>())
                {
                    var cellTexts = row.Elements<TableCell>().Select(c => GetCellText(c)).Where(t => !string.IsNullOrWhiteSpace(t)).ToList();
                    if (cellTexts.Count > 0) sb.AppendLine(string.Join(" | ", cellTexts));
                }
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// "16.036 trđ" → "16.036.000.000", "8.503,9 trđ" → "8.503.900.000" (để so với số đồng trong Excel).
    /// </summary>
    internal static string ConvertTrieuDong(string text)
    {
        if (string.IsNullOrEmpty(text) || !TrieuDongRegex.IsMatch(text)) return text;

        return TrieuDongRegex.Replace(text, m =>
        {
            var raw = m.Groups[1].Value.TrimEnd('.', ',');
            if (!TryParseVietnameseNumber(raw, out var trieu)) return m.Value;
            var dong = Math.Round(trieu * 1_000_000m, 0);
            return dong.ToString("#,##0", System.Globalization.CultureInfo.InvariantCulture).Replace(",", ".");
        });
    }

    /// <summary>
    /// Số kiểu Việt Nam: "." phân cách nghìn, "," thập phân. Chấp nhận cả kiểu "8,503.9".
    /// </summary>
    private static bool TryParseVietnameseNumber(string raw, out decimal value)
    {
        string intPart = raw, fracPart = "";
        int lastDot = raw.LastIndexOf('.'), lastComma = raw.LastIndexOf(',');

        if (lastDot >= 0 && lastComma >= 0)
        {
            int dec = Math.Max(lastDot, lastComma);
            intPart = raw[..dec];
            fracPart = raw[(dec + 1)..];
        }
        else if (lastComma >= 0)
        {
            // "16,036" / "1,234,567" (nhóm 3 số) là phân cách nghìn; "128,7" là thập phân
            if (!Regex.IsMatch(raw, @"^\d{1,3}(,\d{3})+$"))
            {
                intPart = raw[..lastComma];
                fracPart = raw[(lastComma + 1)..];
            }
        }
        else if (lastDot >= 0)
        {
            // "8.5" là thập phân; "16.036" / "1.234.567" là phân cách nghìn
            if (!Regex.IsMatch(raw, @"^\d{1,3}(\.\d{3})+$"))
            {
                intPart = raw[..lastDot];
                fracPart = raw[(lastDot + 1)..];
            }
        }

        intPart = intPart.Replace(".", "").Replace(",", "");
        var s = fracPart.Length > 0 ? $"{intPart}.{fracPart}" : intPart;
        return decimal.TryParse(s, System.Globalization.NumberStyles.AllowDecimalPoint,
            System.Globalization.CultureInfo.InvariantCulture, out value);
    }

    private string CleanText(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return Regex.Replace(text, @"\s+", " ").Trim();
    }

    private decimal ParseNumber(string value)
    {
        if (string.IsNullOrEmpty(value)) return 0;
        var numStr = Regex.Match(value, @"[\d.,]+").Value.Replace(",", "").Replace(".", "");
        return decimal.TryParse(numStr, out var result) ? result : 0;
    }

    private string GetOriginalNumber(string value)
    {
        if (string.IsNullOrEmpty(value)) return "";
        var match = Regex.Match(value, @"[\d.,]+");
        return match.Success ? match.Value : "";
    }

    private string NormalizeVietnamese(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var normalized = text.Normalize(System.Text.NormalizationForm.FormD);
        var sb = new StringBuilder();
        foreach (var c in normalized)
        {
            if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }
        return sb.ToString().ToLower().Replace("đ", "d");
    }

    private static string NormalizeDate(string d) =>
        DateTime.TryParseExact(d.Trim(), new[] { "d/M/yyyy", "dd/MM/yyyy" }, null, System.Globalization.DateTimeStyles.None, out var dt)
            ? dt.ToString("dd/MM/yyyy") : d.Trim();

    private string NormalizeSpaces(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return Regex.Replace(text, @"\s+", " ").Trim();
    }
}
