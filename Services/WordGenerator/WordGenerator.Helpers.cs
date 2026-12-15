using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>Hàm dùng chung: định dạng số/chữ, thao tác ô bảng, thay chữ trong đoạn văn.</summary>
public partial class WordGenerator
{
    /// <summary>Gộp chữ đoạn văn vào run đầu (giống ReplaceInParagraphs).</summary>
    private static void SetParagraphText(Paragraph para, string text)
    {
        var texts = para.Descendants<Text>().ToList();
        if (texts.Count == 0) return;
        texts[0].Text = text;
        texts[0].Space = SpaceProcessingModeValues.Preserve;
        for (int i = 1; i < texts.Count; i++)
            texts[i].Text = "";
    }

    /// <summary>Thay chuỗi trong từng run (giữ tab / định dạng); chuỗi nằm vắt nhiều run thì gộp đoạn.</summary>
    private static void ReplaceKeepRuns(Paragraph para, string oldValue, string newValue)
    {
        bool done = false;
        foreach (var t in para.Descendants<Text>())
        {
            if (t.Text.Contains(oldValue))
            {
                t.Text = t.Text.Replace(oldValue, newValue);
                done = true;
            }
        }
        if (done) return;
        var full = string.Concat(para.Descendants<Text>().Select(t => t.Text));
        if (full.Contains(oldValue))
            SetParagraphText(para, full.Replace(oldValue, newValue));
    }

    private static string CleanChuTS(string? chuTS) =>
        Regex.Replace(chuTS ?? "", @"\(\d+\)", "").Trim();

    private static string NormalizeLabel(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        text = text.Normalize(NormalizationForm.FormC);
        return Regex.Replace(text, @"\s+", " ").Trim().ToLowerInvariant();
    }

    private string ToTitleCase(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var words = text.ToLower().Split(' ');
        for (int i = 0; i < words.Length; i++)
        {
            if (words[i].Length > 0)
                words[i] = char.ToUpper(words[i][0]) + words[i].Substring(1);
        }
        return string.Join(" ", words);
    }

    private string FormatMoney(decimal value, bool zeroAsZero = false)
    {
        if (value == 0)
            return zeroAsZero ? "0 đồng" : "";
        return value.ToString("N0") + " đồng";
    }

    private string FormatMoneyWithWords(decimal value)
    {
        if (value == 0) return "";
        return $"{value:N0} đồng (Bằng chữ: {NumberToWords(value)})";
    }

    private string ExtractContractNumber(string canCu)
    {
        if (string.IsNullOrEmpty(canCu)) return "";
        var match = Regex.Match(canCu, @"(\d+)");
        return match.Success ? match.Groups[1].Value : "";
    }

    private string ExtractContractDate(string canCu)
    {
        if (string.IsNullOrEmpty(canCu)) return "";
        var match = Regex.Match(canCu, @"(\d{2}/\d{2}/\d{4})");
        return match.Success ? match.Groups[1].Value : "";
    }

    private string GetCellText(TableCell cell)
    {
        return string.Join("", cell.Descendants<Text>().Select(t => t.Text)).Trim();
    }

    /// <summary>
    /// Xóa placeholder mẫu (... / […] / [Thẻ TD n] ...) còn lại trong bảng khi không có dữ liệu.
    /// </summary>
    private void ClearTablePlaceholders(Body body)
    {
        foreach (var table in body.Descendants<Table>())
        {
            foreach (var cell in table.Descendants<TableCell>())
            {
                if (IsPlaceholderText(GetCellText(cell)))
                    SetCellText(cell, "");
            }
        }
    }

    private static bool IsPlaceholderText(string text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        var t = text.Trim();

        // ..., …, ……
        if (Regex.IsMatch(t, @"^[\.…]{1,}$"))
            return true;

        // […], [...], [HĐTD số 1], [Thẻ TD 2], [Thẻ TD 1]...
        if (t.StartsWith("[") && t.EndsWith("]"))
            return true;

        return false;
    }

    private void SetCellText(TableCell cell, string value)
    {
        value ??= "";
        var lines = value.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');

        // Một dòng: giữ format sẵn có của cell
        if (lines.Length <= 1)
        {
            var texts = cell.Descendants<Text>().ToList();
            if (texts.Count > 0)
            {
                texts[0].Text = value;
                for (int i = 1; i < texts.Count; i++)
                    texts[i].Text = "";
            }
            else if (value.Length > 0)
            {
                // Ô trống hoàn toàn: tạo run mới theo định dạng dấu đoạn của ô
                var para = cell.Elements<Paragraph>().FirstOrDefault() ?? cell.AppendChild(new Paragraph());
                var run = new Run();
                var mark = para.ParagraphProperties?.ParagraphMarkRunProperties;
                if (mark != null)
                    run.AppendChild(new RunProperties(mark.ChildElements.Select(c => c.CloneNode(true))));
                run.AppendChild(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
                para.AppendChild(run);
            }
            return;
        }

        // Nhiều dòng (vd. dư nợ thẻ): khớp mẫu — mỗi dòng một Paragraph
        var existingParas = cell.Elements<Paragraph>().ToList();
        var protoPara = existingParas.FirstOrDefault();
        var protoRun = protoPara?.Elements<Run>().FirstOrDefault();
        var protoRunProps = protoRun?.RunProperties?.CloneNode(true) as RunProperties;
        var protoParaProps = protoPara?.ParagraphProperties?.CloneNode(true) as ParagraphProperties;

        foreach (var p in existingParas)
            p.Remove();

        // Giữ TableCellProperties (nếu có) ở đầu cell
        foreach (var line in lines)
        {
            var para = new Paragraph();
            if (protoParaProps != null)
                para.AppendChild(protoParaProps.CloneNode(true));

            var run = new Run();
            if (protoRunProps != null)
                run.AppendChild(protoRunProps.CloneNode(true));
            run.AppendChild(new Text(line) { Space = SpaceProcessingModeValues.Preserve });
            para.AppendChild(run);
            cell.AppendChild(para);
        }
    }

    private string NumberToWords(decimal number)
    {
        if (number == 0) return "Không đồng";

        string[] ones = { "", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín" };
        string[] tens = { "", "mười", "hai mươi", "ba mươi", "bốn mươi", "năm mươi", "sáu mươi", "bảy mươi", "tám mươi", "chín mươi" };

        string ReadGroup(long n)
        {
            if (n == 0) return "";
            string result = "";
            long hundred = n / 100;
            long ten = (n % 100) / 10;
            long one = n % 10;

            if (hundred > 0)
                result += ones[hundred] + " trăm ";

            if (ten > 1)
            {
                result += tens[ten] + " ";
                if (one == 1) result += "mốt ";
                else if (one == 5) result += "lăm ";
                else if (one > 0) result += ones[one] + " ";
            }
            else if (ten == 1)
            {
                result += "mười ";
                if (one == 5) result += "lăm ";
                else if (one > 0) result += ones[one] + " ";
            }
            else if (one > 0)
            {
                if (hundred > 0) result += "lẻ ";
                result += ones[one] + " ";
            }
            return result.Trim();
        }

        long num = (long)number;
        string result = "";

        long ty = num / 1000000000;
        long trieu = (num % 1000000000) / 1000000;
        long ngan = (num % 1000000) / 1000;
        long donvi = num % 1000;

        if (ty > 0) result += ReadGroup(ty) + " tỷ ";
        if (trieu > 0) result += ReadGroup(trieu) + " triệu ";
        if (ngan > 0) result += ReadGroup(ngan) + " ngàn ";
        if (donvi > 0) result += ReadGroup(donvi);

        result = result.Trim();
        if (!string.IsNullOrEmpty(result))
            result = char.ToUpper(result[0]) + result.Substring(1);

        return result + " đồng";
    }

    private string FormatChiNhanh(string chiNhanh)
    {
        if (string.IsNullOrEmpty(chiNhanh)) return "";
        chiNhanh = Regex.Replace(chiNhanh, @"chi\s*nh[aá]nh\s*", "", RegexOptions.IgnoreCase).Trim();
        chiNhanh = ToTitleCase(chiNhanh);
        return "Chi nhánh " + chiNhanh;
    }

    private void ReplaceInParagraphs(Body body, Dictionary<string, string> replacements)
    {
        foreach (var para in body.Descendants<Paragraph>())
        {
            var fullText = string.Join("", para.Descendants<Text>().Select(t => t.Text));
            var newText = fullText;

            foreach (var kv in replacements)
            {
                newText = newText.Replace(kv.Key, kv.Value);
            }

            if (newText != fullText)
            {
                var texts = para.Descendants<Text>().ToList();
                if (texts.Count > 0)
                {
                    texts[0].Text = newText;
                    for (int i = 1; i < texts.Count; i++)
                        texts[i].Text = "";
                }
            }
        }
    }
}
