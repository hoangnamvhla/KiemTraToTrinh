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

    /// <summary>Bỏ (ID) trong chuỗi chủ TS, rồi Title Case từng tên (đồng nhất với V/v, bảng KH).</summary>
    private string CleanChuTS(string? chuTS)
    {
        var raw = Regex.Replace(chuTS ?? "", @"\(\d+\)", "").Trim();
        if (raw.Length == 0) return "";
        return string.Join("; ",
            raw.Split(new[] { ';', '|' }, StringSplitOptions.RemoveEmptyEntries)
               .Select(s => ToTitleCase(s.Trim()))
               .Where(s => s.Length > 0));
    }

    private static string NormalizeLabel(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        text = text.Normalize(NormalizationForm.FormC);
        return Regex.Replace(text, @"\s+", " ").Trim().ToLowerInvariant();
    }

    /// <summary>
    /// Viết tắt pháp lý / ngành nghề DN — luôn UPPERCASE sau Title Case
    /// (TNHH, TM, DV, CTY, CTCP, MTV…).
    /// </summary>
    private static readonly HashSet<string> VietTatDoanhNghiep = new(StringComparer.OrdinalIgnoreCase)
    {
        // Loại hình / pháp lý
        "CTY", "CT", "CTTNHH", "CTCP", "CTYCP", "TNHH", "MTV", "CP", "DNTN", "DN", "HTX",
        "JSC", "LTD", "CO", "CORP", "INC", "LLC", "PLC",
        // Ngành / hoạt động thường viết tắt trong tên DN
        "TM", "DV", "TMDV", "DVTM", "TMDT", "TMĐT", "SX", "KD", "SXKD", "XD", "XNK",
        "VLXD", "VL", "GT", "VT", "NN", "CN", "CNTT", "DT", "ĐT", "LL", "CK", "BH",
        "YT", "DL", "NS", "GC", "CB", "NT", "NL", "TV", "TK", "XDGT", "XDCT",
        "PGD", "VP", "VN", "TP", "QT",
        // Cụm dính liền hay gặp
        "TNHHMTV", "CTYTNHH",
    };

    /// <summary>Title Case tiếng Việt; viết tắt DN (TNHH, TM, DV…) giữ toàn chữ hoa.</summary>
    public static string ToTitleCaseVi(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return "";
        var vi = System.Globalization.CultureInfo.GetCultureInfo("vi-VN");
        var words = text.Trim().ToLower(vi).Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < words.Length; i++)
            words[i] = FormatTuTrongTen(words[i], vi);
        return string.Join(" ", words);
    }

    private static string FormatTuTrongTen(string word, System.Globalization.CultureInfo vi)
    {
        if (word.Length == 0) return word;
        if (word.Contains('-'))
            return string.Join("-", word.Split('-').Select(p => FormatTuTrongTen(p, vi)));

        int end = word.Length;
        while (end > 0 && word[end - 1] is '.' or ',' or ';' or ':' or ')' )
            end--;
        if (end == 0) return word.ToUpper(vi);

        var core = word[..end];
        var suffix = word[end..];
        if (LaVietTatDoanhNghiep(core))
            return core.ToUpper(vi) + suffix;

        return char.ToUpper(core[0], vi) + core[1..] + suffix;
    }

    private static bool LaVietTatDoanhNghiep(string core)
    {
        if (string.IsNullOrEmpty(core)) return false;
        var key = BoDauTiengViet(core).ToUpperInvariant();
        return VietTatDoanhNghiep.Contains(key);
    }

    private static string BoDauTiengViet(string text)
    {
        var norm = text.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(norm.Length);
        foreach (var c in norm)
        {
            var cat = System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c);
            if (cat != System.Globalization.UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        }
        return sb.ToString().Normalize(NormalizationForm.FormC)
            .Replace('đ', 'd').Replace('Đ', 'D');
    }

    private string ToTitleCase(string text) => ToTitleCaseVi(text);

    /// <summary>Doanh nghiệp: không thêm ông/bà (theo LoaiKH hoặc tên có dấu hiệu công ty).</summary>
    private static bool LaDoanhNghiep(CustomerData customer)
    {
        if (customer.LoaiKH == "DoanhNghiep") return true;
        var ten = (customer.TenKH ?? "").ToUpperInvariant();
        return ten.Contains("CONG TY") || ten.Contains("CÔNG TY") || ten.Contains("TNHH") ||
               ten.Contains("CTTNHH") || ten.Contains("COMPANY") || ten.Contains("JSC") ||
               ten.Contains("TỔNG CÔNG TY") || ten.Contains("TONG CONG TY");
    }

    /// <summary>ông/bà theo GENDER_CDE (không viết hoa); rỗng nếu không xác định hoặc DN.</summary>
    private static string DanhXung(string? gioiTinh, bool doanhNghiep)
    {
        if (doanhNghiep) return "";
        var g = (gioiTinh ?? "").Trim().ToUpperInvariant();
        if (g is "F" or "NU" or "NỮ" or "FEMALE" or "2") return "bà";
        if (g is "M" or "NAM" or "MALE" or "1") return "ông";
        return "";
    }

    /// <summary>Một người: "ông/bà {Tên TitleCase} (ID: {mã})" — DN không có ông/bà.</summary>
    private string FormatTenKemId(string? ten, string? maKH, string? gioiTinh, bool doanhNghiep)
    {
        var tenFmt = ToTitleCase(ten ?? "");
        if (tenFmt.Length == 0 && string.IsNullOrWhiteSpace(maKH)) return "";
        var dx = DanhXung(gioiTinh, doanhNghiep);
        var phanTen = dx.Length > 0 ? $"{dx} {tenFmt}" : tenFmt;
        if (string.IsNullOrWhiteSpace(maKH)) return phanTen;
        if (phanTen.Length == 0) return $"(ID: {maKH.Trim()})";
        return $"{phanTen} (ID: {maKH.Trim()})";
    }

    /// <summary>Chỉ KH chính kèm ông/bà + ID (mẫu 01/02…).</summary>
    private string FormatTenKhachHangChinh(CustomerData customer)
        => FormatTenKemId(customer.TenKH, customer.MaKH, customer.GioiTinh, LaDoanhNghiep(customer));

    /// <summary>Mẫu 05/06/07 — cột Tên KH: chỉ Title Case, không ông/bà, không (ID:).</summary>
    private string FormatTenKhachHangBangCu(CustomerData customer)
        => ToTitleCase(customer.TenKH ?? "");

    /// <summary>
    /// Mẫu 05/06/07 — cột Vợ/chồng / ĐDPL / đồng trả nợ: "Tên – Năm sinh – Mã khách hàng: …"
    /// (không ông/bà, không dạng (ID:)).
    /// </summary>
    private string FormatVoChongDdplCu(CustomerData customer)
    {
        var ddpl = (customer.VoChong_DDPL ?? "").Trim();
        var ten = ToTitleCase(customer.VoChong_Ten ?? "");
        var ma = (customer.VoChong_MaKH ?? "").Trim();
        if (ma.Length == 0)
        {
            var maMatch = Regex.Match(ddpl, @"Mã\s*khách\s*hàng\s*:\s*(\d+)", RegexOptions.IgnoreCase);
            if (maMatch.Success) ma = maMatch.Groups[1].Value;
        }

        var nam = "";
        var namMatch = Regex.Match(ddpl, @"\b((?:19|20)\d{2})\b");
        if (namMatch.Success) nam = namMatch.Groups[1].Value;

        if (ten.Length == 0 && ddpl.Length > 0)
        {
            // ĐDPL DN thường chỉ có tên trong VoChong_DDPL
            var first = ddpl.Split(new[] { '–', '-' }, 2, StringSplitOptions.TrimEntries)[0];
            if (Regex.IsMatch(first, @"\d{4}") || first.Contains("Mã", StringComparison.OrdinalIgnoreCase))
                return ddpl; // chuỗi đặc biệt — giữ nguyên
            var rest = ddpl.Length > first.Length ? ddpl.Substring(first.Length).TrimStart(' ', '–', '-') : "";
            var tenFmt = ToTitleCase(first);
            return rest.Length > 0 ? $"{tenFmt} – {rest.TrimStart('–', ' ', '-')}" : tenFmt;
        }

        var parts = new List<string>();
        if (ten.Length > 0) parts.Add(ten);
        if (nam.Length > 0) parts.Add(nam);
        if (ma.Length > 0) parts.Add($"Mã khách hàng: {ma}");
        if (parts.Count > 0) return string.Join(" – ", parts);
        return ddpl;
    }

    /// <summary>
    /// Danh sách KH (+ người liên quan nếu có) dùng chung mọi mẫu:
    /// "bà Nguyễn Thu Hà (ID: 18114129) và ông Nguyễn Văn Phong (ID: …)".
    /// </summary>
    private string FormatDanhSachKhachHang(CustomerData customer)
    {
        var chinh = FormatTenKhachHangChinh(customer);
        var tenNLQ = (customer.VoChong_Ten ?? "").Trim();
        var maNLQ = (customer.VoChong_MaKH ?? "").Trim();
        if (tenNLQ.Length == 0 && maNLQ.Length == 0) return chinh;

        // Người liên quan luôn là cá nhân (không dùng LoaiKH của KH chính)
        var nlq = FormatTenKemId(tenNLQ, maNLQ, customer.VoChong_GioiTinh, doanhNghiep: false);
        if (chinh.Length == 0) return nlq;
        if (nlq.Length == 0) return chinh;
        return $"{chinh} và {nlq}";
    }

    /// <summary>ông/bà + tên (không kèm ID) — dùng nhãn thẻ tín dụng.</summary>
    private string FormatTenKhongId(string? ten, string? gioiTinh, bool doanhNghiep = false)
    {
        var tenFmt = ToTitleCase(ten ?? "");
        if (tenFmt.Length == 0) return "";
        var dx = DanhXung(gioiTinh, doanhNghiep);
        return dx.Length > 0 ? $"{dx} {tenFmt}" : tenFmt;
    }

    /// <summary>
    /// Gộp thẻ theo mã chủ thẻ; trả về (nhãn chủ, nợ gốc, lãi phí, tổng).
    /// Tổng nghĩa vụ nợ = khoản vay + tổng các nhóm này.
    /// </summary>
    private List<(string ChuThe, decimal NoGoc, decimal LaiPhi, decimal Tong)> GroupTheTinDungTheoChu(CustomerData customer)
    {
        EnsureTheTinDungList(customer);
        var cards = (customer.TheTinDungs ?? new List<TheTinDungData>())
            .Where(t => t.Tong > 0 || t.NoGoc > 0 || t.LaiPhi > 0)
            .ToList();
        if (cards.Count == 0) return new List<(string, decimal, decimal, decimal)>();

        string TenTheoMa(string? ma)
        {
            var m = (ma ?? "").Trim();
            if (m.Length > 0 && m.Equals(customer.MaKH ?? "", StringComparison.OrdinalIgnoreCase))
                return FormatTenKhongId(customer.TenKH, customer.GioiTinh, LaDoanhNghiep(customer));
            if (m.Length > 0 && m.Equals(customer.VoChong_MaKH ?? "", StringComparison.OrdinalIgnoreCase))
                return FormatTenKhongId(customer.VoChong_Ten, customer.VoChong_GioiTinh);
            // Không khớp NLQ/KH chính: vẫn ưu tiên tên KH nếu chỉ có 1 nhóm không mã
            return "";
        }

        return cards
            .GroupBy(t =>
            {
                var m = (t.MaKHChuThe ?? "").Trim();
                return m.Length > 0 ? m : (customer.MaKH ?? "").Trim();
            }, StringComparer.OrdinalIgnoreCase)
            .Select(g =>
            {
                var noGoc = g.Sum(t => t.NoGoc);
                var laiPhi = g.Sum(t => t.LaiPhi);
                var tong = g.Sum(t => t.Tong > 0 ? t.Tong : t.NoGoc + t.LaiPhi);
                if (tong == 0) tong = noGoc + laiPhi;
                var chu = TenTheoMa(g.Key);
                if (chu.Length == 0 && g.Key.Equals(customer.MaKH ?? "", StringComparison.OrdinalIgnoreCase))
                    chu = FormatTenKhongId(customer.TenKH, customer.GioiTinh, LaDoanhNghiep(customer));
                if (chu.Length == 0)
                    chu = FormatTenKhongId(customer.TenKH, customer.GioiTinh, LaDoanhNghiep(customer));
                return (chu, noGoc, laiPhi, tong);
            })
            .Where(x => x.tong > 0 || x.noGoc > 0 || x.laiPhi > 0)
            .ToList();
    }

    /// <summary>
    /// Dòng thẻ trong ô Tổng nghĩa vụ nợ (mẫu 01):
    /// "- Thẻ tín dụng của ông A: x đồng" + "+ Dư nợ gốc" / "+ Nợ lãi, phí thuế".
    /// </summary>
    private List<string> FormatDongTheTinDung01(CustomerData customer, Func<decimal, string> D)
    {
        var groups = GroupTheTinDungTheoChu(customer);
        var lines = new List<string>();
        foreach (var g in groups)
        {
            var nhan = g.ChuThe.Length > 0
                ? $"Thẻ tín dụng của {g.ChuThe}"
                : "Thẻ tín dụng";
            lines.Add($"- {nhan}: {D(g.Tong)}");
            lines.Add($"+ Dư nợ gốc: {D(g.NoGoc)}.");
            lines.Add($"+ Nợ lãi, phí thuế: {D(g.LaiPhi)}");
        }
        return lines;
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
