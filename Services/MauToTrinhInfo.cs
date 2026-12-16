using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>Mã mẫu tờ trình BM-QTXLN.0x.</summary>
public enum MauToTrinhId
{
    Khac = 0,
    Mau01 = 1,
    Mau02 = 2,
    Mau03 = 3,
    Mau04 = 4,
    Mau05 = 5,
    Mau06 = 6,
    Mau07 = 7
}

/// <summary>
/// Danh mục mẫu tờ trình và cách nhận diện mẫu (từ tên file mẫu, từ cấu trúc tờ trình đã đọc, từ dòng V/v).
/// Mỗi mẫu có code riêng: tạo (WordGenerator.MauXX), đọc (WordService.MauXX), so sánh (Services/SoSanh/SoSanhMauXX).
/// </summary>
public static class MauToTrinhInfo
{
    public static readonly string[] TenMau =
    {
        "BM-QTXLN.01.Tờ trình đề xuất biện pháp xử lý nợ",
        "BM-QTXLN.02.Tờ trình vụ việc",
        "BM-QTXLN.03.Tờ trình sửa đổi, bổ sung phương án xử lý tại Tòa",
        "BM-QTXLN.04.Tờ trình đề xuất thanh lý tài sản cấn trừ nợ",
        "BM-QTXLN.05.Tờ trình thu nợ giải chấp một phần tài sản",
        "BM-QTXLN.06.Tờ trình miễn giảm lãi Khách hàng cá nhân",
        "BM-QTXLN.07.Tờ trình miễn giảm lãi Khách hàng doanh nghiệp"
    };

    public static string Ten(MauToTrinhId id) => id == MauToTrinhId.Khac ? "" : TenMau[(int)id - 1];

    /// <summary>Mẫu theo tên file mẫu / tên mẫu chứa "QTXLN.0x".</summary>
    public static MauToTrinhId TuTenFile(string? pathOrName)
    {
        var m = Regex.Match(Path.GetFileName(pathOrName ?? ""), @"QTXLN\.0([1-7])");
        return m.Success ? (MauToTrinhId)int.Parse(m.Groups[1].Value) : MauToTrinhId.Khac;
    }

    /// <summary>
    /// Mẫu của tờ trình đã đọc: ưu tiên mẫu nhận diện theo cấu trúc (CustomerData.MauSo), sau đó suy ra từ dòng V/v và loại KH.
    /// </summary>
    public static MauToTrinhId NhanDien(CustomerData word)
    {
        if (int.TryParse(word.MauSo, out var so) && so >= 1 && so <= TenMau.Length)
            return (MauToTrinhId)so;
        return TuVv(word.LoaiToTrinh, word.LoaiKH);
    }

    /// <summary>Tên mẫu để hiển thị; không nhận ra mẫu thì giữ nguyên dòng V/v.</summary>
    public static string TenHienThi(CustomerData word)
    {
        var id = NhanDien(word);
        return id != MauToTrinhId.Khac ? Ten(id) : (word.LoaiToTrinh ?? "");
    }

    /// <summary>Suy ra mẫu từ dòng "V/v" của tờ trình (và loại KH để phân biệt MGL cá nhân / doanh nghiệp).</summary>
    public static MauToTrinhId TuVv(string? vv, string? loaiKH)
    {
        if (string.IsNullOrWhiteSpace(vv)) return MauToTrinhId.Khac;
        var codeMatch = Regex.Match(vv, @"QTXLN\.0([1-7])");
        if (codeMatch.Success) return (MauToTrinhId)int.Parse(codeMatch.Groups[1].Value);

        var t = BoDau(vv).ToLowerInvariant();
        int so =
            t.Contains("mien giam lai") || t.Contains("mgl") ? (loaiKH == "DoanhNghiep" ? 7 : 6) :
            t.Contains("giai chap") ? 5 :
            t.Contains("thanh ly tai san") || t.Contains("can tru no") ? 4 :
            t.Contains("sua doi") && t.Contains("toa") ? 3 :
            t.Contains("vu viec") ? 2 :
            // BM-QTXLN.01: V/v thường có KHỞI KIỆN, TỐ TỤNG, THI HÀNH ÁN, BÁN TÀI SẢN, THU GIỮ…
            t.Contains("bien phap xu ly no") || t.Contains("khoi kien") || t.Contains("to tung") ||
            t.Contains("thi hanh an") || t.Contains("ban tai san") || t.Contains("thu giu") ||
            t.Contains("ban dau gia") || t.Contains("ban no") || t.Contains("vamc") ? 1 : 0;
        return (MauToTrinhId)so;
    }

    /// <summary>Bỏ dấu tiếng Việt (dùng chung khi nhận diện từ khóa V/v).</summary>
    public static string BoDauPublic(string text) => BoDau(text);

    private static string BoDau(string text)
    {
        var normalized = text.Normalize(System.Text.NormalizationForm.FormD);
        var sb = new System.Text.StringBuilder();
        foreach (var c in normalized)
            if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        return sb.ToString().Normalize(System.Text.NormalizationForm.FormC).Replace('đ', 'd').Replace('Đ', 'D');
    }
}
