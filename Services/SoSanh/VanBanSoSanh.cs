using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>Hàm xử lý chuỗi / khớp dữ liệu dùng chung cho các bộ so sánh (không phụ thuộc mẫu).</summary>
    public static class VanBanSoSanh
    {
        /// <summary>Phần số HĐTD trước dấu "/" (bỏ hậu tố /0, /01…).</summary>
        public static string HdtdBase(string soHDTD)
            => Regex.Replace(soHDTD.Split('/')[0], @"\D", "");

        public static LoanData? FindLoanByHdtdBase(List<LoanData>? loans, string wordSoHDTD)
        {
            var wordBase = HdtdBase(wordSoHDTD);
            if (wordBase.Length < 6 || loans == null) return null;
            return loans.FirstOrDefault(l => !string.IsNullOrEmpty(l.SoHDTD) && HdtdBase(l.SoHDTD) == wordBase);
        }

        public static bool IsDnCardLabel(string? soHopDong)
        {
            var s = RemoveDiacriticsStatic(soHopDong ?? "").ToLower();
            return s.Contains("doanh nghiep");
        }

        public static bool IsPersonalCardLabel(string? soHopDong)
        {
            var s = RemoveDiacriticsStatic(soHopDong ?? "").ToLower();
            return s.Contains("ca nhan") || s.Contains("vo/chong") || s.Contains(" ong ") || s.Contains(" ba ");
        }

        public static string RemoveDiacriticsStatic(string text)
        {
            var normalized = text.Normalize(System.Text.NormalizationForm.FormD);
            var sb = new System.Text.StringBuilder();
            foreach (var c in normalized)
                if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                    sb.Append(c);
            return sb.ToString().Normalize(System.Text.NormalizationForm.FormC).Replace('đ', 'd').Replace('Đ', 'D');
        }

        public static bool IsValidNumberFormat(string value)
        {
            var numPart = Regex.Match(value, @"[\d.,]+").Value;
            if (string.IsNullOrEmpty(numPart)) return true;

            int dots = numPart.Count(c => c == '.');
            int commas = numPart.Count(c => c == ',');

            // Nếu có cả dấu chấm và phẩy -> Sai format
            if (dots > 0 && commas > 0) return false;

            // Chỉ dùng 1 loại dấu phân cách -> OK
            return true;
        }

        public static string RemoveDiacritics(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            var normalized = text.Normalize(System.Text.NormalizationForm.FormD);
            var sb = new System.Text.StringBuilder();
            foreach (var c in normalized)
            {
                if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                    sb.Append(c);
            }
            return sb.ToString().Normalize(System.Text.NormalizationForm.FormC)
                .Replace("đ", "d").Replace("Đ", "D");
        }

        public static string ExtractChuTS(string moTa)
        {
            if (string.IsNullOrEmpty(moTa)) return "";
            var text = moTa.Normalize(System.Text.NormalizationForm.FormC);
            // Dòng riêng "CSH: ông A; bà B" (mẫu 01/05) → lấy hết dòng, kể cả nhiều chủ cách nhau bằng ";"
            var dongCsh = Regex.Match(text, @"(?:^|\n)\s*(?:CSH|chủ\s+sở\s+hữu|chủ\s+ts)\s*:\s*([^\r\n]+)", RegexOptions.IgnoreCase);
            if (dongCsh.Success) return dongCsh.Groups[1].Value.Trim().TrimEnd('.', ',', ';');
            // "thuộc sở hữu ông A", "Chủ sở hữu: ông A và bà B", "Chủ tài sản: …", "CSH: …"
            var match = Regex.Match(text,
                @"(?:thuộc\s+sở\s+hữu(?:\s+của)?|chủ\s+sở\s+hữu|chủ\s+tài\s+sản|chủ\s+ts|csh)\s*(?:là\s+)?:?\s*(.+?)(?:\.(?!\S)|\.$|;|\r|\n|$)",
                RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value.Trim().TrimEnd('.', ',', ';') : "";
        }

        public static string ExtractThuaSo(string moTa)
        {
            if (string.IsNullOrEmpty(moTa)) return "";

            // Format Word: "thửa đất số 01, 38, 49, 50" hoặc "thửa số 149"
            var match = Regex.Match(moTa, @"thửa\s*(?:đất\s*)?số\s*([\d,\s]+)", RegexOptions.IgnoreCase);
            if (match.Success)
            {
                var nums = match.Groups[1].Value.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(n => n.Trim().TrimStart('0'))
                    .Where(n => !string.IsNullOrEmpty(n))
                    .ToList();
                return string.Join(",", nums);
            }

            // Format Excel: "Thửa đất số 1,38,49,50" hoặc "thửa số 158"
            var match2 = Regex.Match(moTa, @"[Tt]hửa\s*(?:đất\s*)?số\s*([\d,\s]+)", RegexOptions.IgnoreCase);
            if (match2.Success)
            {
                var nums = match2.Groups[1].Value.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(n => n.Trim().TrimStart('0'))
                    .Where(n => !string.IsNullOrEmpty(n))
                    .ToList();
                return string.Join(",", nums);
            }

            return "";
        }

        public static bool MatchThuaSo(string thua1, string thua2)
        {
            if (string.IsNullOrEmpty(thua1) || string.IsNullOrEmpty(thua2)) return false;

            var nums1 = thua1.Split(',').Select(n => n.Trim()).Where(n => !string.IsNullOrEmpty(n)).ToHashSet();
            var nums2 = thua2.Split(',').Select(n => n.Trim()).Where(n => !string.IsNullOrEmpty(n)).ToHashSet();

            return nums1.Overlaps(nums2);
        }

        public static string NormalizeChuTS(string chuTS)
        {
            if (string.IsNullOrEmpty(chuTS)) return "";

            // Nhiều chủ: "ông A và bà B" (Word) ↔ "B(123); A(456)" (Excel) → tập tên, không phân biệt thứ tự
            var text = Regex.Replace(chuTS.Normalize(System.Text.NormalizationForm.FormC), @"\(\d+\)", " ");
            var names = Regex.Split(text, @"\s*(?:;|,|&|\s+và\s+)\s*", RegexOptions.IgnoreCase)
                .Select(n => Regex.Replace(n.Trim(), @"^(ông/bà|ông|bà|anh|chị)\s+", "", RegexOptions.IgnoreCase))
                .Select(n => Regex.Replace(n, @"\s+", " ").Trim().ToUpper())
                .Where(n => n.Length > 0)
                .Distinct()
                .OrderBy(n => n, StringComparer.Ordinal);
            return string.Join("; ", names);
        }

        public static bool CompareTenBoPhan(string wordVal, string excelVal)
        {
            if (string.IsNullOrEmpty(wordVal) && string.IsNullOrEmpty(excelVal)) return true;
            if (string.IsNullOrEmpty(wordVal) || string.IsNullOrEmpty(excelVal)) return false;

            var wordNorm = RemoveDiacritics(wordVal).ToUpper();
            var excelNorm = RemoveDiacritics(excelVal).ToUpper();

            // XLN = HUB
            wordNorm = wordNorm.Replace("XLN", "HUB").Replace("XU LY NO", "HUB");
            excelNorm = excelNorm.Replace("XLN", "HUB");

            // Q. = QUAN
            wordNorm = Regex.Replace(wordNorm, @"Q\.\s*", "QUAN ");
            excelNorm = Regex.Replace(excelNorm, @"Q\.\s*", "QUAN ");

            // Chuẩn hóa khoảng trắng
            wordNorm = Regex.Replace(wordNorm, @"\s+", " ").Trim();
            excelNorm = Regex.Replace(excelNorm, @"\s+", " ").Trim();

            return wordNorm.Contains(excelNorm) || excelNorm.Contains(wordNorm) || wordNorm == excelNorm;
        }

        public static bool MatchAddress(string wordMoTa, string excelDiaChi)
        {
            if (string.IsNullOrEmpty(wordMoTa) || string.IsNullOrEmpty(excelDiaChi)) return false;

            var wordNorm = RemoveDiacritics(wordMoTa).ToLower();
            var excelNorm = RemoveDiacritics(excelDiaChi).ToLower();

            // Tách từ khóa từ Excel (bỏ dấu phẩy, khoảng trắng thừa)
            var keywords = excelNorm.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(k => k.Length >= 2)  // Chỉ lấy từ có ít nhất 2 ký tự
                .ToList();

            if (keywords.Count == 0) return false;

            // Đếm số từ khóa khớp
            int matchCount = keywords.Count(k => wordNorm.Contains(k));

            // Khớp nếu >= 50% từ khóa match
            return matchCount >= keywords.Count * 0.5;
        }

        public static string GetCapDuyet(decimal tongSoMienGiam)
        {
            var trieu = tongSoMienGiam / 1_000_000;

            if (trieu <= 50)
                return "Trưởng phòng XLN (≤ 50 triệu)";
            else if (trieu <= 100)
                return "Phó Tổng Giám đốc (≤ 100 triệu)";
            else if (trieu <= 250)
                return "Tổng Giám đốc (≤ 250 triệu)";
            else if (trieu <= 300)
                return "GĐ/Phó GĐ Khối QTRR (≤ 300 triệu)";
            else if (trieu <= 500)
                return "Phó TGĐ phụ trách XLN/SBA (≤ 500 triệu)";
            else if (trieu <= 10000)
                return "HĐXLNQH (≤ 10.000 triệu)";
            else
                return "Vượt thẩm quyền";
        }

        public static string NormalizeDeXuatLabel(string label)
        {
            if (string.IsNullOrWhiteSpace(label)) return "";
            var t = Regex.Replace(label.Trim(), @"\s+", " ").TrimEnd(':').ToLowerInvariant();
            return t;
        }
    }
}
