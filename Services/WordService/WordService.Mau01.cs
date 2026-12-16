using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

/// <summary>BM-QTXLN.01 — Tờ trình đề xuất biện pháp xử lý nợ: nhận diện và đọc (nội dung tự do trong bảng giới thiệu KH).</summary>
public partial class WordService
{
    /// <summary>
    /// BM-QTXLN.01: bảng giới thiệu KH có "Tổng nghĩa vụ nợ" và "Tình trạng khoản nợ",
    /// hoặc dòng V/v chứa từ khóa KHỞI KIỆN / TỐ TỤNG / THI HÀNH ÁN / BÁN TÀI SẢN / THU GIỮ…
    /// </summary>
    private static bool IsMau01(Body body) =>
        FindBangGioiThieu01(body) != null || CoTuKhoaVvMau01(body);

    /// <summary>Từ khóa nhận biết mẫu 01 ngay dòng "V/v: …".</summary>
    private static readonly string[] TuKhoaVvMau01 =
    {
        "khoi kien", "to tung", "thi hanh an", "ban tai san", "thu giu",
        "ban dau gia", "bien phap xu ly no", "ban no", "vamc",
        // Tờ trình tạo từ chương trình: "Đề xuất... đối với khách hàng …"
        "de xuat", "doi voi khach hang"
    };

    private static bool CoTuKhoaVvMau01(Body body)
    {
        foreach (var para in body.Descendants<Paragraph>())
        {
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (!text.TrimStart().StartsWith("V/v", StringComparison.OrdinalIgnoreCase)) continue;
            var t = MauToTrinhInfo.BoDauPublic(text).ToLowerInvariant();
            return TuKhoaVvMau01.Any(k => t.Contains(k));
        }
        return false;
    }

    private static Table? FindBangGioiThieu01(Body body) => body.Descendants<Table>().FirstOrDefault(t =>
    {
        var labels = t.Elements<TableRow>()
            .Select(r => r.Elements<TableCell>().FirstOrDefault())
            .Where(c => c != null)
            .Select(c => string.Concat(c!.Descendants<Text>().Select(x => x.Text)).Trim().ToLower())
            .ToList();
        // Mẫu 05/06/07 có bảng khoản vay dạng cột ("HĐTD số: | HĐTD 1 | HĐTD 2…") cũng có 2 nhãn này → không phải mẫu 01
        if (labels.Any(l => l.StartsWith("hđtd số") || l.StartsWith("hdtd số"))) return false;
        return labels.Any(l => l.StartsWith("tổng nghĩa vụ nợ")) && labels.Any(l => l.StartsWith("tình trạng khoản nợ"));
    });

    /// <summary>Số tiền cuối cùng đứng trước chữ "đồng" trong dòng (bỏ qua ngày tháng).</summary>
    private static string AmountText(string line)
    {
        var ms = Regex.Matches(line, @"(\d[\d.,]*\d|\d)\s*đồng", RegexOptions.IgnoreCase);
        return ms.Count == 0 ? "" : ms[^1].Groups[1].Value;
    }

    private CustomerData? ExtractMau01(Body body, CustomerData commonInfo)
    {
        var table = FindBangGioiThieu01(body);
        if (table == null) return null;

        var c = new CustomerData { MauSo = "01" };
        c.TenBoPhan = commonInfo.TenBoPhan;
        c.LoaiToTrinh = commonInfo.LoaiToTrinh;
        c.CanCuHDTD = commonInfo.CanCuHDTD;
        c.CanCuHDTC = commonInfo.CanCuHDTC;
        c.NgayDeXuat = commonInfo.NgayDeXuat;
        CopyThongTinPheDuyet(commonInfo, c);

        // Ưu tiên chi nhánh ghi ở V/v ("… – PGD Phú Thái – CN Hải Dương"); "Chi nhánh …" trong toàn văn dễ dính
        // mô tả TSBĐ ("Chi nhánh Văn phòng đăng ký đất đai…")
        var cn = Regex.Match(c.LoaiToTrinh ?? "", @"\b(?:CN|Chi nhánh)\s+([^\n–;,()-]+)", RegexOptions.IgnoreCase);
        if (cn.Success)
            c.ChiNhanh = "Chi nhánh " + cn.Groups[1].Value.Trim();
        else if (!(commonInfo.ChiNhanh ?? "").Contains("đăng ký", StringComparison.OrdinalIgnoreCase))
            c.ChiNhanh = commonInfo.ChiNhanh;

        List<string> Lines(TableCell cell) => cell.Descendants<Paragraph>()
            .Select(p => CleanText(string.Concat(p.Descendants<Text>().Select(t => t.Text))))
            .Where(s => s.Length > 0)
            .ToList();
        static string Bullet(string s) => s.Trim().TrimStart('-', '+', '•').Trim().TrimEnd(';', '.').Trim();

        var rows = table.Elements<TableRow>()
            .Select(r => r.Elements<TableCell>().ToList())
            .Where(cells => cells.Count >= 2)
            .Select(cells => (Label: CleanText(GetCellText(cells[0])), LabelLower: CleanText(GetCellText(cells[0])).ToLower(), Lines: Lines(cells[1])))
            .ToList();

        string ngayDuNo = "";
        foreach (var (label, lower, lines) in rows)
        {
            var text = string.Join(" ", lines);
            if (lower.StartsWith("tên khách hàng"))
                ParseTenKhachHang01(text, c);
            else if (lower.StartsWith("địa chỉ"))
                c.DiaChi = lines.FirstOrDefault() ?? "";
            else if (lower.StartsWith("ngành nghề"))
                c.NganhNghe = text;
            else if (lower.StartsWith("số tiền vay"))
            {
                foreach (var line in lines.Where(l => !l.ToLower().Contains("thẻ")))
                {
                    // Tạo từ CT: "x đồng theo HĐTD số y ngày z" hoặc "x đồng ngày z"
                    var m = Regex.Match(line,
                        @"([\d.,]+)\s*đồng(?:\s+theo\s+(?:Hợp đồng tín dụng|HĐTD)\s*số\s*:?\s*([\w/.-]+))?(?:\s+ngày\s*(\d{1,2}/\d{1,2}/\d{4}))?",
                        RegexOptions.IgnoreCase);
                    if (!m.Success || string.IsNullOrEmpty(m.Groups[1].Value)) continue;
                    var loan = new LoanData
                    {
                        SoHDTD = m.Groups[2].Success ? m.Groups[2].Value : "",
                        NgayKy = m.Groups[3].Success ? NormalizeDate(m.Groups[3].Value) : "",
                        SoTienGiaiNganText = m.Groups[1].Value,
                        SoTienGiaiNgan = ParseNumber(m.Groups[1].Value)
                    };
                    var th = Regex.Match(line, @"Thời gian vay\s*:?\s*(\d+\s*tháng)", RegexOptions.IgnoreCase);
                    if (th.Success) loan.ThoiHan = th.Groups[1].Value;
                    c.Loans.Add(loan);
                }
            }
            else if (lower.StartsWith("mục đích vay"))
            {
                var md = string.Join("; ", lines.Where(l => !l.ToLower().Contains("thẻ")).Select(Bullet).Where(s => s.Length > 0));
                foreach (var l in c.Loans) l.MucDich = md;
                if (c.Loans.Count == 0 && md.Length > 0) c.Loans.Add(new LoanData { MucDich = md });
            }
            else if (lower.StartsWith("tổng nghĩa vụ nợ"))
            {
                var d = Regex.Match(label, @"\d{1,2}/\d{1,2}/\d{4}");
                if (d.Success) ngayDuNo = NormalizeDate(d.Value);
                ParseTongNghiaVu01(lines, c);
            }
            else if (lower.StartsWith("lãi suất"))
            {
                var ls = string.Join("; ", lines.Where(l => !l.ToLower().Contains("thẻ"))
                    .Select(l => Bullet(Regex.Replace(l, @"\(.*$", ""))).Where(s => s.Length > 0));
                foreach (var l in c.Loans) l.LaiSuat = ls;
            }
            else if (lower.StartsWith("tình trạng khoản nợ"))
            {
                var nhom = Regex.Match(text, @"nhóm\s*(?:nhóm\s*)?(\d)", RegexOptions.IgnoreCase).Groups[1].Value;
                var soNgay = Regex.Match(text, @"quá hạn\s*:?\s*(\d+)\s*ngày", RegexOptions.IgnoreCase).Groups[1].Value;
                // CT tạo: "Phát sinh NQH ngày dd/mm/yyyy" — mẫu cũ: "NQH ngày …"
                var nqh = Regex.Match(text,
                    @"(?:Phát sinh\s+)?NQH\s*(?:từ\s*)?(?:ngày)?\s*:?\s*(\d{1,2}/\d{1,2}/\d{4})",
                    RegexOptions.IgnoreCase).Groups[1].Value;
                var dprrLine = lines.FirstOrDefault(l => l.ToLower().Contains("dprr") || l.ToLower().Contains("dự phòng")) ?? "";
                var dprr = AmountText(dprrLine);
                foreach (var l in c.Loans)
                {
                    if (nhom.Length > 0) l.NhomNo = nhom;
                    if (soNgay.Length > 0) l.TinhTrangNo = $"Quá hạn: {soNgay} ngày";
                    if (nqh.Length > 0) l.NgayQuaHan = NormalizeDate(nqh);
                }
                // DPRR ghi chung cho KH → chỉ gán được khi có 1 khoản vay
                if (dprr.Length > 0 && c.Loans.Count == 1)
                {
                    c.Loans[0].DPRR_DaTrichText = dprr;
                    c.Loans[0].DPRR_DaTrich = ParseNumber(dprr);
                }
                c.NhomNo = nhom;
            }
        }

        // Fallback: lấy (ID: …) từ dòng V/v nếu ô Tên KH không parse được
        if (string.IsNullOrEmpty(c.MaKH))
            ParseTenKhachHang01(LayNoiDungVv(body), c);

        if (string.IsNullOrEmpty(c.MaKH)) return null;

        foreach (var l in c.Loans) l.NgayDuNo = ngayDuNo;
        var tenLower = (c.TenKH ?? "").ToLower();
        c.LoaiKH = Regex.IsMatch(tenLower, @"công ty|cty|tnhh|cổ phần|doanh nghiệp") ? "DoanhNghiep" : "CaNhan";
        c.TSBDs = ExtractTSBDFromTables(body, c);
        EnsureCanCuFromLoans(c);

        // Đồng bộ tổng thẻ từ danh sách đã parse
        if (c.TheTinDungs.Count > 0)
        {
            c.TheTinDung_NoGoc = c.TheTinDungs.Sum(t => t.NoGoc);
            c.TheTinDung_LaiPhi = c.TheTinDungs.Sum(t => t.LaiPhi);
            c.TheTinDung_Tong = c.TheTinDungs.Sum(t => t.Tong > 0 ? t.Tong : t.NoGoc + t.LaiPhi);
        }
        return c;
    }

    /// <summary>
    /// Tên KH mẫu 01 (tạo từ CT): "bà A (ID: 1) và ông B (ID: 2)" hoặc dạng cũ "A – Mã KH: 1".
    /// </summary>
    private static void ParseTenKhachHang01(string text, CustomerData c)
    {
        if (string.IsNullOrWhiteSpace(text)) return;

        var idMatches = Regex.Matches(text, @"\(\s*ID\s*:\s*(\d+)\s*\)", RegexOptions.IgnoreCase);
        if (idMatches.Count > 0)
        {
            c.MaKH = idMatches[0].Groups[1].Value;
            var parts = Regex.Split(text, @"\s+và\s+", RegexOptions.IgnoreCase);
            static string CleanTen(string s) =>
                Regex.Replace(
                    Regex.Replace(s ?? "", @"\s*\(\s*ID\s*:\s*\d+\s*\)", "", RegexOptions.IgnoreCase),
                    @"^(ông|bà)\s+", "", RegexOptions.IgnoreCase).Trim(' ', '-', '–', ',');

            c.TenKH = CleanTen(parts[0]);
            if (parts.Length > 1)
            {
                c.VoChong_Ten = CleanTen(parts[1]);
                if (idMatches.Count > 1)
                    c.VoChong_MaKH = idMatches[1].Groups[1].Value;
                if (!string.IsNullOrWhiteSpace(c.VoChong_Ten))
                    c.VoChong_DDPL = c.VoChong_Ten;
            }
            return;
        }

        c.MaKH = Regex.Match(text, @"Mã\s*(?:KH|khách hàng)\s*:?\s*(\d+)", RegexOptions.IgnoreCase).Groups[1].Value;
        c.TenKH = Regex.Replace(text, @"\(?\s*Mã\s*(?:KH|khách hàng)\s*:?\s*\d+\s*\)?", "", RegexOptions.IgnoreCase)
            .Trim(' ', '-', '–', ',');
    }

    private static string LayNoiDungVv(Body body)
    {
        foreach (var para in body.Descendants<Paragraph>())
        {
            var text = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (!text.TrimStart().StartsWith("V/v", StringComparison.OrdinalIgnoreCase)) continue;
            return text;
        }
        return "";
    }

    /// <summary>
    /// Ô "Tổng nghĩa vụ nợ": dòng đầu là tổng; các mục "1. Món vay theo HĐTD…", "2. Thẻ tín dụng của…" hoặc dạng gọn
    /// "- Nợ gốc / + Lãi trong hạn / + Lãi quá hạn / - Dư nợ thẻ tín dụng: x (nợ gốc a, lãi phí b)".
    /// </summary>
    private void ParseTongNghiaVu01(List<string> lines, CustomerData c)
    {
        if (lines.Count == 0) return;
        c.TongDuNo = ParseNumber(AmountText(lines[0]));

        LoanData? loan = c.Loans.FirstOrDefault();
        TheTinDungData? card = null;
        bool inCard = false;

        LoanData EnsureLoan()
        {
            if (loan == null) { loan = new LoanData(); c.Loans.Add(loan); }
            return loan;
        }

        foreach (var raw in lines.Skip(1))
        {
            var line = raw.Trim();
            var lower = line.ToLower();
            var amt = AmountText(line);
            bool isHeader = Regex.IsMatch(line, @"^\d+[.)]\s");

            // "2. Thẻ…", "Thẻ tín dụng của…", hoặc "- Thẻ tín dụng của ông/bà …: x đồng"
            if ((isHeader && lower.Contains("thẻ")) ||
                Regex.IsMatch(lower, @"^-?\s*thẻ tín dụng(\s+của|\s*:)"))
            {
                inCard = true;
                var name = Regex.Replace(line, @"^\d+[.)]\s*|^-\s*", "");
                name = Regex.Replace(name, @"\s*theo\s+.*$|\s*:.*$", "", RegexOptions.IgnoreCase).Trim();
                card = new TheTinDungData { SoHopDong = name, TongText = amt, Tong = ParseNumber(amt) };
                c.TheTinDungs.Add(card);
                continue;
            }
            if (isHeader)
            {
                inCard = false;
                var hd = Regex.Match(line, @"số\s*:?\s*([\w/.-]+?)\s+ngày", RegexOptions.IgnoreCase).Groups[1].Value;
                loan = c.Loans.FirstOrDefault(l => hd.Length > 0 && (l.SoHDTD == hd || hd.StartsWith(l.SoHDTD) || l.SoHDTD.StartsWith(hd)))
                       ?? c.Loans.FirstOrDefault(l => string.IsNullOrEmpty(l.TongDuNoKhoanVayText))
                       ?? EnsureLoan();
                if (string.IsNullOrEmpty(loan.SoHDTD) && hd.Length > 0) loan.SoHDTD = hd;
                loan.TongDuNoKhoanVayText = amt;
                continue;
            }

            // Dạng gọn cũ: "- Dư nợ thẻ tín dụng: x đồng (nợ gốc a đồng, lãi phí b đồng)"
            if (lower.Contains("dư nợ thẻ"))
            {
                var goc = Regex.Match(line, @"nợ gốc\s*:?\s*([\d.,]+)", RegexOptions.IgnoreCase).Groups[1].Value;
                var lai = Regex.Match(line, @"lãi[^\d]*([\d.,]+)", RegexOptions.IgnoreCase).Groups[1].Value;
                var tong = Regex.Match(line, @":\s*([\d.,]+)\s*đồng").Groups[1].Value;
                c.TheTinDungs.Add(new TheTinDungData
                {
                    SoHopDong = "Thẻ tín dụng",
                    NoGoc = ParseNumber(goc),
                    LaiPhi = ParseNumber(lai),
                    TongText = tong,
                    Tong = ParseNumber(tong)
                });
                continue;
            }

            if (amt.Length == 0) continue;
            if (inCard && card != null)
            {
                if (lower.Contains("gốc") || lower.Contains("dư nợ gốc")) card.NoGoc += ParseNumber(amt);
                else if (lower.Contains("lãi") || lower.Contains("phí")) card.LaiPhi += ParseNumber(amt);
                continue;
            }

            var l2 = EnsureLoan();
            if (lower.Contains("nợ gốc")) { l2.NoGocText = amt; l2.NoGoc = ParseNumber(amt); }
            else if (lower.Contains("lãi trong hạn")) { l2.LaiTrongHanText = amt; l2.LaiTrongHan = ParseNumber(amt); }
            else if (lower.Contains("lãi quá hạn")) { l2.LaiQuaHanText = amt; l2.LaiQuaHan = ParseNumber(amt); }
        }

        foreach (var t in c.TheTinDungs.Where(t => t.Tong == 0))
            t.Tong = t.NoGoc + t.LaiPhi;
        foreach (var l in c.Loans.Where(l => string.IsNullOrEmpty(l.TongDuNoKhoanVayText) && l.NoGoc + l.LaiTrongHan + l.LaiQuaHan > 0))
            l.TongDuNoKhoanVayText = (l.NoGoc + l.LaiTrongHan + l.LaiQuaHan).ToString("N0");
    }
}
