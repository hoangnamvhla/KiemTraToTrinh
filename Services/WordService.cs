using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

public partial class WordService
{
    public List<CustomerData> ExtractCustomersFromWord(string filePath)
    {
        var result = new List<CustomerData>();
        string? tempDocx = null;

        try
        {
            var openPath = filePath;
            var ext = Path.GetExtension(filePath);
            if (string.Equals(ext, ".doc", StringComparison.OrdinalIgnoreCase))
            {
                tempDocx = ConvertDocToDocx(filePath);
                openPath = tempDocx;
            }
            else if (string.Equals(ext, ".pdf", StringComparison.OrdinalIgnoreCase))
            {
                tempDocx = PdfToDocxConverter.Convert(filePath);
                openPath = tempDocx;
            }

            using var doc = WordprocessingDocument.Open(openPath, false);
            var body = doc.MainDocumentPart?.Document.Body;
            if (body == null) return result;

            var fullText = ConvertTrieuDong(GetTextWithLineBreaks(body));
            var commonInfo = ExtractCommonInfo(fullText);

            if (IsMau01(body))
            {
                var c01 = ExtractMau01(body, commonInfo);
                if (c01 != null)
                {
                    result.Add(c01);
                    return result;
                }
                // V/v khớp từ khóa mẫu 01 nhưng không có bảng giới thiệu → đọc theo luồng chung
            }

            var vvMatches = Regex.Matches(fullText, @"\(V/v:.*?\)", RegexOptions.IgnoreCase);
            bool isMixedDocument = vvMatches.Count >= 2;

            var customerSections = SplitByCustomer(body);

            foreach (var section in customerSections)
            {
                var customer = ExtractCustomerFromRows(section, fullText);
                if (customer != null && !string.IsNullOrEmpty(customer.MaKH))
                {
                    customer.IsMixedDocument = isMixedDocument;
                    customer.TenBoPhan = commonInfo.TenBoPhan;
                    customer.ChiNhanh = commonInfo.ChiNhanh;
                    customer.LoaiToTrinh = commonInfo.LoaiToTrinh;
                    customer.CanCuHDTD = commonInfo.CanCuHDTD;
                    customer.CanCuHDTC = commonInfo.CanCuHDTC;
                    customer.NgayDeXuat = commonInfo.NgayDeXuat;
                    CopyThongTinPheDuyet(commonInfo, customer);
                    customer.TSBDs = ExtractTSBDFromTables(body, customer);
                    customer.DeXuats = ExtractDeXuatFromTables(body);
                    ExtractDeXuatTable(body, customer);  // Thêm dòng này
                    ExtractMienGiamInfo(fullText, customer);
                    ExtractLoanTableNewFormat(body, customer);  // Thêm dòng này
                    EnsureCanCuFromLoans(customer);
                    ApplyMau05(body, fullText, customer);
                    result.Add(customer);
                }
            }

            if (result.Count == 0)
            {
                var customer = ExtractSingleCustomer(body, fullText, commonInfo);
                if (customer != null)
                    result.Add(customer);
            }
        }
        catch { }
        finally
        {
            if (tempDocx != null)
            {
                try { File.Delete(tempDocx); } catch { }
            }
        }

        return result;
    }

    /// <summary>
    /// OpenXml không đọc được .doc (Word 97-2003) — chuyển sang .docx tạm.
    /// </summary>
    private static string ConvertDocToDocx(string docPath)
    {
        var tempDocx = Path.Combine(Path.GetTempPath(), $"word_{Guid.NewGuid():N}.docx");

        // File đuôi .doc nhưng nội dung thực là .docx (zip)
        var header = new byte[2];
        using (var fs = File.OpenRead(docPath))
            fs.Read(header, 0, 2);
        if (header[0] == (byte)'P' && header[1] == (byte)'K')
        {
            File.Copy(docPath, tempDocx, true);
            return tempDocx;
        }

        var wordType = Type.GetTypeFromProgID("Word.Application")
            ?? throw new InvalidOperationException("Cần cài Microsoft Word để đọc file .doc");

        dynamic? word = null;
        dynamic? document = null;
        try
        {
            word = Activator.CreateInstance(wordType)!;
            word.Visible = false;
            word.DisplayAlerts = 0;
            document = word.Documents.Open(docPath, false, true, false);
            const int wdFormatXMLDocument = 16;
            document.SaveAs2(tempDocx, wdFormatXMLDocument);
        }
        finally
        {
            if (document != null)
            {
                try { document.Close(false); } catch { }
                System.Runtime.InteropServices.Marshal.ReleaseComObject(document);
            }
            if (word != null)
            {
                try { word.Quit(false); } catch { }
                System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
            }
        }

        return tempDocx;
    }

    private static void CopyThongTinPheDuyet(CustomerData from, CustomerData to)
    {
        to.SoToTrinh = from.SoToTrinh;
        to.KinhGui = from.KinhGui;
        to.ThoiHanThucHien = from.ThoiHanThucHien;
    }

    private CustomerData ExtractCommonInfo(string fullText)
    {
        var info = new CustomerData();

        var boPhanMatch = Regex.Match(fullText, @"HUB\s+([^\n]+)", RegexOptions.IgnoreCase);
        if (boPhanMatch.Success) info.TenBoPhan = CleanText(boPhanMatch.Groups[1].Value);

        // Lấy Chi nhánh đầy đủ
        var chiNhanhMatch = Regex.Match(fullText, @"Chi nhánh\s+([^;\n\)]+)", RegexOptions.IgnoreCase);
        if (chiNhanhMatch.Success)
            info.ChiNhanh = "Chi nhánh " + CleanText(chiNhanhMatch.Groups[1].Value).TrimEnd(')', ' ');
        else
        {
            var pgdMatch = Regex.Match(fullText, @"PGD\s+([^;\n\)]+)", RegexOptions.IgnoreCase);
            if (pgdMatch.Success)
                info.ChiNhanh = "PGD " + CleanText(pgdMatch.Groups[1].Value).TrimEnd(')', ' ');
        }

        var loaiMatch = Regex.Match(fullText, @"V/v:\s*([^\n]+)", RegexOptions.IgnoreCase);
        if (loaiMatch.Success) info.LoaiToTrinh = CleanText(loaiMatch.Groups[1].Value);

        info.CanCuHDTD = ExtractMultipleContracts(fullText, "Hợp đồng tín dụng số", "HĐTD số");
        info.CanCuHDTC = ExtractMultipleContracts(fullText, "Hợp đồng thế chấp số", "HĐTC số");
        if (string.IsNullOrEmpty(info.CanCuHDTC))
            info.CanCuHDTC = ExtractMultipleContracts(fullText, "Hợp đồng thế chấp tài sản số", "HĐTC số");

        var ngayDXMatch = Regex.Match(fullText, @"đến ngày\s*(\d{2}/\d{2}/\d{4})", RegexOptions.IgnoreCase);
        if (ngayDXMatch.Success) info.NgayDeXuat = ngayDXMatch.Groups[1].Value;

        // "Số: : 34.2026.TT-SACOMBANK.SBA.HY" (bảng đầu trang, PDF có thêm dấu ":" của cột thứ hai)
        var soMatch = Regex.Match(fullText, @"^\s*Số\s*[:|][ \t:|]*([^\n|]*)", RegexOptions.IgnoreCase | RegexOptions.Multiline);
        if (soMatch.Success) info.SoToTrinh = CleanText(soMatch.Groups[1].Value).Trim(' ', ':');

        var kinhGuiMatch = Regex.Match(fullText, @"Kính\s+(?:gửi|trình)\s*:\s*([^\n]+)", RegexOptions.IgnoreCase);
        if (kinhGuiMatch.Success) info.KinhGui = CleanText(kinhGuiMatch.Groups[1].Value);

        var thoiHanMatch = Regex.Match(fullText, @"Thời hạn[^:\n]{0,60}:\s*(\d{1,2}/\d{1,2}/\d{4})", RegexOptions.IgnoreCase);
        if (thoiHanMatch.Success) info.ThoiHanThucHien = thoiHanMatch.Groups[1].Value;

        return info;
    }

    private List<List<TableRow>> SplitByCustomer(Body body)
    {
        var sections = new List<List<TableRow>>();
        var currentSection = new List<TableRow>();
        var pendingRows = new List<TableRow>();
        string lastMaKH = "";

        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var label = GetCellText(cells[0]).ToLower().Trim();
                var value = GetCellText(cells[1]).Trim();

                if (label.Contains("phê duyệt") || label.Contains("chủ tịch") ||
                    label.Contains("thành viên") || label.Contains("ký số") ||
                    label.Contains("người lập"))
                    break;

                if (label.Contains("mã khách hàng") && !IsSpouseOrRepLabel(label))
                {
                    var maKH = Regex.Match(value, @"\d+").Value;
                    if (!string.IsNullOrEmpty(maKH) && maKH != lastMaKH)
                    {
                        if (currentSection.Count > 0)
                            sections.Add(new List<TableRow>(currentSection));
                        currentSection.Clear();
                        currentSection.AddRange(pendingRows);
                        pendingRows.Clear();
                        lastMaKH = maKH;
                    }
                }

                if (label.Contains("tên khách hàng") || label.Contains("cccd") ||
                    label.Contains("mst") || label.Contains("gcn") || label.Contains("năm sinh") ||
                    label.Contains("năm thành lập") || label.Contains("địa chỉ") || label.Contains("ngành nghề"))
                {
                    pendingRows.Add(row);
                }

                currentSection.Add(row);
            }
        }

        if (currentSection.Count > 0)
            sections.Add(currentSection);

        return sections;
    }

    /// <summary>
    /// Nhãn "Vợ/chồng - Năm sinh – Mã khách hàng (nếu có)" chứa "mã khách hàng" nhưng không phải KH chính.
    /// </summary>
    private static bool IsSpouseOrRepLabel(string labelLower)
        => labelLower.Contains("vợ") || labelLower.Contains("chồng") ||
           labelLower.Contains("đdpl") || labelLower.Contains("đại diện");

    private CustomerData? ExtractCustomerFromRows(List<TableRow> rows, string fullText)
    {
        var customer = new CustomerData { Source = "Word" };
        customer.Loans = new List<LoanData>();

        LoanData? currentLoan = null;
        string ngayDuNo = "";
        bool tenKHSet = false, maKHSet = false, cccdSet = false, loaiLocked = false;

        var ngayDuNoMatch = Regex.Match(fullText, @"tạm tính đến ngày\s*(\d{1,2}/\d{1,2}/\d{4})", RegexOptions.IgnoreCase);
        if (ngayDuNoMatch.Success)
            ngayDuNo = NormalizeDate(ngayDuNoMatch.Groups[1].Value);

        foreach (var row in rows)
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count < 1) continue;

            var label = GetCellText(cells[0]).Trim();
            var labelLower = label.ToLower();
            var value = cells.Count >= 2 ? GetCellText(cells[1]).Trim() : "";

            if (labelLower.Contains("phê duyệt") || labelLower.Contains("chủ tịch") ||
                labelLower.Contains("thành viên") || labelLower.Contains("ký số"))
                break;

            if (labelLower.Contains("tên khách hàng") && !tenKHSet)
            {
                customer.TenKH = CleanText(value);
                tenKHSet = true;
            }
            else if (labelLower.Contains("mã khách hàng") && !maKHSet && !IsSpouseOrRepLabel(labelLower))
            {
                customer.MaKH = Regex.Match(value, @"\d+").Value;
                maKHSet = true;
            }
            else if (labelLower.Contains("cccd") && !cccdSet)
            {
                customer.CCCD_MST = Regex.Match(value, @"\d+").Value;
                customer.LoaiKH = "CaNhan";
                cccdSet = true;
                // Mẫu dùng chung CN/DN ("MST/MSDN/CCCD"): phân loại theo giá trị — CCCD 9/12 số, MST 10/13 số
                if ((labelLower.Contains("mst") || labelLower.Contains("msdn")) && customer.CCCD_MST.Length > 0)
                {
                    customer.LoaiKH = customer.CCCD_MST.Length is 9 or 12 ? "CaNhan" : "DoanhNghiep";
                    loaiLocked = true;
                }
            }
            else if ((labelLower.Contains("mst") || labelLower.Contains("msdn") || labelLower.Contains("gcn đkdn")) && !cccdSet)
            {
                customer.CCCD_MST = Regex.Match(value, @"\d+").Value;
                customer.LoaiKH = "DoanhNghiep";
                cccdSet = true;
            }
            else if (labelLower.Contains("địa chỉ") && string.IsNullOrEmpty(customer.DiaChi))
                customer.DiaChi = CleanText(value);
            else if ((labelLower.Contains("đdpl") || labelLower.Contains("đại diện") || labelLower.Contains("vợ") || labelLower.Contains("chồng")) && string.IsNullOrEmpty(customer.VoChong_DDPL))
                customer.VoChong_DDPL = CleanText(value);
            else if (labelLower.Contains("năm thành lập") && string.IsNullOrEmpty(customer.NamSinh_ThanhLap))
            {
                customer.NamSinh_ThanhLap = Regex.Match(value, @"\d{4}").Value;
                if (!loaiLocked) customer.LoaiKH = "DoanhNghiep";
            }
            else if (labelLower.Contains("năm sinh") && !labelLower.Contains("đdpl") && !labelLower.Contains("vợ") && !labelLower.Contains("chồng") && string.IsNullOrEmpty(customer.NamSinh_ThanhLap))
                customer.NamSinh_ThanhLap = Regex.Match(value, @"\d{4}").Value;
            else if (labelLower.Contains("ngành nghề") && string.IsNullOrEmpty(customer.NganhNghe))
            {
                customer.NganhNghe = CleanText(value);
                if (!loaiLocked) customer.LoaiKH = "DoanhNghiep";
            }

            // Tổng nghĩa vụ nợ của KH (không lấy nhầm "Tổng dư nợ khoản vay/thẻ")
            if (labelLower.Contains("tổng nghĩa vụ nợ"))
                customer.TongDuNo = ParseNumber(value);

            if (labelLower.Contains("hđtd số") || labelLower.Contains("hdtd số"))
            {
                if (currentLoan != null && !string.IsNullOrEmpty(currentLoan.SoHDTD))
                    customer.Loans.Add(currentLoan);
                currentLoan = new LoanData { SoHDTD = Regex.Match(value, @"[\w\d]+").Value, NgayDuNo = ngayDuNo };
            }
            else if (currentLoan != null && !string.IsNullOrEmpty(value))
            {
                if (labelLower.Contains("ký ngày"))
                    currentLoan.NgayKy = Regex.Match(value, @"\d{2}/\d{2}/\d{4}").Value;
                else if (labelLower.Contains("số tiền giải ngân"))
                    currentLoan.SoTienGiaiNganText = GetOriginalNumber(value);
                else if ((labelLower.Contains("lãi suất vay") || labelLower == "lãi suất") && !labelLower.Contains("bình quân") && !labelLower.Contains("phạt"))
                    currentLoan.LaiSuat = ExtractLaiSuat(value);
                else if (labelLower.Contains("thời hạn"))
                    currentLoan.ThoiHan = CleanText(value);
                else if (labelLower.Contains("mục đích"))
                    currentLoan.MucDich = CleanText(value);
                else if (labelLower.Contains("ngày quá hạn"))
                    currentLoan.NgayQuaHan = Regex.Match(value, @"\d{2}/\d{2}/\d{4}").Value;
                else if (labelLower.Contains("nhóm nợ"))
                    currentLoan.NhomNo = Regex.Match(value, @"\d+").Value;
                else if (labelLower.Contains("tình trạng"))
                {
                    currentLoan.TinhTrangNo = CleanText(value);
                    var dprrMatch = Regex.Match(value, @"đã trích\s*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (dprrMatch.Success)
                        currentLoan.DPRR_DaTrichText = dprrMatch.Groups[1].Value;
                }
                else if (labelLower.Contains("dprr") || labelLower.Contains("dự phòng"))
                    currentLoan.DPRR_DaTrichText = GetOriginalNumber(value);
                else if (labelLower.Contains("nợ phải thanh toán"))
                    currentLoan.NoPhaiThanhToanText = GetOriginalNumber(value);
                else if (labelLower.Contains("nợ gốc") && !labelLower.Contains("phạt") && !labelLower.Contains("thẻ"))
                    currentLoan.NoGocText = GetOriginalNumber(value);
                else if (labelLower.Contains("lãi trong hạn") && !labelLower.Contains("phạt"))
                    currentLoan.LaiTrongHanText = GetOriginalNumber(value);
                else if (labelLower.Contains("lãi quá hạn") && !labelLower.Contains("phạt"))
                    currentLoan.LaiQuaHanText = GetOriginalNumber(value);
                else if (labelLower.Contains("lãi phạt gốc"))
                {
                    currentLoan.LaiPhatGoc_TongText = GetOriginalNumber(value);
                    var match100 = Regex.Match(value, @"100%[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (match100.Success) currentLoan.LaiPhatGoc_100 = ParseNumber(match100.Groups[1].Value);
                    var match50 = Regex.Match(value, @"50%[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (match50.Success) currentLoan.LaiPhatGoc_50 = ParseNumber(match50.Groups[1].Value);
                }
                else if (labelLower.Contains("lãi phạt lãi"))
                    currentLoan.LaiPhatLaiText = GetOriginalNumber(value);
                else if (labelLower.Contains("thẻ tín dụng"))
                {
                    var tongMatch = Regex.Match(value, @"Tổng[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (tongMatch.Success) currentLoan.TheTinDung_Tong = ParseNumber(tongMatch.Groups[1].Value);
                    var gocMatch = Regex.Match(value, @"Nợ gốc[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (gocMatch.Success) currentLoan.TheTinDung_NoGoc = ParseNumber(gocMatch.Groups[1].Value);
                    var laiMatch = Regex.Match(value, @"lãi[^:]*[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                    if (laiMatch.Success) currentLoan.TheTinDung_LaiPhi = ParseNumber(laiMatch.Groups[1].Value);
                }
            }
        }

        if (currentLoan != null && !string.IsNullOrEmpty(currentLoan.SoHDTD))
            customer.Loans.Add(currentLoan);

        customer.NgayDuNo = ngayDuNo;
        foreach (var loan in customer.Loans)
        {
            if (string.IsNullOrEmpty(loan.NgayDuNo))
                loan.NgayDuNo = ngayDuNo;
        }

        // Nếu chưa có Tổng nghĩa vụ, lấy từ fullText
        if (customer.TongDuNo == 0)
        {
            var tongNvMatch = Regex.Match(fullText, @"Tổng nghĩa vụ nợ của KH[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
            if (tongNvMatch.Success)
                customer.TongDuNo = ParseNumber(tongNvMatch.Groups[1].Value);
        }

        if (string.IsNullOrEmpty(customer.LoaiKH) || customer.LoaiKH == "CaNhan")
        {
            if (customer.TenKH.ToLower().Contains("công ty") || customer.TenKH.ToLower().Contains("cty"))
                customer.LoaiKH = "DoanhNghiep";
        }

        // Tổng hợp cấp KH từ các loan
        customer.NoGoc_Tong = customer.Loans.Sum(l => ParseNumber(l.NoGocText));
        customer.LaiTrongHan_Tong = customer.Loans.Sum(l => ParseNumber(l.LaiTrongHanText));
        customer.LaiQuaHan_Tong = customer.Loans.Sum(l => ParseNumber(l.LaiQuaHanText));
        customer.NhomNo = customer.Loans.FirstOrDefault(l => !string.IsNullOrEmpty(l.NhomNo))?.NhomNo ?? "";

        return string.IsNullOrEmpty(customer.MaKH) ? null : customer;
    }

    private string ExtractLaiSuat(string value)
    {
        var match = Regex.Match(value, @"(\d+[.,]?\d*)\s*%", RegexOptions.IgnoreCase);
        if (match.Success)
            return match.Groups[1].Value.Replace(",", ".") + "%/năm";
        return CleanText(value);
    }

    private CustomerData? ExtractSingleCustomer(Body body, string fullText, CustomerData commonInfo)
    {
        var rows = new List<TableRow>();
        foreach (var table in body.Descendants<Table>())
            rows.AddRange(table.Elements<TableRow>());

        var customer = ExtractCustomerFromRows(rows, fullText);
        if (customer != null)
        {
            customer.TenBoPhan = commonInfo.TenBoPhan;
            customer.ChiNhanh = commonInfo.ChiNhanh;
            customer.LoaiToTrinh = commonInfo.LoaiToTrinh;
            customer.CanCuHDTD = commonInfo.CanCuHDTD;
            customer.CanCuHDTC = commonInfo.CanCuHDTC;
            customer.NgayDeXuat = commonInfo.NgayDeXuat;
            CopyThongTinPheDuyet(commonInfo, customer);
            customer.TSBDs = ExtractTSBDFromTables(body, customer);
            customer.DeXuats = ExtractDeXuatFromTables(body);
            ExtractDeXuatTable(body, customer);  // Thêm dòng này
            ExtractMienGiamInfo(fullText, customer);
            ExtractLoanTableNewFormat(body, customer);  // Thêm dòng này
            EnsureCanCuFromLoans(customer);
            ApplyMau05(body, fullText, customer);
        }
        return customer;
    }

    private List<TSBDData> ExtractTSBDFromTables(Body body, CustomerData customer)
    {
        var tsbds = new List<TSBDData>();
        bool inTSBDTable = false;
        bool hasNghiaVuColumns = false;
        bool trieuDong = false;

        decimal Money(TableCell cell) => ParseMoney(GetCellText(cell, convertTrieuDong: false), trieuDong);

        foreach (var table in body.Descendants<Table>())
        {
            // Mỗi bảng xét riêng: dòng "Tổng cộng" của bảng sau (chi phí, số tiền đã trả…) không phải của TSBĐ
            inTSBDTable = false;
            trieuDong = false;

            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var firstCell = GetCellText(cells[0]).Trim();
                var firstLower = firstCell.ToLower();
                var secondCell = cells.Count > 1 ? GetCellText(cells[1]).Trim() : "";

                if (firstLower.Contains("phê duyệt") || firstLower.Contains("chủ tịch") ||
                    firstLower.Contains("thành viên") || firstLower.Contains("ký số") ||
                    firstLower.Contains("người lập"))
                    break;

                // Phát hiện header table TSBĐ
                if (!inTSBDTable && (secondCell.ToLower().Contains("thông tin tsbđ") ||
                    (firstLower.Contains("stt") && IsTsbdHeader(cells))))
                {
                    inTSBDTable = true;
                    trieuDong = HasTrieuDongUnit(table);
                    // Kiểm tra có cột Nghĩa vụ không
                    var headerText = string.Join(" ", cells.Select(c => GetCellText(c).ToLower()));
                    hasNghiaVuColumns = headerText.Contains("nghĩa vụ") || headerText.Contains("nợ gốc");
                    continue;
                }

                if (!inTSBDTable) continue;

                // Dòng Tổng cộng — lấy theo cột lưới (thường gộp STT + Thông tin TSBĐ); mẫu 01 đặt dòng này trước TS1
                if (firstLower.Contains("tổng cộng") || (string.IsNullOrWhiteSpace(firstCell) && secondCell.ToLower().StartsWith("tổng cộng")))
                {
                    var grid = CellsByGridColumn(cells);
                    decimal At(int col) => grid.TryGetValue(col, out var c) ? Money(c) : 0;
                    customer.TSBD_TongCong = grid.ContainsKey(2) ? At(2) : (cells.Count > 1 ? Money(cells[1]) : 0);
                    customer.TSBD_TrieuDong = trieuDong;
                    if (hasNghiaVuColumns && grid.Keys.Any(k => k >= 4))
                    {
                        customer.HasTSBD_TongCongNghiaVu = true;
                        customer.TSBD_TongCong_NoGoc = At(4);
                        customer.TSBD_TongCong_LaiTrongHan = At(5);
                        customer.TSBD_TongCong_LaiQuaHan = At(6);
                        customer.TSBD_TongCong_Tong = At(7);
                    }
                    if (tsbds.Count > 0) break;
                    continue;
                }

                // Dòng nghĩa vụ con của TS phía trên (STT/Thông tin TSBĐ gộp dọc): khoản vay, thẻ DN, thẻ cá nhân…
                if (string.IsNullOrWhiteSpace(firstCell) && hasNghiaVuColumns && tsbds.Count > 0)
                {
                    var grid = CellsByGridColumn(cells);
                    decimal At(int col) => grid.TryGetValue(col, out var c) ? Money(c) : 0;
                    var last = tsbds[^1];
                    last.NghiaVu_NoGoc += At(4);
                    last.NghiaVu_LaiTrongHan += At(5);
                    last.NghiaVu_LaiQuaHan += At(6);
                    last.NghiaVu_Tong += At(7);
                    continue;
                }

                // Dòng dữ liệu TS1, TS2 hoặc số
                if (firstLower.StartsWith("ts") || int.TryParse(firstCell, out _))
                {
                    var tsbd = new TSBDData
                    {
                        MoTa = secondCell,
                        DinhGiaChoVay = cells.Count > 2 ? Money(cells[2]) : 0,
                        DinhGiaGanNhat = cells.Count > 3 ? Money(cells[3]) : 0
                    };

                    // Lấy STT từ TS1, TS2 hoặc số
                    if (firstLower.StartsWith("ts"))
                        tsbd.STT = int.TryParse(Regex.Match(firstCell, @"\d+").Value, out var stt) ? stt : tsbds.Count + 1;
                    else
                        tsbd.STT = int.Parse(firstCell);

                    // Lấy cột Nghĩa vụ nếu có (cột 4, 5, 6, 7)
                    if (hasNghiaVuColumns && cells.Count > 4)
                    {
                        tsbd.NghiaVu_NoGoc = cells.Count > 4 ? Money(cells[4]) : 0;
                        tsbd.NghiaVu_LaiTrongHan = cells.Count > 5 ? Money(cells[5]) : 0;
                        tsbd.NghiaVu_LaiQuaHan = cells.Count > 6 ? Money(cells[6]) : 0;
                        tsbd.NghiaVu_Tong = cells.Count > 7 ? Money(cells[7]) : 0;
                    }

                    tsbds.Add(tsbd);
                }
            }
        }

        return tsbds;
    }

    /// <summary>
    /// Header bảng TSBĐ (khác bảng chi phí "STT | Khoản chi phí…").
    /// </summary>
    private bool IsTsbdHeader(List<TableCell> cells)
    {
        var text = string.Join(" ", cells.Select(c => GetCellText(c).ToLower()));
        return text.Contains("tsbđ") || text.Contains("tsbd") || text.Contains("tài sản") ||
               text.Contains("định giá");
    }

    private string GetCellText(TableCell cell) => GetCellText(cell, convertTrieuDong: true);

    private string GetCellText(TableCell cell, bool convertTrieuDong)
    {
        var texts = cell.Descendants<Paragraph>().Select(p => string.Join("", p.Descendants<Text>().Select(t => t.Text))).Where(t => !string.IsNullOrWhiteSpace(t));
        // Word có thể lưu dấu tiếng Việt dạng tách rời (a + dấu sắc) và khoảng trắng đặc biệt
        var text = string.Join(" ", texts)
            .Normalize(System.Text.NormalizationForm.FormC)
            .Replace('\u00A0', ' ')
            .Replace("\u200B", "");
        return convertTrieuDong ? ConvertTrieuDong(text.Trim()) : text.Trim();
    }

    private static readonly Regex TrieuDongRegex = new(
        @"(\d[\d.,]*)\s*(?:trđ|tr\.đ|tr\s+đ|triệu\s+đồng|triệu)(?!\p{L})",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private string ExtractMultipleContracts(string fullText, string keywordFull, string keywordShort)
    {
        var results = new List<string>();
        var seenNumbers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void AddEntry(string soHd, string? ngay)
        {
            soHd = CleanText(soHd).TrimEnd(';', ',', '.');
            // "Hợp đồng tín dụng số 2023... ký ngày dd/mm/yyyy"
            soHd = Regex.Replace(soHd, @"\s+ký$", "", RegexOptions.IgnoreCase);
            if (string.IsNullOrEmpty(soHd)) return;
            // Bỏ placeholder mẫu
            if (soHd.StartsWith("[") || soHd.Contains("…") || soHd.Contains("...")) return;
            if (!seenNumbers.Add(soHd)) return;

            ngay = string.IsNullOrWhiteSpace(ngay) ? "" : NormalizeDate(ngay);
            results.Add(string.IsNullOrEmpty(ngay) ? $"{soHd} ngày" : $"{soHd} ngày {ngay}");
        }

        // 1) Ưu tiên dòng "Căn cứ HĐTD/HĐTC số: ..." (có hoặc không có ngày)
        var canCuPatterns = new[]
        {
            $@"Căn\s*cứ\s+{Regex.Escape(keywordShort)}\s*:?\s*([0-9A-Za-z\-/]+)\s*ngày\s*(\d{{1,2}}/\d{{1,2}}/\d{{4}})",
            $@"Căn\s*cứ\s+{Regex.Escape(keywordShort)}\s*:?\s*([0-9A-Za-z\-/]+)\s*ngày",
            $@"Căn\s*cứ\s+{Regex.Escape(keywordFull)}\s*:?\s*([0-9A-Za-z\-/]+)\s*ngày\s*(\d{{1,2}}/\d{{1,2}}/\d{{4}})",
            $@"Căn\s*cứ\s+{Regex.Escape(keywordFull)}\s*:?\s*([0-9A-Za-z\-/]+)\s*ngày"
        };

        foreach (var pattern in canCuPatterns)
        {
            foreach (Match match in Regex.Matches(fullText, pattern, RegexOptions.IgnoreCase))
            {
                var ngay = match.Groups.Count > 2 ? match.Groups[2].Value : "";
                AddEntry(match.Groups[1].Value, ngay);
            }
        }

        if (results.Count > 0)
            return string.Join("; ", results);

        // 2) Fallback: mẫu cũ "Hợp đồng tín dụng số ... ngày dd/mm/yyyy"
        var fallbackPatterns = new[]
        {
            $@"{Regex.Escape(keywordFull)}\s*:?\s*([^\n;]+?)\s*ngày\s*(\d{{1,2}}/\d{{1,2}}/\d{{4}})",
            $@"{Regex.Escape(keywordShort)}\s*:?\s*([^\n;]+?)\s*ngày\s*(\d{{1,2}}/\d{{1,2}}/\d{{4}})"
        };

        foreach (var pattern in fallbackPatterns)
        {
            foreach (Match match in Regex.Matches(fullText, pattern, RegexOptions.IgnoreCase))
                AddEntry(match.Groups[1].Value, match.Groups[2].Value);
        }

        return string.Join("; ", results);
    }

    private void ExtractLoanTableNewFormat(Body body, CustomerData customer)
    {
        foreach (var table in body.Descendants<Table>())
        {
            var rows = table.Elements<TableRow>().ToList();
            if (rows.Count < 2) continue;

            int hdtdRowIndex = -1;
            string ngayDuNo = "";

            for (int i = 0; i < rows.Count; i++)
            {
                var cells = rows[i].Elements<TableCell>().ToList();
                if (cells.Count > 0)
                {
                    var cellText = GetCellText(cells[0]).ToLower();
                    if (cellText.Contains("hđtd số"))
                        hdtdRowIndex = i;

                    var ngayMatch = Regex.Match(cellText, @"tạm tính đến ngày\s*(\d{1,2}/\d{1,2}/\d{4})", RegexOptions.IgnoreCase);
                    if (ngayMatch.Success)
                        ngayDuNo = NormalizeDate(ngayMatch.Groups[1].Value);
                }
            }

            if (hdtdRowIndex < 0) continue;

            var hdtdRow = rows[hdtdRowIndex].Elements<TableCell>().ToList();
            int colCount = hdtdRow.Count - 1;
            if (colCount <= 0) continue;

            customer.Loans.Clear();
            customer.TheTinDungs.Clear();

            // Cột có số liệu khoản vay (Ký ngày, Số tiền giải ngân, Nợ gốc…) dù ô "HĐTD số" để trống
            // (Excel thiếu COMMITMENT_ID nên tờ trình tạo ra không có số HĐTD)
            bool CotCoSoLieu(int col)
            {
                for (int r = hdtdRowIndex + 1; r < rows.Count; r++)
                {
                    var c = rows[r].Elements<TableCell>().ToList();
                    if (c.Count <= col) continue;
                    var lb = NormalizeVietnamese(GetCellText(c[0]).ToLower().Trim());
                    if (lb.Contains("tong nghia vu no")) break;
                    if (!(lb.Contains("ky ngay") || lb.Contains("so tien giai ngan") || lb.Contains("no goc"))) continue;
                    if (lb.Contains("the")) continue;
                    var v = GetCellText(c[col]).Trim();
                    if (v.Length > 0 && !v.StartsWith("[")) return true;
                }
                return false;
            }

            var loans = new List<LoanData>();
            for (int col = 1; col <= colCount; col++)
            {
                var hdtd = GetCellText(hdtdRow[col]).Trim();
                if (!string.IsNullOrEmpty(hdtd) && !hdtd.StartsWith("[") && hdtd.Length > 5)
                    loans.Add(new LoanData { SoHDTD = hdtd, NgayDuNo = ngayDuNo });
                else if (string.IsNullOrEmpty(hdtd) && CotCoSoLieu(col))
                    loans.Add(new LoanData { SoHDTD = "", NgayDuNo = ngayDuNo });
            }

            var thes = new List<TheTinDungData>();
            // Mỗi khối "Số hợp đồng thẻ" mới (nhiều thẻ xếp dọc) bắt đầu từ chỉ số thẻ kế tiếp
            int cardBase = 0;

            for (int rowIdx = hdtdRowIndex + 1; rowIdx < rows.Count; rowIdx++)
            {
                var cells = rows[rowIdx].Elements<TableCell>().ToList();
                if (cells.Count == 0) continue;

                var label = GetCellText(cells[0]).ToLower().Trim();
                var labelNorm = NormalizeVietnamese(label);

                // Header thẻ (merged 1 cell) — bỏ qua
                if (labelNorm.Contains("thong tin the tin dung") && !labelNorm.Contains("so hop dong") && !labelNorm.Contains("du no"))
                    continue;

                if (labelNorm.Contains("tong nghia vu no"))
                    break;

                if (cells.Count < 2) continue;

                bool isCardRow = labelNorm.Contains("so hop dong the")
                    || labelNorm.Contains("thong tin du no the")
                    || labelNorm.Contains("tong du no the");

                // Dòng thẻ: cột 1..n là từng thẻ (không phụ thuộc số khoản vay)
                if (isCardRow)
                {
                    if (labelNorm.Contains("so hop dong the"))
                        cardBase = thes.Count;

                    for (int col = 1; col < cells.Count; col++)
                    {
                        var value = GetCellText(cells[col]).Trim();
                        if (string.IsNullOrWhiteSpace(value) || value.StartsWith("[")) continue;

                        int idx = cardBase + col - 1;
                        while (thes.Count <= idx)
                            thes.Add(new TheTinDungData());
                        var the = thes[idx];

                        if (labelNorm.Contains("so hop dong the"))
                        {
                            // Có mẫu ghi số thẻ, có mẫu ghi tên chủ thẻ
                            var soHD = Regex.Match(value, @"\d{6,}").Value;
                            the.SoHopDong = !string.IsNullOrEmpty(soHD) ? soHD : CleanText(value);
                        }
                        else if (labelNorm.Contains("thong tin du no the"))
                        {
                            var gocMatch = Regex.Match(value, @"gốc[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                            if (gocMatch.Success) the.NoGoc = ParseNumber(gocMatch.Groups[1].Value);
                            var laiMatch = Regex.Match(value, @"lãi[^:]*[:\s]*([\d.,]+)", RegexOptions.IgnoreCase);
                            if (laiMatch.Success) the.LaiPhi = ParseNumber(laiMatch.Groups[1].Value);
                            if (the.Tong == 0) the.Tong = the.NoGoc + the.LaiPhi;
                        }
                        else if (labelNorm.Contains("tong du no the"))
                        {
                            the.TongText = CleanText(value);
                            the.Tong = ParseNumber(value);
                        }
                    }
                    continue;
                }

                for (int col = 1; col < cells.Count && col - 1 < loans.Count; col++)
                {
                    var value = GetCellText(cells[col]).Trim();
                    int idx = col - 1;
                    var loan = loans[idx];

                    if (labelNorm.Contains("ky ngay"))
                        loan.NgayKy = Regex.Match(value, @"\d{2}/\d{2}/\d{4}").Value;
                    else if (labelNorm.Contains("so tien giai ngan"))
                        loan.SoTienGiaiNganText = GetOriginalNumber(value);
                    else if (labelNorm.Contains("lai suat"))
                        loan.LaiSuat = ExtractLaiSuat(value);
                    else if (labelNorm.Contains("thoi han"))
                        loan.ThoiHan = CleanText(value);
                    else if (labelNorm.Contains("muc dich"))
                        loan.MucDich = CleanText(value);
                    else if (labelNorm.Contains("ngay qua han"))
                        loan.NgayQuaHan = Regex.Match(value, @"\d{2}/\d{2}/\d{4}").Value;
                    else if (labelNorm.Contains("nhom no"))
                        loan.NhomNo = Regex.Match(value, @"\d+").Value;
                    else if (labelNorm.Contains("tinh trang"))
                        loan.TinhTrangNo = CleanText(value);
                    else if (labelNorm.Contains("du phong") || labelNorm.Contains("dprr"))
                        loan.DPRR_DaTrichText = GetOriginalNumber(value);
                    else if (labelNorm.Contains("no goc") && !labelNorm.Contains("the"))
                        loan.NoGocText = GetOriginalNumber(value);
                    else if (labelNorm.Contains("lai trong han"))
                        loan.LaiTrongHanText = GetOriginalNumber(value);
                    else if (labelNorm.Contains("lai qua han"))
                        loan.LaiQuaHanText = GetOriginalNumber(value);
                    else if (labelNorm.Contains("tong du no khoan vay"))
                        loan.TongDuNoKhoanVayText = GetOriginalNumber(value);
                }
            }

            customer.Loans.AddRange(loans);
            foreach (var the in thes)
            {
                if (the.Tong == 0 && (the.NoGoc > 0 || the.LaiPhi > 0))
                    the.Tong = the.NoGoc + the.LaiPhi;
            }
            customer.TheTinDungs.AddRange(thes.Where(t =>
                !string.IsNullOrEmpty(t.SoHopDong) || t.NoGoc > 0 || t.LaiPhi > 0 || t.Tong > 0));

            customer.NoGoc_Tong = loans.Sum(l => ParseNumber(l.NoGocText));
            customer.LaiTrongHan_Tong = loans.Sum(l => ParseNumber(l.LaiTrongHanText));
            customer.LaiQuaHan_Tong = loans.Sum(l => ParseNumber(l.LaiQuaHanText));

            // Ưu tiên dòng "Tổng nghĩa vụ nợ của KH" (gồm khoản vay + thẻ)
            decimal? tongNghiaVu = null;
            foreach (var row in rows)
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;
                var labelNormNv = NormalizeVietnamese(GetCellText(cells[0]).ToLower().Trim());
                if (labelNormNv.Contains("tong nghia vu no"))
                {
                    tongNghiaVu = ParseNumber(GetCellText(cells[1]));
                    break;
                }
            }

            if (tongNghiaVu.HasValue && tongNghiaVu.Value > 0)
            {
                customer.TongDuNo = tongNghiaVu.Value;
            }
            else
            {
                var theTong = customer.TheTinDungs.Sum(t =>
                    t.Tong > 0 ? t.Tong : t.NoGoc + t.LaiPhi);
                var kvTong = loans.Sum(l => ParseNumber(l.TongDuNoKhoanVayText));
                if (kvTong == 0)
                    kvTong = loans.Sum(l => ParseNumber(l.NoGocText) + ParseNumber(l.LaiTrongHanText) + ParseNumber(l.LaiQuaHanText));
                customer.TongDuNo = kvTong + theTong;
            }

            break;
        }
    }

    /// <summary>
    /// Nếu không trích được dòng Căn cứ HĐTD, ghép từ danh sách khoản vay đã đọc.
    /// </summary>
    private static void EnsureCanCuFromLoans(CustomerData customer)
    {
        if (!string.IsNullOrWhiteSpace(customer.CanCuHDTD)) return;
        if (customer.Loans == null || customer.Loans.Count == 0) return;

        var parts = customer.Loans
            .Where(l => !string.IsNullOrWhiteSpace(l.SoHDTD) && l.SoHDTD != "TTD")
            .Select(l => string.IsNullOrWhiteSpace(l.NgayKy)
                ? $"{l.SoHDTD} ngày"
                : $"{l.SoHDTD} ngày {l.NgayKy}")
            .ToList();

        if (parts.Count > 0)
            customer.CanCuHDTD = string.Join("; ", parts);
    }

}

