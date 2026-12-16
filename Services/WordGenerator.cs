using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

public partial class WordGenerator
{
    private ExcelService? _excelService;
    private string? _khoanNoFile;
    private List<HDVayTSBD>? _hdvayData;

    /// <summary>
    /// Tạo tờ trình từ file mẫu. Phần dùng chung (thay chữ, bảng KH / khoản vay / TSBĐ) chạy cho mọi mẫu;
    /// phần riêng của từng mẫu nằm ở WordGenerator.MauXX.cs.
    /// </summary>
    public void GenerateToTrinh(
        string templatePath,
        string outputPath,
        CustomerData customer,
        ExcelService? excelService = null,
        string? khoanNoFile = null,
        List<HDVayTSBD>? hdvayData = null,
        string? ngayDuNo = null)
    {
        _excelService = excelService;
        _khoanNoFile = khoanNoFile;
        _hdvayData = hdvayData;

        File.Copy(templatePath, outputPath, true);

        using var doc = WordprocessingDocument.Open(outputPath, true);
        var body = doc.MainDocumentPart?.Document.Body;
        if (body == null) return;

        var mau = MauToTrinhInfo.TuTenFile(templatePath);

        var ngayHienTai = DateTime.Now.ToString("dd/MM/yyyy");
        if (string.IsNullOrWhiteSpace(ngayDuNo))
            ngayDuNo = ngayHienTai;
        else
            ngayDuNo = ngayDuNo.Trim();

        // Tên hiển thị thống nhất mọi mẫu: Ông/Bà + TitleCase + (ID: mã); kèm người liên quan nếu có
        var tenKH = FormatDanhSachKhachHang(customer);
        var chiNhanh = FormatChiNhanh(customer.ChiNhanh ?? "");

        // Trước: điền ngày dư nợ vào các chỗ "tạm tính đến ngày"
        FillNgayDuNo(body, ngayDuNo);

        // Bước riêng của từng mẫu, chạy trước phần thay chữ chung
        switch (mau)
        {
            case MauToTrinhId.Mau01:
                FillNgayBanHanh(body, ngayHienTai);
                break;
            case MauToTrinhId.Mau02:
                // nhiều chỗ dd/mm/yyyy là ngày HĐ/biên bản do CV nhập → chỉ điền ngày ban hành + ngày dư nợ
                FillCanCu02(body, customer, chiNhanh, tenKH, ngayDuNo, ngayHienTai);
                break;
            case MauToTrinhId.Mau05:
                FillKhachHang05(body, customer, tenKH, chiNhanh);
                break;
        }

        var replacements = new Dictionary<string, string>
        {
            { "[Tên bộ phận]", customer.TenBoPhan ?? "" },
            { "[Tên Đơn vị]", customer.TenBoPhan ?? "" },
            { "[Thông tin theo HĐTD]", tenKH },
            { "[Thông tin theo HDTD]", tenKH },
            { "[Thông tin theo HĐTD/HĐTC]", tenKH },
            { "[Tên Chi nhánh]", chiNhanh },
            { "[Tên chi nhánh]", chiNhanh },
            { "[Tên đơn vị]", customer.TenBoPhan ?? "" },
            { "[Đơn vị trình]", customer.TenBoPhan ?? "" },
            { "[ĐV trình]", customer.TenBoPhan ?? "" },
            { "[Thông tin KH theo HĐTD]", tenKH },
            { "[Tên khách hàng]", tenKH },
            { "[Mã KH]", customer.MaKH ?? "" },
            { "[số HĐTC]", ExtractContractNumber(customer.CanCuHDTC) },
            { "[ngày HĐTC]", ExtractContractDate(customer.CanCuHDTC) },
        };
        // Ngày tờ trình (các chỗ dd/mm/yyyy còn lại)
        if (mau is not (MauToTrinhId.Mau01 or MauToTrinhId.Mau02))
            replacements["dd/mm/yyyy"] = ngayHienTai;

        ReplaceInParagraphs(body, replacements);
        InsertMultipleHDTD(body, customer);
        FillCustomerTable(body, customer, mau);

        FillMultipleLoanTables(body, customer);
        FillTSBDTable(body, customer, ngayDuNo, mau);

        // Bước riêng của từng mẫu, chạy sau các bảng chung
        switch (mau)
        {
            case MauToTrinhId.Mau05:
                HoanThienMau05(body, customer);
                break;
            case MauToTrinhId.Mau02:
                HoanThienMau02(body, customer);
                break;
            case MauToTrinhId.Mau01:
                FillToTrinh01(body, customer, tenKH, chiNhanh, ngayDuNo);
                break;
        }

        // Bảng đề xuất của mẫu miễn giảm lãi (06/07) — chỉ điền khi mẫu có các bảng này
        FillDeXuatHeThongTable(body, customer);
        FillDeXuatDoanhNghiepTable(body, customer);
        ClearTablePlaceholders(body);

        doc.MainDocumentPart?.Document.Save();
    }

    /// <summary>
    /// Điền ngày vào "Thông tin Dư nợ (tạm tính đến ngày ...)" và các câu "tạm tính đến ngày".
    /// </summary>
    private void FillNgayDuNo(Body body, string ngayDuNo)
    {
        foreach (var para in body.Descendants<Paragraph>())
        {
            var fullText = string.Concat(para.Descendants<Text>().Select(t => t.Text));
            if (string.IsNullOrEmpty(fullText)) continue;
            if (!fullText.Contains("tạm tính đến ngày", StringComparison.OrdinalIgnoreCase))
                continue;

            var newText = fullText
                .Replace("dd/mm/yyyy", ngayDuNo, StringComparison.OrdinalIgnoreCase)
                .Replace("dd/MM/yyyy", ngayDuNo);

            // Mẫu TSBĐ / chỗ chấm: ……/……./……
            newText = Regex.Replace(
                newText,
                @"…+\s*/\s*…+\s*\.?/\s*…+",
                ngayDuNo);

            if (newText == fullText) continue;

            var texts = para.Descendants<Text>().ToList();
            if (texts.Count == 0) continue;
            texts[0].Text = newText;
            for (int i = 1; i < texts.Count; i++)
                texts[i].Text = "";
        }
    }

    private void FillCustomerTable(Body body, CustomerData customer, MauToTrinhId mau = MauToTrinhId.Khac)
    {
        // Mẫu 05/06/07: cột Tên KH / Vợ chồng / ĐDPL giữ format cũ (không ông/bà, không (ID:))
        bool bangCu050607 = mau is MauToTrinhId.Mau05 or MauToTrinhId.Mau06 or MauToTrinhId.Mau07;

        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var label = GetCellText(cells[0]).ToLower().Trim();
                var valueCell = cells[1];

                if (label.Contains("tên khách hàng") || label is "tên kh" or "tên kh:")
                {
                    if (bangCu050607)
                        SetCellText(valueCell, FormatTenKhachHangBangCu(customer));
                    else
                        SetCellText(valueCell, FormatDanhSachKhachHang(customer));
                }
                else if (label.Contains("cccd") || label.Contains("mst") || label.Contains("msdn"))
                    SetCellText(valueCell, customer.CCCD_MST ?? "");
                // "Vợ/chồng - Năm sinh – Mã khách hàng" cũng chứa "mã khách hàng" → xét trước
                else if (label.Contains("vợ") || label.Contains("chồng") || label.Contains("đdpl") || label.Contains("đại diện") || label.Contains("đồng trả nợ"))
                {
                    if (bangCu050607)
                        SetCellText(valueCell, FormatVoChongDdplCu(customer));
                    else
                    {
                        var vc = FormatTenKemId(customer.VoChong_Ten, customer.VoChong_MaKH, customer.VoChong_GioiTinh, doanhNghiep: false);
                        SetCellText(valueCell, string.IsNullOrWhiteSpace(vc) ? (customer.VoChong_DDPL ?? "") : vc);
                    }
                }
                else if (label.Contains("mã khách hàng"))
                    SetCellText(valueCell, customer.MaKH ?? "");
                else if (label.Contains("năm thành lập") || (label.Contains("năm sinh") && !label.Contains("đdpl") && !label.Contains("vợ") && !label.Contains("chồng")))
                    SetCellText(valueCell, customer.NamSinh_ThanhLap ?? "");
                else if (label.Contains("ngành nghề"))
                    SetCellText(valueCell, customer.NganhNghe ?? "");
                else if (label.Contains("địa chỉ"))
                    SetCellText(valueCell, customer.DiaChi ?? "");
            }
        }
    }

    private void FillMultipleLoanTables(Body body, CustomerData customer)
    {
        if (customer.Loans == null || customer.Loans.Count == 0) return;

        var loans = customer.Loans.Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD").ToList();
        if (loans.Count == 0) return;

        foreach (var table in body.Descendants<Table>())
        {
            var rows = table.Elements<TableRow>().ToList();
            if (rows.Count < 2) continue;

            int hdtdRowIndex = -1;
            for (int i = 0; i < rows.Count; i++)
            {
                var cells = rows[i].Elements<TableCell>().ToList();
                if (cells.Count > 0 && GetCellText(cells[0]).ToLower().Contains("hđtd số"))
                {
                    hdtdRowIndex = i;
                    break;
                }
            }

            if (hdtdRowIndex < 0) continue;

            var hdtdCells = rows[hdtdRowIndex].Elements<TableCell>().ToList();
            int totalCols = hdtdCells.Count;
            int usedCols = loans.Count;
            int spanCount = totalCols - usedCols;

            // Merge cột thừa bằng GridSpan
            if (spanCount > 1)
            {
                for (int rowIdx = hdtdRowIndex; rowIdx < rows.Count; rowIdx++)
                {
                    var cells = rows[rowIdx].Elements<TableCell>().ToList();
                    if (cells.Count == 0) continue;

                    // Phần thẻ có số cột riêng (theo số thẻ) — FillTheTinDung tự xử lý
                    var rowLabel = GetRowLabel(rows[rowIdx], cells);
                    if (IsTheTinDungSectionLabel(rowLabel) || NormalizeLabel(rowLabel).Contains("tổng nghĩa vụ"))
                        break;
                    if (cells.Count < 2) continue;

                    var label = GetCellText(cells[0]).ToLower();
                    if (label.Contains("thông tin khoản vay")) continue;

                    MergeExtraCells(cells, usedCols);
                }
            }

            // Điền dữ liệu — không có giá trị thì xóa "..." / placeholder, để trống
            for (int rowIdx = hdtdRowIndex; rowIdx < rows.Count; rowIdx++)
            {
                var cells = rows[rowIdx].Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var label = GetCellText(cells[0]).ToLower().Trim();
                if (label.Contains("thông tin thẻ") || label.Contains("tổng nghĩa vụ")) break;

                for (int col = 1; col < cells.Count; col++)
                {
                    if (col - 1 < loans.Count)
                    {
                        var value = GetLoanFieldValue(label, loans[col - 1]);
                        if (!string.IsNullOrEmpty(value))
                            SetCellText(cells[col], value);
                        else if (IsPlaceholderText(GetCellText(cells[col])))
                            SetCellText(cells[col], "");
                    }
                    else if (IsPlaceholderText(GetCellText(cells[col])))
                    {
                        SetCellText(cells[col], "");
                    }
                }
            }

            // Sau FillTheTinDung, thêm:
            var tongNghiaVu = loans.Sum(l => l.NoGoc + l.LaiTrongHan + l.LaiQuaHan) + customer.TheTinDung_Tong;
            foreach (var row in rows)
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count > 1)
                {
                    var label = GetCellText(cells[0]).ToLower().Replace(" ", "");
                    if (label.Contains("tổngnghĩavụnợ"))
                    {
                        SetCellText(cells[1], FormatMoneyWithWords(tongNghiaVu));
                        break;
                    }
                }
            }

            FillTheTinDung(table, customer);
            break;
        }
    }

    private static List<LoanData> GetFillLoans(CustomerData customer) =>
        customer.Loans?
            .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
            .ToList() ?? new List<LoanData>();

    /// <summary>Ngày ban hành (bảng đầu trang).</summary>
    private void FillNgayBanHanh(Body body, string ngayHienTai)
    {
        foreach (var row in body.Descendants<TableRow>())
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count < 2 || !NormalizeLabel(GetCellText(cells[0])).Contains("ngày ban hành")) continue;
            foreach (var p in cells[1].Descendants<Paragraph>())
                ReplaceKeepRuns(p, "dd/mm/yyyy", ngayHienTai);
            break;
        }
    }

    private string GetLoanFieldValue(string label, LoanData loan)
    {
        var labelNorm = NormalizeLabel(label).Replace(" ", "");

        if (labelNorm.Contains("hđtdsố") || labelNorm.Contains("hdtdsố")) return loan.SoHDTD ?? "";
        if (labelNorm.Contains("kýngày")) return loan.NgayKy ?? "";
        if (labelNorm.Contains("sốtiềngiảingân")) return FormatMoney(loan.SoTienGiaiNgan);
        if (labelNorm.Contains("lãisuất")) return loan.LaiSuat ?? "";
        if (labelNorm.Contains("thờihạn")) return loan.ThoiHan ?? "";
        if (labelNorm.Contains("mụcđích")) return loan.MucDich ?? "";
        if (labelNorm.Contains("ngàyquáhạn")) return loan.NgayQuaHan ?? "";
        if (labelNorm.Contains("nhómnợ")) return loan.NhomNo ?? "";
        if (labelNorm.Contains("tìnhtrạng")) return loan.TinhTrangNo ?? "";
        if (labelNorm.Contains("dựphòng") || labelNorm.Contains("dprr"))
            return FormatMoney(loan.DPRR_DaTrich, zeroAsZero: true);
        if (labelNorm.Contains("nợgốc") && !labelNorm.Contains("thẻ")) return FormatMoney(loan.NoGoc);
        if (labelNorm.Contains("lãitronghạn")) return FormatMoney(loan.LaiTrongHan);
        if (labelNorm.Contains("lãiquáhạn")) return FormatMoney(loan.LaiQuaHan);
        if (labelNorm.Contains("tổngdưnợkhoảnvay")) return FormatMoney(loan.NoGoc + loan.LaiTrongHan + loan.LaiQuaHan);
        return "";
    }

    /// <summary>
    /// Excel thường chỉ có tổng thẻ; tạo 1 dòng giả để điền section khi có dư nợ thẻ.
    /// </summary>
    private static void EnsureTheTinDungList(CustomerData customer)
    {
        if (customer.TheTinDungs == null)
            customer.TheTinDungs = new List<TheTinDungData>();

        if (customer.TheTinDungs.Count > 0) return;
        if (customer.TheTinDung_Tong <= 0 && customer.TheTinDung_NoGoc <= 0) return;

        var noGoc = customer.TheTinDung_NoGoc > 0 ? customer.TheTinDung_NoGoc : customer.TheTinDung_Tong;
        var laiPhi = customer.TheTinDung_LaiPhi;
        if (laiPhi == 0 && customer.TheTinDung_Tong > noGoc)
            laiPhi = customer.TheTinDung_Tong - noGoc;

        customer.TheTinDungs.Add(new TheTinDungData
        {
            SoHopDong = "TTD",
            NoGoc = noGoc,
            LaiPhi = laiPhi,
            Tong = customer.TheTinDung_Tong > 0 ? customer.TheTinDung_Tong : noGoc + laiPhi
        });
    }

    private static bool HasTheTinDung(CustomerData customer)
    {
        if (customer.TheTinDung_Tong > 0 || customer.TheTinDung_NoGoc > 0)
            return true;
        return customer.TheTinDungs != null &&
               customer.TheTinDungs.Any(t => t.Tong > 0 || t.NoGoc > 0 ||
                   (!string.IsNullOrWhiteSpace(t.SoHopDong) && t.SoHopDong != "TTD"));
    }

    private static bool IsTheTinDungSectionLabel(string label)
    {
        var n = NormalizeLabel(label);
        return n.Contains("thông tin thẻ tín dụng") ||
               n.Contains("số hợp đồng thẻ") ||
               n.Contains("thông tin dư nợ thẻ") ||
               n.Contains("tổng dư nợ thẻ");
    }

    /// <summary>
    /// Giữ <paramref name="usedCols"/> cột giá trị; cột cuối được gộp (GridSpan) phần còn lại của dòng.
    /// </summary>
    private static void MergeExtraCells(List<TableCell> cells, int usedCols)
    {
        int spanCount = cells.Count - usedCols;
        if (usedCols < 1 || spanCount <= 1) return;

        var targetCell = cells[usedCols];
        var tcPr = targetCell.GetFirstChild<TableCellProperties>();
        if (tcPr == null)
        {
            tcPr = new TableCellProperties();
            targetCell.PrependChild(tcPr);
        }

        var gridSpan = tcPr.GetFirstChild<GridSpan>();
        if (gridSpan == null)
        {
            gridSpan = new GridSpan();
            tcPr.AppendChild(gridSpan);
        }
        gridSpan.Val = spanCount;

        for (int i = cells.Count - 1; i > usedCols; i--)
            cells[i].Remove();
    }

    private void FillTheTinDung(Table table, CustomerData customer)
    {
        var rows = table.Elements<TableRow>().ToList();
        var rowsToRemove = new List<TableRow>();
        bool inTheSection = false;

        // Không có thẻ → xóa cả block THÔNG TIN THẺ TÍN DỤNG
        if (!HasTheTinDung(customer))
        {
            foreach (var row in rows)
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count == 0) continue;

                // Header "THÔNG TIN THẺ TÍN DỤNG" thường merge span=4 → chỉ còn 1 cell
                var label = GetRowLabel(row, cells);

                if (NormalizeLabel(label).Contains("tổng nghĩa vụ"))
                {
                    if (inTheSection) break;
                    continue;
                }

                if (IsTheTinDungSectionLabel(label) || inTheSection)
                {
                    inTheSection = true;
                    rowsToRemove.Add(row);
                }
            }

            foreach (var row in rowsToRemove)
                row.Remove();
            return;
        }

        EnsureTheTinDungList(customer);

        // Có thẻ thì điền dữ liệu
        inTheSection = false;
        foreach (var row in rows)
        {
            var cells = row.Elements<TableCell>().ToList();
            if (cells.Count == 0) continue;

            // Không bỏ qua rows cells.Count < 2 trước khi nhận diện header merge
            var label = NormalizeLabel(GetRowLabel(row, cells));

            if (label.Contains("thông tin thẻ tín dụng") && !label.Contains("dư nợ"))
            {
                inTheSection = true;
                continue;
            }

            if (!inTheSection) continue;
            if (label.Contains("tổng nghĩa vụ")) break;
            if (cells.Count < 2) continue;

            MergeExtraCells(cells, customer.TheTinDungs.Count);
            cells = row.Elements<TableCell>().ToList();

            if (label.Contains("số hợp đồng thẻ"))
            {
                for (int col = 1; col < cells.Count; col++)
                {
                    if (col - 1 < customer.TheTinDungs.Count)
                        SetCellText(cells[col], customer.TheTinDungs[col - 1].SoHopDong ?? "");
                    else
                        SetCellText(cells[col], "");
                }
            }
            else if (label.Contains("thông tin dư nợ thẻ"))
            {
                for (int col = 1; col < cells.Count; col++)
                {
                    if (col - 1 < customer.TheTinDungs.Count)
                    {
                        var the = customer.TheTinDungs[col - 1];
                        SetCellText(cells[col], $"- Nợ gốc: {the.NoGoc:N0} đồng\n- Nợ lãi, phí thuế: {the.LaiPhi:N0} đồng");
                    }
                    else
                        SetCellText(cells[col], "");
                }
            }
            else if (label.Contains("tổng dư nợ thẻ"))
            {
                for (int col = 1; col < cells.Count; col++)
                {
                    if (col - 1 < customer.TheTinDungs.Count)
                        SetCellText(cells[col], $"{customer.TheTinDungs[col - 1].Tong:N0} đồng");
                    else
                        SetCellText(cells[col], "");
                }
            }
        }
    }

    /// <summary>
    /// Lấy nhãn dòng: ưu tiên cell đầu; nếu merge/header rỗng thì lấy toàn bộ text của row.
    /// </summary>
    private string GetRowLabel(TableRow row, List<TableCell> cells)
    {
        if (cells.Count > 0)
        {
            var first = GetCellText(cells[0]);
            if (!string.IsNullOrWhiteSpace(first))
                return first;
        }

        return string.Concat(row.Descendants<Text>().Select(t => t.Text)).Trim();
    }

    private void InsertMultipleHDTD(Body body, CustomerData customer)
    {
        if (customer.Loans == null || customer.Loans.Count == 0) return;

        // Lọc bỏ khoản TTD
        var loans = customer.Loans.Where(l => l.SoHDTD != "TTD").ToList();
        if (loans.Count == 0) return;

        foreach (var para in body.Descendants<Paragraph>().ToList())
        {
            var fullText = string.Join("", para.Descendants<Text>().Select(t => t.Text));

            if (fullText.Contains("[số HĐTD]") || fullText.Contains("[ngày HĐTD]"))
            {
                var parent = para.Parent;
                if (parent == null) continue;

                var firstLoan = loans[0];
                var newText = fullText
                    .Replace("[số HĐTD]", firstLoan.SoHDTD ?? "")
                    .Replace("[ngày HĐTD]", firstLoan.NgayKy ?? "");

                var texts = para.Descendants<Text>().ToList();
                if (texts.Count > 0)
                {
                    texts[0].Text = newText;
                    for (int i = 1; i < texts.Count; i++)
                        texts[i].Text = "";
                }

                var lastPara = para;
                for (int i = 1; i < loans.Count; i++)
                {
                    var loan = loans[i];
                    var clonedPara = (Paragraph)para.CloneNode(true);

                    var clonedTexts = clonedPara.Descendants<Text>().ToList();
                    if (clonedTexts.Count > 0)
                    {
                        var cloneText = $"Căn cứ HĐTD số: {loan.SoHDTD} ngày {loan.NgayKy} và các Văn bản sửa đổi bổ sung (nếu có);";
                        clonedTexts[0].Text = cloneText;
                        for (int j = 1; j < clonedTexts.Count; j++)
                            clonedTexts[j].Text = "";
                    }

                    parent.InsertAfter(clonedPara, lastPara);
                    lastPara = clonedPara;
                }
                break;
            }
        }
    }

    private void FillTSBDTable(Body body, CustomerData customer, string ngayDuNo, MauToTrinhId mau = MauToTrinhId.Khac)
    {
        if (customer.TSBDs == null || customer.TSBDs.Count == 0) return;

        // Tính Nghĩa vụ theo MaCoreT24 → HDVAY → dư nợ LD (giống MainForm)
        TinhNghiaVuTSBD(customer);
        // Mẫu 07: cột "Định giá gần nhất (Ngày)" để trống — CV tự điền
        bool boDinhGiaGanNhat = mau == MauToTrinhId.Mau07;

        Table? tsbdTable = null;
        TableRow? templateRow = null;
        TableRow? totalRow = null;
        var rowsToRemove = new List<TableRow>();

        foreach (var table in body.Descendants<Table>())
        {
            foreach (var row in table.Elements<TableRow>())
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 2) continue;

                var firstCell = GetCellText(cells[0]).Trim().ToLower();
                var secondCell = cells.Count > 1 ? GetCellText(cells[1]).ToLower() : "";

                if (secondCell.Contains("thông tin tsbđ"))
                {
                    tsbdTable = table;
                    // Cùng ngày với "Thông tin Dư nợ (tạm tính đến ngày ...)"
                    foreach (var cell in cells)
                    {
                        var cellText = GetCellText(cell);
                        if (cellText.Contains("Nghĩa vụ tính đến ngày", StringComparison.OrdinalIgnoreCase))
                        {
                            SetCellText(cell, $"Nghĩa vụ tính đến ngày {ngayDuNo}");
                            break;
                        }
                    }
                    continue;
                }

                if (tsbdTable != null && (firstCell.StartsWith("ts") || int.TryParse(firstCell, out _)))
                {
                    if (templateRow == null)
                        templateRow = row;
                    else
                        rowsToRemove.Add(row); // Đánh dấu xóa dòng template thừa
                }

                if (firstCell.Contains("tổng cộng"))
                {
                    totalRow = row;
                    break;
                }
            }
            if (templateRow != null) break;
        }

        if (tsbdTable == null || templateRow == null) return;

        // Xóa các dòng template thừa (TS2, TS3...)
        foreach (var row in rowsToRemove)
            row.Remove();

        // Điền dữ liệu
        var insertAfter = templateRow;
        for (int i = 0; i < customer.TSBDs.Count; i++)
        {
            var tsbd = customer.TSBDs[i];
            TableRow rowToFill;

            if (i == 0)
                rowToFill = templateRow;
            else
            {
                rowToFill = (TableRow)templateRow.CloneNode(true);
                tsbdTable.InsertAfter(rowToFill, insertAfter);
                insertAfter = rowToFill;
            }

            var cells = rowToFill.Elements<TableCell>().ToList();
            if (cells.Count >= 2)
            {
                SetCellText(cells[0], $"TS{i + 1}");
                SetCellText(cells[1], tsbd.MoTa ?? "");
                if (cells.Count > 2) SetCellText(cells[2], FormatMoney(tsbd.DinhGiaChoVay));
                if (cells.Count > 3)
                    SetCellText(cells[3], boDinhGiaGanNhat ? "" : FormatMoney(tsbd.DinhGiaGanNhat));
                if (cells.Count > 4) SetCellText(cells[4], FormatMoney(tsbd.NghiaVu_NoGoc));
                if (cells.Count > 5) SetCellText(cells[5], FormatMoney(tsbd.NghiaVu_LaiTrongHan));
                if (cells.Count > 6) SetCellText(cells[6], FormatMoney(tsbd.NghiaVu_LaiQuaHan));
                if (cells.Count > 7) SetCellText(cells[7], FormatMoney(tsbd.NghiaVu_Tong));
            }
        }

        // Điền tổng cộng
        // Template merge STT + Thông tin TSBĐ (gridSpan=2) → số ô ít hơn dòng dữ liệu 1 cột
        if (totalRow != null)
        {
            var cells = totalRow.Elements<TableCell>().ToList();
            var firstSpan = cells[0].TableCellProperties?.GridSpan?.Val?.Value ?? 1;
            var offset = Math.Max(0, firstSpan - 1); // 8 cột data → 7 ô total khi span=2

            // Index theo dòng data: [2]=ĐG cho vay, [3]=ĐG gần nhất, [4]=Nợ gốc, [5]=Lãi TH, [6]=Lãi QH, [7]=Tổng
            void SetTotal(int dataColIndex, string value)
            {
                var idx = dataColIndex - offset;
                if (idx >= 0 && idx < cells.Count)
                    SetCellText(cells[idx], value);
            }

            SetTotal(2, FormatMoney(customer.TSBD_TongCong));
            if (boDinhGiaGanNhat)
                SetTotal(3, "");
            SetTotal(4, FormatMoney(customer.TSBDs.Sum(t => t.NghiaVu_NoGoc)));
            SetTotal(5, FormatMoney(customer.TSBDs.Sum(t => t.NghiaVu_LaiTrongHan)));
            SetTotal(6, FormatMoney(customer.TSBDs.Sum(t => t.NghiaVu_LaiQuaHan)));
            SetTotal(7, FormatMoney(customer.TSBDs.Sum(t => t.NghiaVu_Tong)));
        }
    }

    /// <summary>
    /// Tính Nghĩa vụ TSBĐ: MaCoreT24 → LD_ID (HDVAY) → dư nợ từ file Khoản nợ.
    /// </summary>
    private void TinhNghiaVuTSBD(CustomerData customer)
    {
        if (_excelService == null || string.IsNullOrEmpty(_khoanNoFile) ||
            _hdvayData == null || _hdvayData.Count == 0 ||
            customer.TSBDs == null)
            return;

        foreach (var tsbd in customer.TSBDs)
        {
            tsbd.NghiaVu_NoGoc = 0;
            tsbd.NghiaVu_LaiTrongHan = 0;
            tsbd.NghiaVu_LaiQuaHan = 0;
            tsbd.NghiaVu_Tong = 0;

            if (string.IsNullOrEmpty(tsbd.MaCoreT24)) continue;

            var ldIds = _hdvayData
                .Where(h => h.CollateralId == tsbd.MaCoreT24 && h.CustomerCde == customer.MaKH)
                .Select(h => h.LdId.Replace("PD", "").Replace("LD", ""))
                .Distinct()
                .ToList();

            if (ldIds.Count == 0) continue;

            var (noGoc, laiTH, laiQH) = _excelService.TinhDuNoTheoLD(_khoanNoFile, customer.MaKH, ldIds);
            tsbd.NghiaVu_NoGoc = noGoc;
            tsbd.NghiaVu_LaiTrongHan = laiTH;
            tsbd.NghiaVu_LaiQuaHan = laiQH;
            tsbd.NghiaVu_Tong = noGoc + laiTH + laiQH;
        }
    }

    private string FormatLaiPhatGoc(LoanData loan)
    {
        if (loan.LaiPhatGoc_Tong == 0) return "";
        return $"Tổng: {loan.LaiPhatGoc_Tong:N0} đồng - Phần 100%: {loan.LaiPhatGoc_100:N0} đồng - Phần 50%: {loan.LaiPhatGoc_50:N0} đồng";
    }

    private string FormatTheTinDung(LoanData loan)
    {
        if (loan.TheTinDung_Tong == 0) return "";
        return $"Tổng: {loan.TheTinDung_Tong:N0} đồng - Nợ gốc: {loan.TheTinDung_NoGoc:N0} đồng - Nợ lãi phí: {loan.TheTinDung_LaiPhi:N0} đồng";
    }

}
