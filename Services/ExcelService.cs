using ClosedXML.Excel;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh.Services;

public class ExcelService
{
    private readonly object _cacheLock = new();

    /// <summary>Các cột quan trọng không có trong file Khoản nợ ở lần đọc gần nhất.</summary>
    public List<string> LastMissingLoanColumns { get; private set; } = new();
    private readonly Dictionary<string, List<HDVayTSBD>> _hdvayCache = new();
    // Cache dư nợ theo LD: key = filePath + "\0" + maKH → (ldId → số liệu)
    private readonly Dictionary<string, Dictionary<string, (decimal NoGoc, decimal LaiTH, decimal LaiQH)>> _duNoLdCache = new();

    public List<CustomerData> ReadCustomers(string filePath, string? maKHFilter = null)
        => ReadCustomers(filePath, ToFilter(maKHFilter));

    public List<CustomerData> ReadCustomers(string filePath, HashSet<string>? maKHFilter)
    {
        if (maKHFilter != null && maKHFilter.Count == 0)
            return new List<CustomerData>();

        var customers = new Dictionary<string, CustomerData>(StringComparer.OrdinalIgnoreCase);
        var ldCaches = new Dictionary<string, Dictionary<string, (decimal NoGoc, decimal LaiTH, decimal LaiQH)>>(StringComparer.OrdinalIgnoreCase);

        if (maKHFilter != null)
        {
            lock (_cacheLock)
            {
                foreach (var id in maKHFilter)
                {
                    var map = new Dictionary<string, (decimal, decimal, decimal)>(StringComparer.OrdinalIgnoreCase);
                    ldCaches[id] = map;
                    _duNoLdCache[DuNoCacheKey(filePath, id)] = map;
                }
            }
        }

        using var workbook = OpenWorkbook(filePath, "File Excel đang được mở bởi chương trình khác.\nVui lòng đóng file Excel và thử lại.");
        var sheet = workbook.Worksheet(1);
        var columns = ReadColumns(sheet);

        int GetCol(string name) => columns.TryGetValue(name, out var c) ? c : -1;
        var colMaKH = GetCol("CUSTOMER_CDE");
        var colFullName = GetCol("FULL_NAME");
        var colLegalId = GetCol("LEGAL_ID");
        var colStreet = GetCol("STREET");
        var colBranch = GetCol("Branch Name");
        var colHub = GetCol("HUB_MAX");
        var colCbxln = GetCol("CBXLN");
        var colBirthday = GetCol("BIRTHDAY");
        var colCommitment = GetCol("COMMITMENT_ID");
        var colCard = GetCol("CARD_CDE");
        var colIn = GetCol("IN");
        var colPe = GetCol("PE");
        var colPs = GetCol("PS");
        var colDuThu = GetCol("Lãi dự thu");
        var colOsAmt = GetCol("OS_AMT_LCL");
        var colDbGrp = GetCol("DB_GRP_INT");
        var colLdId = GetCol("LD_ID");
        var colRate = GetCol("INTEREST_RATE");
        var colPurpose = GetCol("LOAN_PURPOSE_DESC_VN");
        var colValueDt = GetCol("VALUE_DT");
        var colMaturity = GetCol("MATURITY_DT");
        var colOrig = GetCol("ORIG_AMT_LCL_NONAGG");
        var colDpct = GetCol("DPCT");
        var colOverdue = GetCol("OVERDUE_DAYS");
        var colLaiThe = GetCol("LAI THE TD");
        if (colLaiThe < 0) colLaiThe = GetCol("LAI_THE_TD");
        var colProcessDt = GetCol("PROCESS_DT");
        var colOverdueDt = GetCol("OVERDUE_DT");
        var colMoiQuanHe = GetCol("MOI QUAN HE");
        var colTenLienQuan = GetCol("TEN NGUOI LIEN QUAN");
        var colBirthdayLienQuan = GetCol("BIRTHDAY LIEN QUAN");
        var colJointHolder = GetCol("LD_JOINT_HOLDER");

        LastMissingLoanColumns = new[] { "HUB_MAX", "CBXLN", "VALUE_DT", "MATURITY_DT", "COMMITMENT_ID", "CARD_CDE" }
            .Where(n => GetCol(n) < 0)
            .ToList();

        string CellStr(int row, int col) => col > 0 ? GetCellCode(sheet.Cell(row, col)) : "";
        decimal CellDec(int row, int col) => col > 0 ? GetDecimal(sheet.Cell(row, col)) : 0;
        DateTime? CellDate(int row, int col) => col > 0 ? GetCellDate(sheet.Cell(row, col)) : null;

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;

        for (int row = 2; row <= lastRow; row++)
        {
            var maKH = CellStr(row, colMaKH);
            if (string.IsNullOrEmpty(maKH)) continue;
            if (maKHFilter != null && !maKHFilter.Contains(maKH))
                continue;

            if (!customers.TryGetValue(maKH, out var customer))
            {
                customer = new CustomerData
                {
                    MaKH = maKH,
                    TenKH = CellStr(row, colFullName),
                    CCCD_MST = CellStr(row, colLegalId),
                    DiaChi = CellStr(row, colStreet),
                    ChiNhanh = CellStr(row, colBranch),
                    TenBoPhan = CellStr(row, colHub),
                    CBXLN = CellStr(row, colCbxln),
                    LoaiKH = "CaNhan",
                    Loans = new List<LoanData>(),
                    TSBDs = new List<TSBDData>(),
                    DeXuats = new List<DeXuatData>(),
                    TheTinDungs = new List<TheTinDungData>()
                };

                if (CellDate(row, colBirthday) is DateTime bd)
                    customer.NamSinh_ThanhLap = bd.Year.ToString();

                customers[maKH] = customer;
            }

            var commitmentId = CellStr(row, colCommitment);
            var cardCde = CellStr(row, colCard);
            // Dòng trống (vd dòng thẻ) không được xóa giá trị đã đọc ở dòng trước
            var hub = CellStr(row, colHub);
            if (!string.IsNullOrEmpty(hub)) customer.TenBoPhan = hub;
            var cbxln = CellStr(row, colCbxln);
            if (!string.IsNullOrEmpty(cbxln)) customer.CBXLN = cbxln;
            if (string.IsNullOrEmpty(customer.NgayDuNo) && CellDate(row, colProcessDt) is DateTime processDt)
                customer.NgayDuNo = processDt.ToString("dd/MM/yyyy");
            if (string.IsNullOrEmpty(customer.VoChong_Ten) && colMoiQuanHe > 0)
            {
                var moiQuanHe = RemoveDiacritics(CellStr(row, colMoiQuanHe)).ToUpperInvariant();
                var tenVC = CellStr(row, colTenLienQuan);
                if (moiQuanHe.Contains("VO CHONG") && !string.IsNullOrEmpty(tenVC))
                {
                    customer.VoChong_Ten = tenVC;
                    var namSinhVC = CellDate(row, colBirthdayLienQuan) is DateTime bdVC ? bdVC.Year.ToString() : "";
                    var maVC = CellStr(row, colJointHolder);
                    var parts = new List<string> { tenVC };
                    if (namSinhVC.Length > 0) parts.Add(namSinhVC);
                    if (maVC.Length > 0) parts.Add($"Mã khách hàng: {maVC}");
                    customer.VoChong_DDPL = string.Join(" – ", parts);
                }
            }

            var inVal = CellDec(row, colIn);
            var pe = CellDec(row, colPe);
            var ps = CellDec(row, colPs);
            var laiDuThu = CellDec(row, colDuThu);
            var osAmt = CellDec(row, colOsAmt);
            var laiTH = inVal + (pe * 2 / 3) + laiDuThu;
            var laiQH = (pe / 3) + ps;

            // Thẻ tín dụng: CARD_CDE có giá trị (thường là số trong Excel)
            var isCard = !string.IsNullOrEmpty(cardCde) && cardCde != "0" && cardCde != "-1"
                         && string.IsNullOrEmpty(commitmentId);
            if (isCard)
            {
                // Lãi phí thẻ lấy từ cột LAI THE TD; file cũ không có cột / ô trống thì tính từ IN, PE, PS
                var laiPhi = laiTH + laiQH;
                if (colLaiThe > 0 && !sheet.Cell(row, colLaiThe).IsEmpty())
                    laiPhi = CellDec(row, colLaiThe);
                customer.TheTinDung_Tong += osAmt + laiPhi;
                customer.TheTinDung_NoGoc += osAmt;
                customer.TheTinDung_LaiPhi += laiPhi;

                var existingCard = customer.TheTinDungs.FirstOrDefault(t => t.SoHopDong == cardCde);
                if (existingCard == null)
                {
                    customer.TheTinDungs.Add(new TheTinDungData
                    {
                        SoHopDong = cardCde,
                        MaKHChuThe = maKH,
                        NoGoc = osAmt,
                        LaiPhi = laiPhi,
                        Tong = osAmt + laiPhi
                    });
                }
                else
                {
                    existingCard.NoGoc += osAmt;
                    existingCard.LaiPhi += laiPhi;
                    existingCard.Tong = existingCard.NoGoc + existingCard.LaiPhi;
                }
                continue;
            }

            customer.NoGoc_Tong += osAmt;
            customer.LaiTrongHan_Tong += laiTH;
            customer.LaiQuaHan_Tong += laiQH;

            if (string.IsNullOrEmpty(customer.NhomNo))
                customer.NhomNo = CellStr(row, colDbGrp);

            // Cache dư nợ theo LD (dùng cho Nghĩa vụ TSBĐ, tránh đọc lại file)
            if (maKHFilter != null && ldCaches.TryGetValue(maKH, out var ldCache))
            {
                var ldId = CellStr(row, colLdId).Replace("PD", "").Replace("LD", "");
                if (!string.IsNullOrEmpty(ldId))
                {
                    if (ldCache.TryGetValue(ldId, out var cur))
                        ldCache[ldId] = (cur.NoGoc + osAmt, cur.LaiTH + laiTH, cur.LaiQH + laiQH);
                    else
                        ldCache[ldId] = (osAmt, laiTH, laiQH);
                }
            }

            if (customer.LoanTheoMaKH == null)
            {
                customer.LoanTheoMaKH = NewLoan(row, "");
                customer.LoanTheoMaKH.TheoMaKH = true;
            }
            else
                AddToLoan(customer.LoanTheoMaKH, row);

            if (string.IsNullOrEmpty(commitmentId)) continue;

            var existingLoan = customer.Loans.FirstOrDefault(l => l.SoHDTD == commitmentId);
            if (existingLoan == null)
                customer.Loans.Add(NewLoan(row, commitmentId));
            else
                AddToLoan(existingLoan, row);

            LoanData NewLoan(int r, string soHDTD)
            {
                var loan = new LoanData
                {
                    SoHDTD = soHDTD,
                    LdId = CellStr(r, colLdId),
                    LaiSuat = CellStr(r, colRate) + "%/năm",
                    NhomNo = CellStr(r, colDbGrp),
                    MucDich = CellStr(r, colPurpose)
                };

                var valueDt = CellDate(r, colValueDt);
                if (valueDt is DateTime vd)
                    loan.NgayKy = vd.ToString("dd/MM/yyyy");

                if (CellDate(r, colMaturity) is DateTime md && valueDt is DateTime vd2)
                {
                    var months = ((md.Year - vd2.Year) * 12) + md.Month - vd2.Month;
                    loan.ThoiHan = months + " tháng";
                }

                loan.SoTienGiaiNgan = CellDec(r, colOrig);
                loan.NoGoc = osAmt;
                loan.DPRR_DaTrich = CellDec(r, colDpct);
                loan.LaiTrongHan = laiTH;
                loan.LaiQuaHan = laiQH;
                loan.LaiIN = inVal;
                loan.LaiPE = pe;
                loan.LaiPS = ps;
                loan.LaiDuThu = laiDuThu;
                if (CellDate(r, colOverdueDt) is DateTime od)
                    loan.NgayQuaHan = od.ToString("dd/MM/yyyy");

                var overdueDays = CellStr(r, colOverdue);
                if (!string.IsNullOrEmpty(overdueDays))
                    loan.TinhTrangNo = $"Quá hạn: {overdueDays} ngày";
                return loan;
            }

            void AddToLoan(LoanData loan, int r)
            {
                loan.NoGoc += osAmt;
                loan.LaiTrongHan += laiTH;
                loan.LaiQuaHan += laiQH;
                loan.LaiIN += inVal;
                loan.LaiPE += pe;
                loan.LaiPS += ps;
                loan.LaiDuThu += laiDuThu;
                loan.SoTienGiaiNgan += CellDec(r, colOrig);
                // Nhiều LD cùng HĐTD: lấy ngày quá hạn sớm nhất
                if (CellDate(r, colOverdueDt) is DateTime od &&
                    (!DateTime.TryParseExact(loan.NgayQuaHan, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out var cur) || od < cur))
                    loan.NgayQuaHan = od.ToString("dd/MM/yyyy");
                loan.DPRR_DaTrich += CellDec(r, colDpct);
            }
        }

        foreach (var customer in customers.Values)
        {
            // Không dòng nào có COMMITMENT_ID: dùng khoản gộp theo mã KH để tạo/kiểm tra tờ trình
            if (customer.Loans.Count == 0 && customer.LoanTheoMaKH != null)
                customer.Loans.Add(customer.LoanTheoMaKH);

            customer.TongDuNo = customer.Loans.Sum(l => l.NoGoc + l.LaiTrongHan + l.LaiQuaHan) + customer.TheTinDung_Tong;
            customer.CanCuHDTD = string.Join("; ", customer.Loans
                .Where(l => !string.IsNullOrEmpty(l.SoHDTD))
                .Select(l => $"{l.SoHDTD} ngày {l.NgayKy}"));
        }

        return customers.Values.ToList();
    }

    private const string TsbdKeyColumn = "Mã KH Vay";

    /// <summary>Các cột file TSBĐ chương trình dùng (ngoài cột khóa Mã KH Vay).</summary>
    public static readonly string[] TsbdColumns =
    {
        "Tên Tài Sản", "SECURITY_NO", "Ngày Tạo TS (ngày thế chấp)", "Ngày Tạo TS (ngày thế cháp)", "Thông Tin Chủ Tài Sản",
        "Giá trị quy đổi VNĐ", "Giá trị TS được phê duyệt", "Tỷ lệ đảm bảo (%)",
        "Địa chỉ bất động sản", "Mã Core trên T24"
    };

    /// <summary>Ngày tạo TS: ô ngày Excel (số sê-ri) hoặc chuỗi ngày.</summary>
    private static string ParseNgayTaoTS(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return "";
        if (double.TryParse(raw, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var serial)
            && serial > 367 && serial < 2958466)
            return DateTime.FromOADate(serial).ToString("dd/MM/yyyy");
        return DateTime.TryParse(raw, out var dt) ? dt.ToString("dd/MM/yyyy") : "";
    }

    public void ReadTSBD(string filePath, List<CustomerData> customers, string? maKHFilter = null)
        => ReadTSBD(filePath, customers, ToFilter(maKHFilter));

    public void ReadTSBD(string filePath, List<CustomerData> customers, HashSet<string>? maKHFilter)
    {
        if (customers == null || customers.Count == 0) return;
        if (maKHFilter != null && maKHFilter.Count == 0) return;

        var customerMap = customers.ToDictionary(c => c.MaKH, StringComparer.OrdinalIgnoreCase);
        HashSet<string>? filterSet = maKHFilter;
        var keys = new HashSet<string>(filterSet ?? (IEnumerable<string>)customerMap.Keys, StringComparer.OrdinalIgnoreCase);
        keys.IntersectWith(customerMap.Keys);

        // File TSBĐ rất lớn (nhiều sheet) → đọc theo luồng, chỉ lấy dòng của mã KH cần
        List<Dictionary<string, string>> rows;
        try
        {
            rows = XlsxStreamReader.ReadRows(filePath, TsbdKeyColumn, TsbdColumns, keys);
        }
        catch (IOException)
        {
            throw new IOException("File Excel TSBĐ đang được mở.\nVui lòng đóng file và thử lại.");
        }

        string CellStr(Dictionary<string, string> r, string col) => r.TryGetValue(col, out var v) ? v.Trim() : "";
        decimal CellDec(Dictionary<string, string> r, string col)
        {
            var s = CellStr(r, col);
            if (s.Length == 0) return 0;
            if (decimal.TryParse(s, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var d))
                return d;
            return decimal.TryParse(s.Replace(",", ""), System.Globalization.NumberStyles.Any,
                System.Globalization.CultureInfo.InvariantCulture, out d) ? d : 0;
        }

        var hdtcList = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        foreach (var row in rows)
        {
            const string colMaKH = TsbdKeyColumn;
            const string colTenTS = "Tên Tài Sản", colSoHDTC = "SECURITY_NO", colNgayTao = "Ngày Tạo TS (ngày thế chấp)",
                colChuTS = "Thông Tin Chủ Tài Sản", colDinhGiaCV = "Giá trị quy đổi VNĐ", colDinhGiaGN = "Giá trị TS được phê duyệt",
                colTyLe = "Tỷ lệ đảm bảo (%)", colDiaChi = "Địa chỉ bất động sản", colMaCore = "Mã Core trên T24";

            var maKHRaw = CellStr(row, colMaKH);
            if (string.IsNullOrEmpty(maKHRaw)) continue;

            var maKHList = maKHRaw.Split(new[] { ';', ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(m => m.Trim())
                .Where(m => !string.IsNullOrEmpty(m))
                .Where(m => filterSet == null || filterSet.Contains(m))
                .Where(m => customerMap.ContainsKey(m))
                .ToList();

            if (maKHList.Count == 0) continue;

            var tenTS = CellStr(row, colTenTS);
            var soHDTC = CellStr(row, colSoHDTC);
            var ngayTaoTS = CellStr(row, colNgayTao);
            if (ngayTaoTS.Length == 0) ngayTaoTS = CellStr(row, "Ngày Tạo TS (ngày thế cháp)");
            var chuTS = CellStr(row, colChuTS);
            var dinhGiaChoVay = CellDec(row, colDinhGiaCV);
            var dinhGiaGanNhat = CellDec(row, colDinhGiaGN);
            var phamViBaoDam = CellStr(row, colTyLe);
            if (double.TryParse(phamViBaoDam, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var tyLe))
                phamViBaoDam = Math.Round(tyLe, 2).ToString(System.Globalization.CultureInfo.InvariantCulture);
            var diaChiBDS = CellStr(row, colDiaChi);
            var maCore = CellStr(row, colMaCore);

            foreach (var maKH in maKHList)
            {
                var customer = customerMap[maKH];
                // Ưu tiên tên có dấu tiếng Việt trong "Thông Tin Chủ Tài Sản" khớp đúng mã KH (cột có thể nhiều NAME(ID))
                var tenChuTheoId = ExtractTenChuTSTheoMaKH(chuTS, maKH);
                if (CoChuTiengViet(tenChuTheoId))
                    customer.TenKH = tenChuTheoId;

                customer.TSBDs.Add(new TSBDData
                {
                    STT = customer.TSBDs.Count + 1,
                    MoTa = tenTS,
                    ChuTS = chuTS,
                    DiaChiBDS = diaChiBDS,
                    DinhGiaChoVay = dinhGiaChoVay,
                    DinhGiaGanNhat = dinhGiaGanNhat,
                    PhamViBaoDam = phamViBaoDam + "%",
                    MaCoreT24 = maCore,
                });

                if (!string.IsNullOrEmpty(soHDTC))
                {
                    if (!hdtcList.TryGetValue(maKH, out var list))
                    {
                        list = new List<string>();
                        hdtcList[maKH] = list;
                    }

                    var ngayFormatted = ParseNgayTaoTS(ngayTaoTS);
                    var hdtcEntry = $"{soHDTC} ngày {ngayFormatted}";
                    if (!list.Contains(hdtcEntry))
                        list.Add(hdtcEntry);
                }
            }
        }

        foreach (var customer in customers)
        {
            if (filterSet != null && !filterSet.Contains(customer.MaKH)) continue;
            customer.TSBD_TongCong = customer.TSBDs.Sum(t => t.DinhGiaChoVay);
            if (hdtcList.TryGetValue(customer.MaKH, out var list))
                customer.CanCuHDTC = string.Join("; ", list);
        }
    }

    public void ReadCustomerInfo(string filePath, List<CustomerData> customers, string? maKHFilter = null)
        => ReadCustomerInfo(filePath, customers, ToFilter(maKHFilter));

    public void ReadCustomerInfo(string filePath, List<CustomerData> customers, HashSet<string>? maKHFilter)
    {
        if (customers == null || customers.Count == 0) return;
        if (maKHFilter != null && maKHFilter.Count == 0) return;

        var customerMap = customers.ToDictionary(c => c.MaKH, StringComparer.OrdinalIgnoreCase);
        var pending = new HashSet<string>(customerMap.Keys, StringComparer.OrdinalIgnoreCase);
        if (maKHFilter != null)
            pending.IntersectWith(maKHFilter);
        if (pending.Count == 0) return;

        using var workbook = OpenWorkbook(filePath, "File Excel khách hàng đang được mở.\nVui lòng đóng file và thử lại.");
        var sheet = workbook.Worksheet(1);
        var columns = ReadColumns(sheet);

        int GetCol(string name) => columns.TryGetValue(name, out var c) ? c : -1;
        var colMaKH = GetCol("CUSTOMER_CDE");
        var colShortName = GetCol("SHORT_NAME");
        var colLegalId = GetCol("LEGAL_ID");
        var colBirthday = GetCol("BIRTHDAY");
        var colStreet = GetCol("STREET");
        var colTown = GetCol("TOWN_COUNTRY");
        var colWards = GetCol("WARDS");
        var colIndustry = GetCol("INDUSTRY_NAME_VN");
        var colLhdn = GetCol("LHDN");
        var colGender = GetCol("GENDER_CDE");
        var colRelation = GetCol("RELATION_CDE");
        var colRelCustomer = GetCol("REL_CUSTOMER");

        string CellStr(int row, int col) => col > 0 ? sheet.Cell(row, col).GetString().Trim() : "";

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;
        var relNeeded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var pendingRelLookup = new List<(CustomerData Customer, string RelationCde, string RelCustomer)>();

        // Pass 1: thông tin KH đang kiểm tra/tạo
        for (int row = 2; row <= lastRow; row++)
        {
            var maKH = CellStr(row, colMaKH);
            if (string.IsNullOrEmpty(maKH) || !pending.Contains(maKH)) continue;
            if (!customerMap.TryGetValue(maKH, out var customer)) continue;

            customer.TenKH = CellStr(row, colShortName);
            customer.GioiTinh = CellStr(row, colGender);
            customer.CCCD_MST = CellStr(row, colLegalId);

            var birthday = CellStr(row, colBirthday);
            if (DateTime.TryParse(birthday, out var bd))
                customer.NamSinh_ThanhLap = bd.Year.ToString();

            var street = CellStr(row, colStreet);
            var town = CellStr(row, colTown);
            var wards = CellStr(row, colWards);

            var diaChi = new List<string>();
            if (!string.IsNullOrEmpty(street)) diaChi.Add(street);
            if (!string.IsNullOrEmpty(wards)) diaChi.Add(wards);
            if (!string.IsNullOrEmpty(town)) diaChi.Add(town);
            customer.DiaChi = string.Join(", ", diaChi);
            customer.NganhNghe = CellStr(row, colIndustry);

            var lhdn = CellStr(row, colLhdn);
            customer.LoaiKH = DetectLoaiKH(lhdn, customer.TenKH);

            var relationCde = CellStr(row, colRelation);
            var relCustomer = CellStr(row, colRelCustomer);
            if (customer.LoaiKH == "DoanhNghiep" && !string.IsNullOrEmpty(relCustomer))
            {
                pendingRelLookup.Add((customer, relationCde, relCustomer));
                foreach (var id in relCustomer.Split('|', StringSplitOptions.RemoveEmptyEntries))
                {
                    var trimId = id.Trim();
                    if (!string.IsNullOrEmpty(trimId))
                        relNeeded.Add(trimId);
                }
            }

            pending.Remove(maKH);
            if (pending.Count == 0)
                break;
        }

        // Pass 2: tra tên Người ĐDPL từ REL_CUSTOMER
        if (relNeeded.Count > 0 && pendingRelLookup.Count > 0)
        {
            var relNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int row = 2; row <= lastRow && relNeeded.Count > 0; row++)
            {
                var maKH = CellStr(row, colMaKH);
                if (string.IsNullOrEmpty(maKH) || !relNeeded.Contains(maKH)) continue;
                relNames[maKH] = CellStr(row, colShortName);
                relNeeded.Remove(maKH);
            }

            foreach (var (customer, relationCde, relCustomer) in pendingRelLookup)
            {
                customer.VoChong_DDPL = ResolveDdplName(relationCde, relCustomer, relNames);
            }
        }
    }

    /// <summary>Nhận diện cá nhân / doanh nghiệp từ LHDN (file KH) hoặc dấu hiệu trong tên.</summary>
    public static string DetectLoaiKH(string? lhdn, string? tenKH)
    {
        if (!string.IsNullOrWhiteSpace(lhdn) &&
            !lhdn.Equals("NONE", StringComparison.OrdinalIgnoreCase))
            return "DoanhNghiep";

        var ten = (tenKH ?? "").ToUpperInvariant();
        if (ten.Contains("CONG TY") || ten.Contains("CÔNG TY") || ten.Contains("TNHH") ||
            ten.Contains("COMPANY") || ten.Contains("JOINT STOCK") || ten.Contains("CORPORATION") ||
            ten.Contains("CO LTD") || ten.Contains("CO.,") || ten.Contains("JSC") ||
            ten.Contains("CTTNHH") || ten.Contains("CTCP") || ten.Contains(" CT ") ||
            ten.StartsWith("CTY ") || ten.Contains(" CTY ") || ten.Contains("MTV") ||
            ten.Contains("TỔNG CÔNG TY") || ten.Contains("TONG CONG TY") || ten.Contains("DNTN"))
            return "DoanhNghiep";

        return "CaNhan";
    }

    /// <summary>
    /// Cột "Thông Tin Chủ Tài Sản" dạng "TÊN A(123); TÊN B(456)" — lấy đúng tên theo mã KH.
    /// </summary>
    public static string ExtractTenChuTSTheoMaKH(string? chuTS, string maKH)
    {
        if (string.IsNullOrWhiteSpace(chuTS) || string.IsNullOrWhiteSpace(maKH)) return "";
        var ma = maKH.Trim().TrimStart('0');
        foreach (Match m in Regex.Matches(chuTS, @"([^;|]+?)\s*\(\s*(\d+)\s*\)"))
        {
            var id = m.Groups[2].Value.Trim().TrimStart('0');
            if (!id.Equals(ma, StringComparison.OrdinalIgnoreCase) &&
                !m.Groups[2].Value.Trim().Equals(maKH.Trim(), StringComparison.OrdinalIgnoreCase))
                continue;
            return m.Groups[1].Value.Trim().Trim(' ', '-', '–', '|');
        }
        return "";
    }

    /// <summary>Tên có dấu tiếng Việt (ưu tiên hơn SHORT_NAME không dấu).</summary>
    public static bool CoChuTiengViet(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return false;
        return Regex.IsMatch(text,
            @"[àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ]",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    /// <summary>
    /// Ưu tiên RELATION_CDE 81/83 (ĐDPL/Giám đốc), lấy SHORT_NAME theo REL_CUSTOMER.
    /// </summary>
    private static string ResolveDdplName(
        string relationCde,
        string relCustomer,
        Dictionary<string, string> relNames)
    {
        var codes = relationCde.Split('|');
        var ids = relCustomer.Split('|');
        var preferred = new[] { "81", "83" };

        foreach (var code in preferred)
        {
            for (int i = 0; i < Math.Min(codes.Length, ids.Length); i++)
            {
                if (codes[i].Trim() != code) continue;
                var id = ids[i].Trim();
                if (relNames.TryGetValue(id, out var name) && !string.IsNullOrWhiteSpace(name))
                    return name;
            }
        }

        for (int i = 0; i < ids.Length; i++)
        {
            var id = ids[i].Trim();
            if (string.IsNullOrEmpty(id)) continue;
            if (relNames.TryGetValue(id, out var name) && !string.IsNullOrWhiteSpace(name))
                return name;
        }

        return "";
    }

    public List<HDVayTSBD> ReadHDVayTSBD(string filePath, string? maKHFilter = null)
        => ReadHDVayTSBD(filePath, ToFilter(maKHFilter));

    public List<HDVayTSBD> ReadHDVayTSBD(string filePath, HashSet<string>? maKHFilter)
    {
        if (maKHFilter != null && maKHFilter.Count == 0)
            return new List<HDVayTSBD>();

        lock (_cacheLock)
        {
            if (_hdvayCache.TryGetValue(filePath, out var full))
                return FilterHdvay(full, maKHFilter);
        }

        var cacheKey = maKHFilter == null
            ? filePath
            : filePath + "\0" + string.Join("|", maKHFilter.OrderBy(x => x, StringComparer.OrdinalIgnoreCase));

        lock (_cacheLock)
        {
            if (_hdvayCache.TryGetValue(cacheKey, out var cached))
                return cached;
        }

        var result = new List<HDVayTSBD>();
        using var workbook = OpenWorkbook(filePath, "File Excel HDVAY đang được mở.\nVui lòng đóng file và thử lại.");
        var sheet = workbook.Worksheet(1);
        var columns = ReadColumns(sheet);

        int GetCol(string name) => columns.TryGetValue(name, out var c) ? c : -1;
        var colMaKH = GetCol("CUSTOMER_CDE");
        var colCollateral = GetCol("COLLATERAL_ID");
        var colLdId = GetCol("LD_ID");
        string CellStr(int row, int col) => col > 0 ? sheet.Cell(row, col).GetString().Trim() : "";

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;
        for (int row = 2; row <= lastRow; row++)
        {
            var customerCde = CellStr(row, colMaKH);
            if (string.IsNullOrEmpty(customerCde)) continue;
            if (maKHFilter != null && !maKHFilter.Contains(customerCde)) continue;

            var ldId = CellStr(row, colLdId);
            if (string.IsNullOrEmpty(ldId)) continue;

            result.Add(new HDVayTSBD
            {
                CustomerCde = customerCde,
                CollateralId = CellStr(row, colCollateral),
                LdId = ldId
            });
        }

        lock (_cacheLock) { _hdvayCache[cacheKey] = result; }
        return result;
    }

    private static List<HDVayTSBD> FilterHdvay(List<HDVayTSBD> all, HashSet<string>? maKHFilter)
    {
        if (maKHFilter == null) return all;
        return all.Where(h => maKHFilter.Contains(h.CustomerCde)).ToList();
    }

    private static HashSet<string>? ToFilter(string? maKH)
    {
        if (string.IsNullOrWhiteSpace(maKH)) return null;
        return new HashSet<string>(StringComparer.OrdinalIgnoreCase) { maKH.Trim() };
    }

    public (decimal NoGoc, decimal LaiTrongHan, decimal LaiQuaHan) TinhDuNoTheoLD(string filePath, string maKH, List<string> ldIds)
    {
        decimal noGoc = 0, laiTrongHan = 0, laiQuaHan = 0;
        if (string.IsNullOrEmpty(filePath) || string.IsNullOrEmpty(maKH) || ldIds == null || ldIds.Count == 0)
            return (noGoc, laiTrongHan, laiQuaHan);

        var map = GetOrLoadDuNoLdMap(filePath, maKH);
        var ldSet = new HashSet<string>(ldIds, StringComparer.OrdinalIgnoreCase);

        foreach (var kv in map)
        {
            if (!ldSet.Contains(kv.Key)) continue;
            noGoc += kv.Value.NoGoc;
            laiTrongHan += kv.Value.LaiTH;
            laiQuaHan += kv.Value.LaiQH;
        }

        return (noGoc, laiTrongHan, laiQuaHan);
    }

    private Dictionary<string, (decimal NoGoc, decimal LaiTH, decimal LaiQH)> GetOrLoadDuNoLdMap(string filePath, string maKH)
    {
        var key = DuNoCacheKey(filePath, maKH);
        lock (_cacheLock)
        {
            if (_duNoLdCache.TryGetValue(key, out var cached))
                return cached;
        }

        var map = new Dictionary<string, (decimal NoGoc, decimal LaiTH, decimal LaiQH)>(StringComparer.OrdinalIgnoreCase);
        using var workbook = OpenWorkbook(filePath, "File Excel đang được mở bởi chương trình khác.\nVui lòng đóng file Excel và thử lại.");
        var sheet = workbook.Worksheet(1);
        var columns = ReadColumns(sheet);

        int GetCol(string name) => columns.TryGetValue(name, out var c) ? c : -1;
        var colMaKH = GetCol("CUSTOMER_CDE");
        var colLdId = GetCol("LD_ID");
        var colIn = GetCol("IN");
        var colPe = GetCol("PE");
        var colPs = GetCol("PS");
        var colDuThu = GetCol("Lãi dự thu");
        var colOsAmt = GetCol("OS_AMT_LCL");
        var colCard = GetCol("CARD_CDE");
        var colCommit = GetCol("COMMITMENT_ID");

        string CellStr(int row, int col) => col > 0 ? sheet.Cell(row, col).GetString().Trim() : "";
        decimal CellDec(int row, int col) => col > 0 ? GetDecimal(sheet.Cell(row, col)) : 0;

        var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 1;
        for (int row = 2; row <= lastRow; row++)
        {
            if (!CellStr(row, colMaKH).Equals(maKH, StringComparison.OrdinalIgnoreCase))
                continue;

            // Không cộng thẻ tín dụng vào nghĩa vụ TSBĐ (Vốn/LTH/LQH/Tổng)
            var cardCde = CellStr(row, colCard);
            var commitmentId = CellStr(row, colCommit);
            var isCard = !string.IsNullOrEmpty(cardCde) && cardCde != "0" && cardCde != "-1"
                         && string.IsNullOrEmpty(commitmentId);
            if (isCard) continue;

            var ldId = CellStr(row, colLdId).Replace("PD", "").Replace("LD", "");
            if (string.IsNullOrEmpty(ldId)) continue;

            var inVal = CellDec(row, colIn);
            var pe = CellDec(row, colPe);
            var ps = CellDec(row, colPs);
            var duThu = CellDec(row, colDuThu);
            var osAmt = CellDec(row, colOsAmt);
            var laiTH = inVal + (pe * 2 / 3) + duThu;
            var laiQH = (pe / 3) + ps;

            if (map.TryGetValue(ldId, out var cur))
                map[ldId] = (cur.NoGoc + osAmt, cur.LaiTH + laiTH, cur.LaiQH + laiQH);
            else
                map[ldId] = (osAmt, laiTH, laiQH);
        }

        lock (_cacheLock) { _duNoLdCache[key] = map; }
        return map;
    }

    private static string DuNoCacheKey(string filePath, string maKH) =>
        filePath + "\0" + maKH;

    private static Dictionary<string, int> ReadColumns(IXLWorksheet sheet)
    {
        var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var headerRow = sheet.Row(1);
        for (int col = 1; col <= headerRow.LastCellUsed()?.Address.ColumnNumber; col++)
        {
            var colName = headerRow.Cell(col).GetString().Trim();
            if (!string.IsNullOrEmpty(colName))
                columns[colName] = col;
        }
        return columns;
    }

    /// <summary>
    /// Mở workbook trực tiếp; chỉ copy temp khi file đang bị lock.
    /// </summary>
    private static XLWorkbook OpenWorkbook(string filePath, string lockMessage)
    {
        try
        {
            return new XLWorkbook(filePath);
        }
        catch (IOException)
        {
            var tempFile = Path.Combine(Path.GetTempPath(), $"temp_{Guid.NewGuid()}.xlsx");
            try
            {
                File.Copy(filePath, tempFile, true);
            }
            catch (IOException)
            {
                throw new IOException(lockMessage);
            }

            try
            {
                // Load vào memory rồi xóa temp ngay
                using var fs = new FileStream(tempFile, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                var ms = new MemoryStream();
                fs.CopyTo(ms);
                ms.Position = 0;
                return new XLWorkbook(ms);
            }
            finally
            {
                if (File.Exists(tempFile))
                    File.Delete(tempFile);
            }
        }
    }

    private string ExtractThuaSoFromDienGiai(string dienGiai)
    {
        if (string.IsNullOrEmpty(dienGiai)) return "";

        var match = System.Text.RegularExpressions.Regex.Match(dienGiai, @"TD\s+([\d\s]+)\s+TBD", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (match.Success)
        {
            var nums = match.Groups[1].Value.Trim().Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            return string.Join(",", nums);
        }

        var match2 = System.Text.RegularExpressions.Regex.Match(dienGiai, @"thửa\s*(?:đất\s*)?số\s*([\d,\s]+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        if (match2.Success)
            return match2.Groups[1].Value.Trim().TrimEnd(',', ' ');

        return "";
    }

    /// <summary>
    /// Đọc mã (CUSTOMER_CDE, CARD_CDE...) — Excel thường lưu dạng số, GetString() sẽ rỗng.
    /// </summary>
    /// <summary>
    /// Ô ngày: kiểu DateTime, số sê-ri Excel, hoặc chuỗi dd/MM/yyyy.
    /// </summary>
    private static string RemoveDiacritics(string text)
    {
        var normalized = (text ?? "").Normalize(System.Text.NormalizationForm.FormD);
        var sb = new System.Text.StringBuilder();
        foreach (var c in normalized)
            if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)
                sb.Append(c);
        return sb.ToString().Normalize(System.Text.NormalizationForm.FormC).Replace('đ', 'd').Replace('Đ', 'D');
    }

    private static DateTime? GetCellDate(IXLCell cell)
    {
        if (cell == null || cell.IsEmpty()) return null;

        if (cell.DataType == XLDataType.DateTime && cell.TryGetValue(out DateTime dt))
            return dt.Year > 1900 ? dt : null;

        if (cell.DataType == XLDataType.Number && cell.TryGetValue(out double serial) &&
            serial > 367 && serial < 2958466)
            return DateTime.FromOADate(serial);

        var s = cell.GetString().Trim();
        var formats = new[] { "dd/MM/yyyy", "d/M/yyyy", "dd/MM/yyyy HH:mm:ss", "yyyy-MM-dd", "yyyyMMdd", "dd-MM-yyyy" };
        if (DateTime.TryParseExact(s, formats, System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, out var parsed))
            return parsed;
        return DateTime.TryParse(s, System.Globalization.CultureInfo.GetCultureInfo("vi-VN"),
            System.Globalization.DateTimeStyles.None, out parsed) ? parsed : null;
    }

    private static string GetCellCode(IXLCell cell)
    {
        if (cell == null || cell.IsEmpty()) return "";

        if (cell.TryGetValue(out double d))
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return "";
            if (Math.Abs(d % 1) < 1e-9)
                return ((long)Math.Truncate(d)).ToString();
            return d.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        var s = cell.GetString().Trim();
        if (string.IsNullOrEmpty(s))
            s = cell.GetFormattedString().Trim();
        return s;
    }

    private decimal GetDecimal(IXLCell cell)
    {
        if (cell.TryGetValue(out double d))
            return (decimal)d;

        var val = cell.GetString().Trim();
        if (string.IsNullOrEmpty(val)) return 0;

        val = val.Replace(",", "");
        if (decimal.TryParse(val, System.Globalization.NumberStyles.Any,
            System.Globalization.CultureInfo.InvariantCulture, out var result))
            return result;

        return 0;
    }
}
