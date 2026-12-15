namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>Dữ liệu đã đọc (Excel, HĐ vay – TSBĐ) dùng chung cho mọi bộ so sánh.</summary>
    public class SoSanhContext
    {
        public List<CustomerData> ExcelData { get; }
        public List<HDVayTSBD> HdvayData { get; }
        public string KhoanNoFile { get; }
        public ExcelService ExcelService { get; }

        public SoSanhContext(List<CustomerData> excelData, List<HDVayTSBD> hdvayData, string khoanNoFile, ExcelService excelService)
        {
            ExcelData = excelData;
            HdvayData = hdvayData;
            KhoanNoFile = khoanNoFile;
            ExcelService = excelService;
        }
    }
}
