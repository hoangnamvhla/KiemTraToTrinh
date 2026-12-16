public class CustomerData
{
    // Loại khách hàng
    public string LoaiKH { get; set; } = "CaNhan"; // "CaNhan" hoặc "DoanhNghiep"
    public bool IsMixedDocument { get; set; } = false; // Tờ trình có cả 2 loại
    /// <summary>Mẫu tờ trình nhận ra khi đọc Word ("01" = BM-QTXLN.01), rỗng = mẫu 05/06/07.</summary>
    public string MauSo { get; set; } = "";

    // Thông tin chung
    public string MaKH { get; set; } = "";
    public string TenKH { get; set; } = "";
    /// <summary>Giới tính từ GENDER_CDE (file Khách hàng): M/F, NAM/NU… — dùng để ghi Ông/Bà.</summary>
    public string GioiTinh { get; set; } = "";
    public string CCCD_MST { get; set; } = "";
    public string NamSinh_ThanhLap { get; set; } = "";
    public string DiaChi { get; set; } = "";
    public string VoChong_DDPL { get; set; } = "";
    /// <summary>Tên vợ/chồng / người liên quan (đã merge).</summary>
    public string VoChong_Ten { get; set; } = "";
    /// <summary>Mã KH của vợ/chồng / người liên quan (đã merge).</summary>
    public string VoChong_MaKH { get; set; } = "";
    /// <summary>Giới tính người liên quan (đã merge).</summary>
    public string VoChong_GioiTinh { get; set; } = "";
    public string NganhNghe { get; set; } = "";

    // Thông tin chung tờ trình
    public string TenBoPhan { get; set; } = "";
    public string ChiNhanh { get; set; } = "";
    public string LoaiToTrinh { get; set; } = "";
    public string CanCuHDTD { get; set; } = "";
    public string CanCuHDTC { get; set; } = "";
    public string CBXLN { get; set; }
    /// <summary>Ngày dư nợ (cột PROCESS_DT file Khoản nợ), dd/MM/yyyy.</summary>
    public string NgayDuNo { get; set; } = "";

    // Dư nợ
    public decimal TongDuNo { get; set; }
    public string NhomNo { get; set; }
    public decimal NoGoc_Tong { get; set; }
    public decimal LaiTrongHan_Tong { get; set; }
    public decimal LaiQuaHan_Tong { get; set; }

    // TSBĐ
    public decimal TSBD_TongCong { get; set; }
    public bool HasTSBD_TongCongNghiaVu { get; set; }
    public bool TSBD_TrieuDong { get; set; }
    public decimal TSBD_TongCong_NoGoc { get; set; }
    public decimal TSBD_TongCong_LaiTrongHan { get; set; }
    public decimal TSBD_TongCong_LaiQuaHan { get; set; }
    public decimal TSBD_TongCong_Tong { get; set; }

    // Thông tin phê duyệt (báo cáo theo dõi tờ trình)
    public string SoToTrinh { get; set; } = "";
    public string KinhGui { get; set; } = "";
    public string ThoiHanThucHien { get; set; } = "";

    // Đề xuất
    public string NgayDeXuat { get; set; } = "";
    public decimal SoTienDeNghiThu { get; set; }
    public decimal SoTienMienGiam { get; set; }
    public decimal TongSo_MienGiam { get; set; }
    public string TyLeMienGiam { get; set; }
    public decimal LaiTrongHan_MienGiam { get; set; }
    public decimal LaiQuaHan_MienGiam { get; set; }
    public decimal LaiTrongHan_MienGiam_Table { get; set; }
    public decimal LaiQuaHan_MienGiam_Table { get; set; }
    public decimal NoGoc_MienGiam_Table { get; set; }
    public decimal TheTinDung_MienGiam_Table { get; set; }

    // BM06 bảng b) cột "Số liệu theo hệ thống"
    public bool HasHeThongTable { get; set; }
    public decimal HeThong_NoGoc { get; set; }
    public decimal HeThong_LaiTrongHan { get; set; }
    public decimal HeThong_LaiQuaHan { get; set; }
    public decimal HeThong_TheTinDung { get; set; }
    public decimal HeThong_TongSo { get; set; }
    public decimal PhiTatToan_MienGiam { get; set; }


    //TheTinDung
    public decimal TheTinDung_Tong { get; set; }
    public decimal TheTinDung_NoGoc { get; set; }
    public decimal TheTinDung_LaiPhi { get; set; }

    public string Source { get; set; } = "";

    public List<LoanData> Loans { get; set; } = new();
    /// <summary>Tổng mọi dòng nợ vay (trừ thẻ) của KH — dùng khi Excel thiếu COMMITMENT_ID.</summary>
    public LoanData? LoanTheoMaKH { get; set; }
    public List<TSBDData> TSBDs { get; set; } = new();
    public List<DeXuatData> DeXuats { get; set; } = new();
    public List<TheTinDungData> TheTinDungs { get; set; } = new();
}

public class LoanData
{
    public string SoHDTD { get; set; } = "";
    public string NgayKy { get; set; } = "";
    public decimal SoTienGiaiNgan { get; set; }
    public string LaiSuat { get; set; } = "";
    public string ThoiHan { get; set; } = "";
    public string MucDich { get; set; } = "";
    public string NgayQuaHan { get; set; } = "";
    public string NhomNo { get; set; } = "";
    public string TinhTrangNo { get; set; } = "";
    public string NgayDuNo { get; set; } = "";
    public decimal NoPhaiThanhToan { get; set; }
    public decimal NoGoc { get; set; }
    public decimal LaiQuaHan { get; set; }
    public decimal LaiTrongHan { get; set; }
    public decimal LaiPhatGoc_Tong { get; set; }
    public decimal LaiPhatGoc_100 { get; set; }
    public decimal LaiPhatGoc_50 { get; set; }
    public decimal LaiPhatLai { get; set; }
    public decimal TheTinDung_Tong { get; set; }
    public decimal TheTinDung_NoGoc { get; set; }
    public decimal TheTinDung_LaiPhi { get; set; }
    public string SoTienGiaiNganText { get; set; } = "";
    public string NoPhaiThanhToanText { get; set; } = "";
    public string NoGocText { get; set; } = "";
    public string LaiTrongHanText { get; set; } = "";
    public string LaiQuaHanText { get; set; } = "";
    public string LaiPhatGoc_TongText { get; set; } = "";
    public string LaiPhatLaiText { get; set; } = "";
    public decimal DPRR_DaTrich { get; set; }
    public string DPRR_DaTrichText { get; set; } = "";
    public string TongDuNoKhoanVayText { get; set; } = "";
    public string LdId { get; set; } = "";
    // Thành phần lãi từ file Khoản nợ (IN, PE, PS, Lãi dự thu)
    public decimal LaiIN { get; set; }
    public decimal LaiPE { get; set; }
    public decimal LaiPS { get; set; }
    public decimal LaiDuThu { get; set; }
    /// <summary>Excel thiếu COMMITMENT_ID: khoản vay gộp mọi dòng (trừ thẻ) theo mã KH.</summary>
    public bool TheoMaKH { get; set; }
}

public class TSBDData
{
    public int STT { get; set; }
    public string MoTa { get; set; } = "";
    public string ChuTS { get; set; }
    public string DiaChiBDS { get; set; } = "";
    public decimal DinhGiaChoVay { get; set; }
    public decimal DinhGiaGanNhat { get; set; }
    public string PhamViBaoDam { get; set; } = "";
    // Thêm mới
    public decimal NghiaVu_NoGoc { get; set; }
    public decimal NghiaVu_LaiTrongHan { get; set; }
    public decimal NghiaVu_LaiQuaHan { get; set; }
    public decimal NghiaVu_Tong { get; set; }
    public string MaCoreT24 { get; set; } = "";
}

public class DeXuatData
{
    public string KhoanMuc { get; set; } = "";
    public decimal TongNghiaVu { get; set; }
}

public class TheTinDungData
{
    public string SoHopDong { get; set; } = "";
    public decimal NoGoc { get; set; }
    public decimal LaiPhi { get; set; }
    public decimal Tong { get; set; }
    public string TongText { get; set; } = "";  // Thêm dòng này
    /// <summary>Mã KH chủ thẻ (Excel) — phân biệt thẻ của KH với thẻ vợ/chồng, người liên quan.</summary>
    public string MaKHChuThe { get; set; } = "";
}

public class HDVayTSBD
{
    public string CustomerCde { get; set; } = "";
    public string CollateralId { get; set; } = "";
    public string LdId { get; set; } = "";
}