# TÀI LIỆU KỸ THUẬT - HỆ THỐNG KIỂM TRA & TẠO TỜ TRÌNH

## 1. TỔNG QUAN DỰ ÁN

**Tên dự án:** KiemTraToTrinh  
**Mục đích:** Ứng dụng Windows Forms C# hỗ trợ kiểm tra và tạo tờ trình miễn giảm lãi cho Sacombank-SBA  
**Ngôn ngữ:** C# .NET 8 / Windows Forms  
**Thư viện chính:** ClosedXML (Excel), DocumentFormat.OpenXml (Word)

### Chức năng chính:
1. **Kiểm tra dữ liệu**: So sánh dữ liệu giữa file Word (tờ trình đã nhập) và file Excel (dữ liệu nguồn)
2. **Tạo tờ trình**: Tự động điền dữ liệu từ Excel vào mẫu Word
3. **Tìm kiếm KH**: Tra cứu thông tin khách hàng từ file Excel

---

## 2. CẤU TRÚC PROJECT

```
KiemTraToTrinh/
├── MainForm.cs              # Form chính, UI và logic so sánh
├── Models/
│   └── CustomerData.cs      # Data models
├── Services/
│   ├── ExcelService.cs      # Đọc file Excel
│   ├── WordService.cs       # Đọc file Word
│   └── WordGenerator.cs     # Tạo file Word từ template
└── Templates/               # Mẫu tờ trình Word
```

---

## 3. DATA MODELS

### CustomerData
```csharp
public class CustomerData
{
    public string MaKH { get; set; }           // Mã khách hàng
    public string TenKH { get; set; }          // Tên khách hàng
    public string CCCD_MST { get; set; }       // CCCD hoặc MST
    public string DiaChi { get; set; }
    public string NamSinh_ThanhLap { get; set; }
    public string ChiNhanh { get; set; }
    public string TenBoPhan { get; set; }      // HUB/XLN
    public string CBXLN { get; set; }          // Cán bộ xử lý nợ
    public string LoaiKH { get; set; }         // "CaNhan" hoặc "DoanhNghiep"
    public string LoaiToTrinh { get; set; }
    public decimal TongDuNo { get; set; }
    public decimal TSBD_TongCong { get; set; }
    public List<LoanData> Loans { get; set; }
    public List<TSBDData> TSBDs { get; set; }
    public List<TheTinDungData> TheTinDungs { get; set; }
    public List<DeXuatData> DeXuats { get; set; }
    
    // Miễn giảm
    public decimal TongSo_MienGiam { get; set; }
    public decimal LaiTrongHan_MienGiam_Table { get; set; }
    public decimal LaiQuaHan_MienGiam_Table { get; set; }
    public string TyLeMienGiam { get; set; }
}
```

### LoanData
```csharp
public class LoanData
{
    public string SoHDTD { get; set; }         // Số hợp đồng tín dụng
    public string LdId { get; set; }           // LD_ID từ T24
    public string NgayKy { get; set; }
    public decimal SoTienGiaiNgan { get; set; }
    public string LaiSuat { get; set; }
    public string ThoiHan { get; set; }
    public string MucDich { get; set; }
    public string NgayQuaHan { get; set; }
    public string NhomNo { get; set; }
    public string TinhTrangNo { get; set; }
    public decimal DPRR_DaTrich { get; set; }  // Dự phòng rủi ro đã trích
    public decimal NoGoc { get; set; }
    public decimal LaiTrongHan { get; set; }
    public decimal LaiQuaHan { get; set; }
    public string NgayDuNo { get; set; }
    
    // Text gốc từ Word (để so sánh format)
    public string NoGocText { get; set; }
    public string LaiTrongHanText { get; set; }
    public string LaiQuaHanText { get; set; }
    public string TongDuNoKhoanVayText { get; set; }
}
```

### TSBDData (Tài sản bảo đảm)
```csharp
public class TSBDData
{
    public int STT { get; set; }
    public string MoTa { get; set; }           // Mô tả tài sản
    public string ChuTS { get; set; }          // Chủ tài sản
    public string DiaChiBDS { get; set; }      // Địa chỉ BĐS
    public decimal DinhGiaChoVay { get; set; }
    public decimal DinhGiaGanNhat { get; set; }
    public string MaCoreT24 { get; set; }      // Mã Core trên T24 (chân tài sản)
    
    // Nghĩa vụ nợ liên kết
    public decimal NghiaVu_NoGoc { get; set; }
    public decimal NghiaVu_LaiTrongHan { get; set; }
    public decimal NghiaVu_LaiQuaHan { get; set; }
    public decimal NghiaVu_Tong { get; set; }
}
```

### HDVayTSBD (Mapping HDVAY_TSDB)
```csharp
public class HDVayTSBD
{
    public string CustomerCde { get; set; }    // Mã KH
    public string CollateralId { get; set; }   // Mã Core T24
    public string LdId { get; set; }           // LD_ID khoản vay
}
```

---

## 4. NGUỒN DỮ LIỆU EXCEL

### File 1: Khoản nợ (RPT_SAOKE_VAY)
| Cột | Mô tả |
|-----|-------|
| CUSTOMER_CDE | Mã khách hàng |
| COMMITMENT_ID | Số HĐTD |
| LD_ID | Mã LD |
| FULL_NAME | Tên KH |
| OS_AMT_LCL | Nợ gốc |
| IN | Lãi trong hạn |
| PE | Lãi phạt |
| PS | Lãi phạt lãi |
| Lãi dự thu | Lãi dự thu |
| INTEREST_RATE | Lãi suất |
| VALUE_DT | Ngày giải ngân |
| MATURITY_DT | Ngày đáo hạn |
| DB_GRP_INT | Nhóm nợ |
| HUB_MAX | Tên bộ phận |
| CBXLN | Cán bộ XLN |
| CARD_CDE | Mã thẻ tín dụng |

**Công thức tính:**
- Lãi trong hạn = IN + (2/3 * PE) + Lãi dự thu
- Lãi quá hạn = (1/3 * PE) + PS
- Tổng dư nợ = Nợ gốc + Lãi trong hạn + Lãi quá hạn + Thẻ tín dụng

### File 2: Khách hàng (TBL_CUSTOMER)
| Cột | Mô tả |
|-----|-------|
| CUSTOMER_CDE | Mã KH |
| SHORT_NAME | Tên KH |
| LEGAL_ID | CCCD/MST |
| BIRTHDAY | Ngày sinh |
| STREET, WARDS, TOWN_COUNTRY | Địa chỉ |

### File 3: TSĐB (Rpt_Bao_Cao_tinh_trang_tai_san)
| Cột | Mô tả |
|-----|-------|
| Mã KH Vay | Mã KH (có thể nhiều, phân cách bằng ;) |
| Tên Tài Sản | Mô tả TS |
| Thông Tin Chủ Tài Sản | Chủ TS |
| Địa chỉ bất động sản | Địa chỉ BĐS |
| Giá trị quy đổi VNĐ | Định giá cho vay |
| Mã Core trên T24 | Chân tài sản |
| SECURITY_NO | Số HĐTC |
| Ngày Tạo TS | Ngày thế chấp |

### File 4: HDVAY_TSDB (Mapping)
| Cột | Mô tả |
|-----|-------|
| CUSTOMER_CDE | Mã KH |
| COLLATERAL_ID | Mã Core T24 |
| LD_ID | Mã LD khoản vay |

---

## 5. LOGIC NGHIỆP VỤ QUAN TRỌNG

### 5.1 So sánh số tiền
- Giữ nguyên format user nhập (dấu . hoặc ,)
- Nếu có cả . và , trong cùng số → Sai format
- So sánh giá trị số sau khi loại bỏ dấu phân cách

### 5.2 So sánh Tên bộ phận
- XLN = HUB
- Q. = QUẬN
- Ví dụ: "XLN Q.11" khớp với "HUB QUAN 11"

### 5.3 So sánh Chủ TS
- Bỏ tiền tố "Ông", "Bà", "Ông/bà"
- Bỏ mã KH trong ngoặc
- So sánh không dấu, không phân biệt hoa thường

### 5.4 Match TSĐB
1. Ưu tiên match theo số thửa
2. Nếu không có thửa → match theo địa chỉ (50% từ khóa khớp)
3. Nếu địa chỉ rỗng hoặc "-" → match theo tên tài sản

### 5.5 Tính Nghĩa vụ nợ TSĐB
1. Lấy MaCoreT24 từ TSĐB
2. Tìm LD_ID trong HDVAY_TSDB theo (MaCoreT24, MaKH)
3. Tính dư nợ từ file Khoản nợ theo các LD_ID tìm được

### 5.6 Cấp duyệt miễn giảm
| Số tiền miễn giảm | Cấp duyệt |
|-------------------|-----------|
| ≤ 50 triệu | Trưởng phòng XLN |
| ≤ 100 triệu | Phó Tổng Giám đốc |
| ≤ 250 triệu | Tổng Giám đốc |
| ≤ 300 triệu | GĐ/Phó GĐ Khối QTRR |
| ≤ 500 triệu | Phó TGĐ phụ trách XLN/SBA |
| ≤ 10.000 triệu | HĐXLNQH |

---

## 6. MẪU TỜ TRÌNH

### BM-QTXLN.06 - Cá nhân
### BM-QTXLN.07 - Doanh nghiệp

**Cấu trúc bảng Thông tin khoản nợ (mẫu mới - ngang):**
```
| HĐTD số: | [HĐTD 1] | [HĐTD 2] | [HĐTD 3] |
| Ký ngày: | ... | ... | ... |
| Số tiền giải ngân: | ... | ... | ... |
...
| THÔNG TIN THẺ TÍN DỤNG: |
| Số hợp đồng thẻ: | [Thẻ 1] | [Thẻ 2] | [Thẻ 3] |
| Tổng nghĩa vụ nợ của KH: | [Tổng] |
```

**Quy tắc:**
- Nếu chỉ có 1 HĐTD → merge các cột còn lại thành 1
- Nếu không có thẻ tín dụng → xóa section THÔNG TIN THẺ TÍN DỤNG
- Nếu chỉ có 1 TSĐB → xóa dòng TS2, giữ TS1 và Tổng cộng

---

## 7. CÔNG VIỆC ĐANG THỰC HIỆN

### Đã hoàn thành:
- [x] Đọc Excel đa file (KH, Khoản nợ, TSĐB, HDVAY)
- [x] Đọc Word với nhiều format table
- [x] So sánh và hiển thị kết quả
- [x] Tạo tờ trình cơ bản
- [x] Tính nghĩa vụ nợ theo LD_ID

### Đang làm:
- [ ] FillTSBDTable: Điền đủ cột Nghĩa vụ, xóa dòng thừa
- [ ] Merge cột khi ít HĐTD
- [ ] Xóa section thẻ nếu không có thẻ

### Cần làm tiếp:
- [ ] Tối ưu tốc độ đọc file lớn
- [ ] Xử lý table bị ngắt trang
- [ ] Thêm mẫu BM-QTXLN.07 (doanh nghiệp)

---

## 8. LƯU Ý KHI CODE

1. **File Excel đang mở**: Copy sang file tạm trước khi đọc
2. **Encoding**: Xử lý tiếng Việt có dấu
3. **Null check**: Luôn kiểm tra null trước khi truy cập
4. **Performance**: Dùng lock khi đọc song song
5. **Format số**: Giữ nguyên format gốc từ Word để so sánh

---

*Cập nhật: 08/12/2026*
