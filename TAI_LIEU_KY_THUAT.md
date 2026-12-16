# TÀI LIỆU KỸ THUẬT - HỆ THỐNG KIỂM TRA & TẠO TỜ TRÌNH

## 1. TỔNG QUAN DỰ ÁN

**Tên dự án:** KiemTraToTrinh  
**Mục đích:** Ứng dụng Windows Forms C# hỗ trợ kiểm tra và tạo tờ trình xử lý nợ / miễn giảm lãi cho Sacombank-SBA  
**Ngôn ngữ:** C# .NET 8 / Windows Forms  
**Thư viện chính:** ClosedXML (Excel), DocumentFormat.OpenXml (Word)  
**Repo GitHub:** https://github.com/hoangnamvhla/KiemTraToTrinh.git

### Chức năng chính (3 tab)
1. **Kiểm tra tờ trình** — So sánh Word/PDF đã lập với Excel nguồn; xuất báo cáo Excel
2. **Tạo tờ trình** — Điền dữ liệu Excel vào mẫu Word (BM-QTXLN.01 → 07)
3. **Tìm kiếm KH** — Tra cứu theo mã KH / mã người liên quan; xuất Excel (không cột tờ trình)

---

## 2. CẤU TRÚC PROJECT

```
KiemTraToTrinh/
├── MainForm.cs                 # UI 3 tab, tạo/kiểm tra/tra cứu, validate mã KH
├── Models/CustomerData.cs      # CustomerData, LoanData, TSBDData, TheTinDungData…
├── Services/
│   ├── ExcelService.cs         # Đọc Khoản nợ / KH / TSĐB / HDVAY; DetectLoaiKH; TinhDuNoTheoLD
│   ├── WordService.cs          # Đọc Word (+ partial Mau01, Mau05, MienGiamLai, Helpers)
│   ├── WordGenerator.cs        # Tạo tờ trình (+ partial Mau01/02/05, Helpers, MienGiamLai)
│   ├── MauToTrinhInfo.cs       # Enum Mau01–07, nhận diện mẫu
│   ├── BaoCaoService.cs        # Xuất báo cáo / tra cứu Excel
│   ├── PdfToDocxConverter.cs
│   ├── XlsxStreamReader.cs
│   └── SoSanh/                 # So sánh theo mẫu (SoSanhMau01/02/05, MienGiamLai…)
└── Templates/                  # BM-QTXLN.01, 02, 05, 06, 07 (.docx)
```

Mỗi mẫu tờ trình có code tách riêng khi khác biệt lớn: `WordGenerator.MauXX`, `WordService.MauXX`, `SoSanh/SoSanhMauXX`.

---

## 3. DATA MODELS (các field quan trọng)

### CustomerData (bổ sung so với bản cũ)
| Field | Ý nghĩa |
|-------|---------|
| `GioiTinh` | Từ `GENDER_CDE` — dùng ông/bà |
| `VoChong_Ten` / `VoChong_MaKH` / `VoChong_GioiTinh` | Người liên quan (đã merge) |
| `VoChong_DDPL` | Chuỗi cũ: `Tên – Năm sinh – Mã khách hàng: …` (mẫu 05/06/07) |
| `MauSo` | `"01"` khi đọc được mẫu 01 |
| `TheTinDungs[]` | Từng thẻ; `MaKHChuThe` phân biệt thẻ KH / NLQ |
| `TSBD_TrieuDong` | `true` chỉ khi bảng Word ghi ĐVT triệu đồng / trđ |

### TheTinDungData
- `SoHopDong`, `NoGoc`, `LaiPhi`, `Tong`, `MaKHChuThe`

### TSBDData / HDVayTSBD
- Không đổi ý nghĩa: nghĩa vụ TS gắn qua `MaCoreT24` → HDVAY → `TinhDuNoTheoLD` (**không cộng thẻ tín dụng**)

---

## 4. NGUỒN DỮ LIỆU EXCEL

### File 1: Khoản nợ
| Cột | Mô tả |
|-----|-------|
| CUSTOMER_CDE | Mã KH |
| COMMITMENT_ID | Số HĐTD |
| LD_ID | Mã LD |
| FULL_NAME | Tên |
| OS_AMT_LCL | Nợ gốc |
| IN / PE / PS / Lãi dự thu | Thành phần lãi |
| CARD_CDE | Thẻ tín dụng (có giá trị + không COMMITMENT_ID → dòng thẻ) |
| LAI THE TD | Lãi phí thẻ (nếu có) |
| HUB_MAX, CBXLN, PROCESS_DT… | Bộ phận, CBXLN, ngày dư nợ |

**Công thức:**
- Lãi trong hạn = IN + (2/3 × PE) + Lãi dự thu  
- Lãi quá hạn = (1/3 × PE) + PS  
- **Tổng nghĩa vụ KH** = khoản vay + thẻ  
- **Nghĩa vụ cột TSBĐ** = chỉ dư nợ LD gắn tài sản (bỏ thẻ)

### File 2: Khách hàng (`TBL_CUSTOMER`)
- `GENDER_CDE`, `LEGAL_ID`, địa chỉ, `LHDN` / quan hệ → nhận diện DN, ĐDPL

### File 3–4: TSĐB + HDVAY_TSDB
- Ưu tiên tên có dấu từ cột **Thông Tin Chủ Tài Sản** khớp đúng `(mã KH)`

---

## 5. ĐỊNH DẠNG TÊN (dùng chung mọi mẫu tạo)

Helper: `WordGenerator.Helpers` — `ToTitleCaseVi`, `FormatTenKemId`, `FormatDanhSachKhachHang`, viết tắt DN UPPERCASE.

| Ngữ cảnh | Format |
|----------|--------|
| V/v, chỗ “thông tin KH” (01/02/05…) | `bà Nguyễn Thu Hà (ID: …) và ông … (ID: …)` — ông/bà **viết thường** |
| DN | Không ông/bà; viết tắt **TNHH, TM, DV, CTY, CTCP, MTV…** toàn chữ hoa |
| Cột Tên KH mẫu **05/06/07** | Chỉ tên Title Case, **không** ông/bà, **không** `(ID:)` (đã có dòng Mã KH) |
| Vợ/chồng / ĐDPL mẫu **05/06/07** | Format cũ: `Tên – Năm sinh – Mã khách hàng: …` |
| CSH trong bảng TSĐB | `CSH: Nguyễn Thu Hà` (Title Case, bỏ `(ID)`) |
| Tên file xuất | `Template_Nguyễn Thu Hà.docx` (Title Case) |

---

## 6. TẠO TỜ TRÌNH THEO MẪU

### Mẫu có ô **Mã người liên quan**
`01, 02, 05, 06, 07` — merge thẻ tín dụng của mã NLQ vào KH chính (`MergeRelatedCards` / `MergeVoChong`).

### Validate khi tạo (06 / 07)
| Mẫu | Mã KH chính | Mã NLQ (nếu nhập) |
|-----|-------------|-------------------|
| **06** Cá nhân | Cá nhân | Cá nhân |
| **07** Doanh nghiệp | Doanh nghiệp | Cá nhân |

- Hai mã **không được trùng**  
- Nhận diện CN/DN: `ExcelService.DetectLoaiKH` (LHDN + dấu hiệu tên)

### BM-QTXLN.01 — Đề xuất biện pháp XLN
- V/v: `Đề xuất... đối với khách hàng {tên+(ID)} - tại chi nhánh …`
- Số tiền vay = **số tiền giải ngân** – HĐTD – ngày ký  
- Tổng nghĩa vụ nợ: nợ gốc / LTH / LQH + **thẻ tách theo chủ**:
  ```
  - Thẻ tín dụng của bà A: x đồng
  + Dư nợ gốc: …
  + Nợ lãi, phí thuế: …
  ```
- Bảng TSĐB: **để trống** cột định giá hiện nay; nghĩa vụ **không** cộng thẻ  
- Kiểm tra/đọc Word: parse `(ID: …)`, thẻ theo chủ, NQH `Phát sinh NQH ngày…`

### BM-QTXLN.05
- Điền `chi nhánh […]` trong V/v **trước** khi gộp đoạn bỏ `(ID: […])`  
- Cột Tên KH / ĐDPL format bảng cũ (mục 5)

### BM-QTXLN.06 / 07 — Miễn giảm lãi
- 06: cá nhân; 07: DN + mã NLQ cá nhân  
- 07: cột **Định giá gần nhất (Ngày)** để trống  
- Bảng đề xuất hệ thống / DN điền từ dư nợ Excel

### BM-QTXLN.02
- Căn cứ / bảng dư nợ LD; dùng chung format tên

---

## 7. KIỂM TRA / SO SÁNH

- Chọn bộ so sánh: `SoSanhToTrinh.Tao` → `SoSanhMau01` / `Mau02` / `Mau05` / `SoSanhMienGiamLai`  
- **Tổng cộng nghĩa vụ TSBĐ (Excel):** cộng nghĩa vụ từng TS qua LD gắn TSBĐ — **không cộng thẻ**  
- Nhãn **“Khớp (làm tròn trđ)”** chỉ khi bảng Word thật sự ĐVT triệu đồng (`TSBD_TrieuDong`); mẫu 01 ghi đồng → hiện **Khớp**  
- Mẫu 01: so thêm Người liên quan / Mã NLQ lấy từ V/v–Tên KH

---

## 8. LOGIC NGHIỆP VỤ KHÁC (giữ)

### So sánh số / tên bộ phận / chủ TS / match TSĐB
- Giữ format số Word; XLN≈HUB; bỏ Ông/Bà và `(mã)` khi so chủ TS  
- Match TS: thửa → địa chỉ → mô tả

### Cấp duyệt miễn giảm
| Số tiền miễn giảm | Cấp duyệt |
|-------------------|-----------|
| ≤ 50 triệu | Trưởng phòng XLN |
| ≤ 100 triệu | Phó Tổng Giám đốc |
| ≤ 250 triệu | Tổng Giám đốc |
| ≤ 300 triệu | GĐ/Phó GĐ Khối QTRR |
| ≤ 500 triệu | Phó TGĐ phụ trách XLN/SBA |
| ≤ 10.000 triệu | HĐXLNQH |

---

## 9. TRẠNG THÁI CÔNG VIỆC

### Đã hoàn thành
- [x] Đọc Excel đa file; đọc/tạo Word đa mẫu  
- [x] Tạo + kiểm tra mẫu **01, 02, 05, 06, 07**  
- [x] Format tên thống nhất; thẻ tách theo chủ (01)  
- [x] Validate loại KH / trùng mã NLQ (06/07)  
- [x] Tổng cộng TSBĐ Excel = sum TS (không thẻ); sửa nhãn trđ  
- [x] Tab tìm kiếm + xuất Excel; đồng bộ layout tab  

### Việc để sau
- [ ] Mẫu **03, 04** (tạo/đọc/so sánh đầy đủ)  
- [ ] Tối ưu đọc file Excel rất lớn  
- [ ] Xử lý bảng Word bị ngắt trang phức tạp  

---

## 10. LƯU Ý KHI CODE / CHUYỂN MÁY

1. Clone: `git clone https://github.com/hoangnamvhla/KiemTraToTrinh.git`  
2. SDK: **.NET 8**; mở `KiemTraToTrinh.csproj`, `dotnet build` / Publish  
3. File Excel đang mở → copy tạm trước khi đọc  
4. Template nằm trong `Templates/` (copy theo output khi publish)  
5. Không commit `.env` / file chứa dữ liệu khách hàng thật  

---

*Cập nhật: 16/12/2026*
