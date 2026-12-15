namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>
    /// BM-QTXLN.02 – tờ trình vụ việc. Dùng các bước so sánh chung (không có phần miễn giảm lãi);
    /// khi mẫu 02 có thêm trường cần so sánh riêng thì ghi đè tại đây.
    /// </summary>
    public class SoSanhMau02 : SoSanhToTrinh
    {
        public SoSanhMau02(SoSanhContext ctx) : base(ctx) { }
    }
}
