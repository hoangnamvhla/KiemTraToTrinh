using System.Drawing;

namespace KiemTraToTrinh.Services.SoSanh
{
    /// <summary>Dựng bảng kết quả: tạo cột, duyệt từng file Word / từng khách hàng và giao cho bộ so sánh đúng mẫu.</summary>
    public static class SoSanhRunner
    {
        public static void HienThi(DataGridView dgv, IEnumerable<(string FileName, List<CustomerData> Data)> wordData, SoSanhContext ctx)
        {
            TaoCot(dgv);

            foreach (var (fileName, wordCustomers) in wordData)
            {
                if (wordCustomers == null || wordCustomers.Count == 0)
                {
                    dgv.Rows.Add(fileName, "", "", "", "Không đọc được");
                    continue;
                }

                bool isMixed = wordCustomers.Any(w => w.IsMixedDocument);
                if (isMixed)
                {
                    var rowIndex = dgv.Rows.Add(fileName, "📋 Loại tờ trình", "Hỗn hợp (Cá nhân + DN)", "", "Info");
                    dgv.Rows[rowIndex].DefaultCellStyle.BackColor = Color.LightBlue;
                }

                foreach (var word in wordCustomers)
                    SoSanhToTrinh.Tao(word, ctx).ThucHien(dgv, fileName, word);
            }
        }

        private static void TaoCot(DataGridView dgv)
        {
    dgv.Columns.Clear();
    dgv.Columns.Add("FileWord", "File Word");
    dgv.Columns.Add("Truong", "Trường kiểm tra");
    dgv.Columns.Add("GiaTriWord", "Giá trị Word");
    dgv.Columns.Add("GiaTriExcel", "Giá trị Excel");
    dgv.Columns.Add("KetQua", "Kết quả");

    dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

    dgv.Columns["FileWord"].FillWeight = 17;
    dgv.Columns["Truong"].FillWeight = 10;
    dgv.Columns["GiaTriWord"].FillWeight = 34;
    dgv.Columns["GiaTriExcel"].FillWeight = 34;
    dgv.Columns["KetQua"].FillWeight = 5;

    dgv.Columns["FileWord"].MinimumWidth = 120;
    dgv.Columns["Truong"].MinimumWidth = 80;
    dgv.Columns["GiaTriWord"].MinimumWidth = 200;
    dgv.Columns["GiaTriExcel"].MinimumWidth = 180;
    dgv.Columns["KetQua"].MinimumWidth = 50;

    dgv.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
    dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        }
    }
}
