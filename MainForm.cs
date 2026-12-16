using KiemTraToTrinh.Services;
using KiemTraToTrinh.Services.SoSanh;
using System.Diagnostics;
using System.Text.RegularExpressions;

namespace KiemTraToTrinh
{
    public partial class MainForm : Form
    {
        private readonly ExcelService _excelService = new();
        private readonly WordService _wordService = new();
        private readonly WordGenerator _wordGenerator = new();
        private List<CustomerData> _excelData = new();
        private List<(string FileName, List<CustomerData> Data)> _wordData = new();
        private ProgressBar _progressBar;
        private Label _lblLoading;
        private List<HDVayTSBD> _hdvayData = new();
        private string _khoanNoFile = "";

        public MainForm()
        {
            InitializeComponent();
            this.AutoScaleMode = AutoScaleMode.Dpi;
            this.AutoScaleDimensions = new SizeF(96F, 96F);
            SetupUI();
            this.MinimumSize = new Size(1200, 700);
            this.Load += (_, _) => { WindowState = FormWindowState.Maximized; };
        }

        private void SetupUI()
        {
            _progressBar = new ProgressBar
            {
                Name = "progressBar",
                Style = ProgressBarStyle.Marquee,
                MarqueeAnimationSpeed = 30,
                Visible = false,
                Dock = DockStyle.Bottom,
                Height = 25
            };

            _lblLoading = new Label
            {
                Name = "lblLoading",
                Text = "Đang xử lý...",
                Dock = DockStyle.Bottom,
                Height = 25,
                TextAlign = ContentAlignment.MiddleCenter,
                BackColor = Color.LightYellow,
                Visible = false
            };

            Controls.Add(_progressBar);
            Controls.Add(_lblLoading);

            Text = "Kiểm tra dữ liệu Word - Excel";
            StartPosition = FormStartPosition.CenterScreen;
            WindowState = FormWindowState.Maximized;

            var tabControl = new TabControl
            {
                Name = "tabMain",
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 8, FontStyle.Bold),
                ItemSize = new Size(150, 30),
                SizeMode = TabSizeMode.Fixed
            };

            var tabCheck = new TabPage("Kiểm tra tờ trình");
            tabCheck.Font = new Font("Segoe UI", 9, FontStyle.Regular);
            SetupCheckTab(tabCheck);
            tabControl.TabPages.Add(tabCheck);

            var tabCreate = new TabPage("Tạo tờ trình");
            tabCreate.Font = new Font("Segoe UI", 9, FontStyle.Regular);
            SetupCreateTab(tabCreate);
            tabControl.TabPages.Add(tabCreate);

            var tabSearch = new TabPage("Tìm kiếm KH");
            tabSearch.Font = new Font("Segoe UI", 9, FontStyle.Regular);
            SetupSearchTab(tabSearch);
            tabControl.TabPages.Add(tabSearch);

            // Chuyển tab: file Excel (Khách hàng, Khoản nợ, TSĐB) đã chọn ở tab này → tab kia nếu tab kia còn trống
            tabControl.SelectedIndexChanged += (s, e) => DongBoFileExcelGiuaCacTab();

            Controls.Add(tabControl);
            // Fill dock sau cùng để thanh đang xử lý (Dock Bottom) không đè lên đáy tab
            tabControl.BringToFront();
        }
        /// <summary>
        /// Đồng bộ ô chọn file Excel (Khách hàng, Khoản nợ, TSĐB), Mã người liên quan và Mã KH giữa các tab
        /// "Kiểm tra tờ trình", "Tạo tờ trình", "Tìm kiếm KH": ô nào còn trống thì lấy giá trị từ ô tương ứng ở tab khác;
        /// ô đã có giá trị thì giữ nguyên.
        /// </summary>
        private void DongBoFileExcelGiuaCacTab()
        {
            static bool CoFile(TextBox? tb) => tb?.Tag switch
            {
                string[] arr => arr.Any(f => !string.IsNullOrWhiteSpace(f)),
                string s => !string.IsNullOrWhiteSpace(s),
                _ => false
            };

            TextBox? Tim(string ten) => Controls.Find(ten, true).FirstOrDefault() as TextBox;

            // Ô chọn file: nhóm ô tương ứng ở các tab
            foreach (var nhom in new[]
            {
                new[] { "txtKH", "txtKHCreate", "txtKHSearch" },
                new[] { "txtKhoanNo", "txtKhoanNoCreate", "txtKhoanNoSearch" },
                new[] { "txtTSBD", "txtTSBDCreate", "txtTSBDSearch" }
            })
            {
                var cacO = nhom.Select(Tim).Where(t => t != null).Select(t => t!).ToList();
                var nguon = cacO.FirstOrDefault(CoFile);
                if (nguon == null) continue;
                foreach (var o in cacO)
                    if (!CoFile(o)) { o.Text = nguon.Text; o.Tag = nguon.Tag; }
            }

            // Ô nhập chữ: Mã người liên quan, Mã KH
            foreach (var nhom in new[]
            {
                new[] { "txtMaNLQ", "txtMaKHVC", "txtMaNLQSearch" },
                new[] { "txtMaKH", "txtMaKHSearch" }
            })
            {
                var cacO = nhom.Select(Tim).Where(t => t != null).Select(t => t!).ToList();
                var nguon = cacO.FirstOrDefault(t => !string.IsNullOrWhiteSpace(t.Text));
                if (nguon == null) continue;
                foreach (var o in cacO)
                    if (string.IsNullOrWhiteSpace(o.Text)) o.Text = nguon.Text;
            }
        }

        private void SetupCheckTab(TabPage tab)
        {
            var tableLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 102,
                ColumnCount = 6,
                RowCount = 3,
                Padding = new Padding(0)
            };

            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 2

            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));

            var txtKhoanNo = new TextBox { Name = "txtKhoanNo", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKhoanNo = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var txtKH = new TextBox { Name = "txtKH", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKH = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };

            var txtTSBD = new TextBox { Name = "txtTSBD", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnTSBD = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var txtWord = new TextBox { Name = "txtWord", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnWord = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };

            var btnCheck = new Button
            {
                Text = "KIỂM TRA",
                Location = new Point(0, 3),
                Size = new Size(90, 26),
                Margin = new Padding(2),
                BackColor = Color.SteelBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnKhoanNo.Click += (s, e) => SelectExcelFile(txtKhoanNo, "Chọn file Khoản nợ");
            btnKH.Click += (s, e) => SelectExcelFile(txtKH, "Chọn file Khách hàng");
            btnTSBD.Click += (s, e) => SelectExcelFileTSDB(txtTSBD, "Chọn file TSĐB");
            // Luôn hiển thị; xuất báo cáo cho tờ trình Word hoặc PDF (bản đã duyệt)
            var btnBaoCao = new Button
            {
                Name = "btnBaoCao",
                Text = "XUẤT BÁO CÁO",
                Location = new Point(96, 3),
                Size = new Size(110, 26),
                Margin = new Padding(2),
                BackColor = Color.SeaGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnWord.Click += (s, e) => SelectWordFile(txtWord);
            btnCheck.Click += BtnCheck_Click;
            btnBaoCao.Click += BtnBaoCao_Click;

            tableLayout.Controls.Add(new Label { Text = "Khách hàng:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 0);
            tableLayout.Controls.Add(txtKH, 1, 0);
            tableLayout.Controls.Add(btnKH, 2, 0);
            tableLayout.Controls.Add(new Label { Text = "Khoản nợ:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 0);
            tableLayout.Controls.Add(txtKhoanNo, 4, 0);
            tableLayout.Controls.Add(btnKhoanNo, 5, 0);

            tableLayout.Controls.Add(new Label { Text = "TSĐB:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 1);
            tableLayout.Controls.Add(txtTSBD, 1, 1);
            tableLayout.Controls.Add(btnTSBD, 2, 1);
            tableLayout.Controls.Add(new Label { Text = "File Word, PDF:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 1);
            tableLayout.Controls.Add(txtWord, 4, 1);
            tableLayout.Controls.Add(btnWord, 5, 1);
            // Nút nằm sát ngay sau ô Mã người liên quan
            var btnCheckHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(2, 0, 0, 0) };
            btnCheckHost.Controls.Add(btnCheck);
            btnCheckHost.Controls.Add(btnBaoCao);
            tableLayout.Controls.Add(btnCheckHost, 2, 2);
            tableLayout.SetColumnSpan(btnCheckHost, 3);

            // Mã KH vợ/chồng, người liên quan: lấy thêm thẻ tín dụng của họ để so với tờ trình
            var txtMaNLQ = new TextBox
            {
                Name = "txtMaNLQ",
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                PlaceholderText = "Nhiều mã cách nhau bởi dấu phẩy"
            };
            tableLayout.Controls.Add(new Label { Text = "Mã người liên quan:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 2);
            tableLayout.Controls.Add(txtMaNLQ, 1, 2);

            var dgv = new DataGridView
            {
                Name = "dgvResult",
                Location = new Point(0, 0),
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AllowUserToAddRows = false,
                ReadOnly = true,
                ScrollBars = ScrollBars.None,
                ColumnHeadersVisible = false,
                BackgroundColor = SystemColors.AppWorkspace,
                BorderStyle = BorderStyle.None
            };

            dgv.Columns.Add("colFile", "File Word");
            dgv.Columns.Add("colTruong", "Trường kiểm tra");
            dgv.Columns.Add("colWord", "Giá trị Word");
            dgv.Columns.Add("colExcel", "Giá trị Excel");
            dgv.Columns.Add("colKetQua", "Kết quả");

            dgv.Columns["colFile"].FillWeight = 18;
            dgv.Columns["colTruong"].FillWeight = 15;
            dgv.Columns["colWord"].FillWeight = 32;
            dgv.Columns["colExcel"].FillWeight = 25;
            dgv.Columns["colKetQua"].FillWeight = 10;

            // Đặt MinimumWidth để tránh cột quá nhỏ
            dgv.Columns["colFile"].MinimumWidth = 100;
            dgv.Columns["colTruong"].MinimumWidth = 80;
            dgv.Columns["colWord"].MinimumWidth = 150;
            dgv.Columns["colExcel"].MinimumWidth = 120;
            dgv.Columns["colKetQua"].MinimumWidth = 60;

            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

            // Phần nhập neo trên, bảng kết quả lấp phần còn lại — không bị che khi đổi kích thước
            tab.Padding = new Padding(10, 5, 10, 10);
            tab.Controls.Add(tableLayout);
            var gridFrame = BuildSmoothScrollGrid(dgv);
            tab.Controls.Add(gridFrame);
            // Control Fill phải đứng đầu z-order để được dock sau cùng, nếu không phần nhập (Dock Top) sẽ đè lên bảng
            gridFrame.BringToFront();

            tab.PerformLayout();
        }

        /// <summary>
        /// DataGridView chỉ cuộn theo nguyên dòng nên cuộn tới cuối hay dư khoảng trắng (nhất là khi có dòng cao nhiều hàng chữ).
        /// Bọc lưới: lưới cao bằng toàn bộ nội dung nằm trong panel tự cuộn theo pixel; tiêu đề cột là một lưới riêng cố định ở trên.
        /// </summary>
        private static Control BuildSmoothScrollGrid(DataGridView body)
        {
            var header = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToResizeColumns = false,
                AllowUserToResizeRows = false,
                ReadOnly = true,
                ScrollBars = ScrollBars.None,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing,
                BackgroundColor = SystemColors.Control,
                BorderStyle = BorderStyle.None,
                TabStop = false
            };
            var headerHost = new Panel { Dock = DockStyle.Top, Height = header.ColumnHeadersHeight };
            headerHost.Controls.Add(header);

            var bodyHost = new NoJumpScrollPanel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = SystemColors.AppWorkspace };
            bodyHost.Controls.Add(body);

            var frame = new Panel { Dock = DockStyle.Fill, BorderStyle = BorderStyle.FixedSingle };
            frame.Controls.Add(bodyHost);
            frame.Controls.Add(headerHost);
            bodyHost.BringToFront();

            bool busy = false, pending = false;

            void SyncHeader()
            {
                bool same = header.Columns.Count == body.Columns.Count;
                for (int i = 0; same && i < body.Columns.Count; i++)
                    same = header.Columns[i].Name == body.Columns[i].Name && header.Columns[i].HeaderText == body.Columns[i].HeaderText;
                if (!same)
                {
                    header.Columns.Clear();
                    foreach (DataGridViewColumn c in body.Columns)
                        header.Columns.Add(new DataGridViewTextBoxColumn
                        {
                            Name = c.Name,
                            HeaderText = c.HeaderText,
                            SortMode = DataGridViewColumnSortMode.NotSortable,
                            MinimumWidth = 2
                        });
                }
                header.RowHeadersVisible = body.RowHeadersVisible;
                header.RowHeadersWidth = Math.Max(4, body.RowHeadersWidth);
                for (int i = 0; i < body.Columns.Count; i++)
                {
                    header.Columns[i].Visible = body.Columns[i].Visible;
                    header.Columns[i].Width = Math.Max(2, body.Columns[i].Width);
                }
                headerHost.Height = header.ColumnHeadersHeight;
            }

            void Relayout()
            {
                if (busy) return;
                busy = true;
                try
                {
                    // Lặp vài lần: thanh cuộn hiện/ẩn làm đổi chiều rộng → đổi số hàng chữ → đổi chiều cao
                    for (int pass = 0; pass < 3; pass++)
                    {
                        int w = bodyHost.ClientSize.Width;
                        if (body.Width != w) body.Width = w;
                        int rowsH = body.Rows.GetRowsHeight(DataGridViewElementStates.Visible);
                        int h = Math.Max(rowsH, bodyHost.ClientSize.Height);
                        if (body.Height != h) body.Height = h;
                        if (bodyHost.ClientSize.Width == w) break;
                    }
                    SyncHeader();
                }
                finally { busy = false; }
            }

            void QueueRelayout()
            {
                if (pending || !bodyHost.IsHandleCreated) return;
                pending = true;
                bodyHost.BeginInvoke(() => { pending = false; Relayout(); });
            }

            bodyHost.Resize += (s, e) => Relayout();
            body.RowsAdded += (s, e) => QueueRelayout();
            body.RowsRemoved += (s, e) => QueueRelayout();
            body.RowHeightChanged += (s, e) => QueueRelayout();
            body.ColumnAdded += (s, e) => QueueRelayout();
            body.ColumnRemoved += (s, e) => QueueRelayout();
            body.ColumnWidthChanged += (s, e) => { if (!busy) SyncHeader(); };
            body.RowHeadersWidthChanged += (s, e) => { if (!busy) SyncHeader(); };
            bodyHost.HandleCreated += (s, e) => QueueRelayout();

            body.MouseWheel += (s, e) =>
            {
                if (e is HandledMouseEventArgs he) he.Handled = true;
                int step = SystemInformation.MouseWheelScrollLines * 20 * e.Delta / 120;
                int y = -bodyHost.AutoScrollPosition.Y - step;
                bodyHost.AutoScrollPosition = new Point(0, Math.Max(0, y));
            };

            // Di chuyển bằng phím mũi tên: cuộn panel cho dòng đang chọn hiện ra
            body.CurrentCellChanged += (s, e) =>
            {
                if (body.CurrentCell == null) return;
                var r = body.GetRowDisplayRectangle(body.CurrentCell.RowIndex, false);
                int top = r.Top + body.Top;
                int view = bodyHost.ClientSize.Height;
                int cur = -bodyHost.AutoScrollPosition.Y;
                if (top < 0) bodyHost.AutoScrollPosition = new Point(0, cur + top);
                else if (top + r.Height > view) bodyHost.AutoScrollPosition = new Point(0, cur + top + r.Height - view);
            };

            return frame;
        }

        private sealed class NoJumpScrollPanel : Panel
        {
            // Mặc định panel cuộn về đầu lưới mỗi khi lưới nhận focus (bấm chuột) → giữ nguyên vị trí cuộn
            protected override Point ScrollToControl(Control activeControl) => DisplayRectangle.Location;
        }

        private void SelectExcelFile(TextBox txt, string title)
        {
            using var ofd = new OpenFileDialog { Filter = "Excel|*.xlsx", Title = title };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                txt.Text = Path.GetFileName(ofd.FileName);
                txt.Tag = ofd.FileName;
            }
        }

        private void SelectExcelFileTSDB(TextBox txt, string title)
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Excel|*.xlsx",
                Title = title,
                Multiselect = title.Contains("TSĐB")  // Cho phép chọn nhiều file TSBD
            };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                if (ofd.FileNames.Length > 1)
                {
                    txt.Text = string.Join("; ", ofd.FileNames.Select(Path.GetFileName));
                    txt.Tag = ofd.FileNames;
                }
                else
                {
                    txt.Text = Path.GetFileName(ofd.FileName);
                    txt.Tag = ofd.FileName;
                }
            }
        }

        private void SelectWordFile(TextBox txt)
        {
            using var ofd = new OpenFileDialog { Filter = "Tờ trình (*.docx;*.doc;*.pdf)|*.docx;*.doc;*.pdf|Word 2007+ (*.docx)|*.docx|Word 97-2003 (*.doc)|*.doc|PDF (*.pdf)|*.pdf", Multiselect = true, Title = "Chọn file tờ trình (Word/PDF)" };
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                txt.Text = string.Join("; ", ofd.FileNames.Select(Path.GetFileName));
                txt.Tag = ofd.FileNames;
            }
        }

        private void SetupCreateTab(TabPage tab)
        {
            var tableLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 160,
                ColumnCount = 6,
                RowCount = 5,
                Padding = new Padding(0),   // giống tab Kiểm tra tờ trình để ô chọn file không bị nhảy khi chuyển tab
                GrowStyle = TableLayoutPanelGrowStyle.FixedSize
            };

            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 2

            for (int i = 0; i < 5; i++)
                tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));

            // Row 1: Khách hàng + Khoản nợ
            var txtKH = new TextBox { Name = "txtKHCreate", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKH = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            btnKH.Click += (s, e) => SelectExcelFile(txtKH, "Chọn file Khách hàng");

            var txtKhoanNo = new TextBox { Name = "txtKhoanNoCreate", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKhoanNo = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            btnKhoanNo.Click += (s, e) => SelectExcelFile(txtKhoanNo, "Chọn file Khoản nợ");

            // Row 2: TSĐB + Mẫu tờ trình
            var txtTSBD = new TextBox { Name = "txtTSBDCreate", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnTSBD = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            btnTSBD.Click += (s, e) => SelectExcelFileTSDB(txtTSBD, "Chọn file TSĐB");

            var cboTemplate = new ComboBox
            {
                Name = "cboTemplate",
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                DropDownStyle = ComboBoxStyle.DropDownList
            };
            cboTemplate.Items.AddRange(MauToTrinhInfo.TenMau);
            cboTemplate.SelectedIndex = 5;

            // Row 3: Mã KH + Ngày dư nợ (tạm tính đến ngày trên tờ trình)
            var txtMaKH = new TextBox { Name = "txtMaKH", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var dtpNgayDuNo = new DateTimePicker
            {
                Name = "dtpNgayDuNo",
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "dd/MM/yyyy",
                Value = DateTime.Today,
                ShowCheckBox = false
            };

            var btnFont = new Font("Segoe UI", 9, FontStyle.Bold);
            var btnTextWidth = TextRenderer.MeasureText("TẠO TỜ TRÌNH", btnFont).Width + 28;
            var btnCreate = new Button
            {
                Text = "TẠO TỜ TRÌNH",
                Dock = DockStyle.Left,
                Width = btnTextWidth,
                Margin = new Padding(2),
                BackColor = Color.SeaGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = btnFont
            };
            btnCreate.Click += BtnCreate_Click;
            var btnHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
            btnHost.Controls.Add(btnCreate);

            // Add controls Row 1
            tableLayout.Controls.Add(new Label { Text = "Khách hàng:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 0);
            tableLayout.Controls.Add(txtKH, 1, 0);
            tableLayout.Controls.Add(btnKH, 2, 0);
            tableLayout.Controls.Add(new Label { Text = "Khoản nợ:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 0);
            tableLayout.Controls.Add(txtKhoanNo, 4, 0);
            tableLayout.Controls.Add(btnKhoanNo, 5, 0);

            // Add controls Row 2
            tableLayout.Controls.Add(new Label { Text = "TSĐB:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 1);
            tableLayout.Controls.Add(txtTSBD, 1, 1);
            tableLayout.Controls.Add(btnTSBD, 2, 1);
            tableLayout.Controls.Add(new Label { Text = "Mẫu tờ trình:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 1);
            tableLayout.Controls.Add(cboTemplate, 4, 1);
            tableLayout.SetColumnSpan(cboTemplate, 2);

            // Row 3 — Mã KH + Ngày dư nợ
            tableLayout.Controls.Add(new Label { Text = "Mã KH:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 2);
            tableLayout.Controls.Add(txtMaKH, 1, 2);
            tableLayout.Controls.Add(new Label
            {
                Text = "Ngày dư nợ:",
                Anchor = AnchorStyles.Left,
                AutoSize = true
            }, 3, 2);
            tableLayout.Controls.Add(dtpNgayDuNo, 4, 2);
            tableLayout.SetColumnSpan(dtpNgayDuNo, 2);

            // Row 4 — Mã người liên quan (mẫu 01, 02, 05, 06, 07): lấy thêm thẻ tín dụng của người liên quan
            var lblMaKHVC = new Label { Text = "Mã người liên quan:", Anchor = AnchorStyles.Left, AutoSize = true };
            var txtMaKHVC = new TextBox { Name = "txtMaKHVC", Dock = DockStyle.Fill, Margin = new Padding(2) };
            tableLayout.Controls.Add(lblMaKHVC, 0, 3);
            tableLayout.Controls.Add(txtMaKHVC, 1, 3);

            // Row 5 — nút tạo
            tableLayout.Controls.Add(btnHost, 1, 4);
            tableLayout.SetColumnSpan(btnHost, 2);

            void UpdateVoChongRow()
            {
                bool show = HasVoChongInput(cboTemplate.SelectedItem?.ToString());
                lblMaKHVC.Visible = show;
                txtMaKHVC.Visible = show;
                tableLayout.RowStyles[3].Height = show ? 32 : 0;
                tableLayout.Height = show ? 160 : 128;
            }
            cboTemplate.SelectedIndexChanged += (s, e) => UpdateVoChongRow();
            UpdateVoChongRow();

            // Cùng padding của tab với tab Kiểm tra tờ trình để ô nhập không bị lệch khi chuyển tab
            tab.Padding = new Padding(10, 5, 10, 10);
            tab.Controls.Add(tableLayout);
        }


        private void SetupSearchTab(TabPage tab)
        {
            // Cùng bố cục với tab Kiểm tra tờ trình: chọn file Excel (Khách hàng, Khoản nợ, TSĐB) rồi tra cứu theo mã KH
            var tableLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 102,
                ColumnCount = 6,
                RowCount = 3,
                Padding = new Padding(0)
            };

            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 1
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 120));   // Label 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));    // Input 2
            tableLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 70));   // Button 2

            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            tableLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));

            var txtKH = new TextBox { Name = "txtKHSearch", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKH = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var txtKhoanNo = new TextBox { Name = "txtKhoanNoSearch", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnKhoanNo = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var txtTSBD = new TextBox { Name = "txtTSBDSearch", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var btnTSBD = new Button { Text = "Chọn", Dock = DockStyle.Fill, Margin = new Padding(2) };
            var txtMaKH = new TextBox
            {
                Name = "txtMaKHSearch",
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                PlaceholderText = "Nhiều mã cách nhau bởi dấu phẩy"
            };
            var txtMaNLQ = new TextBox
            {
                Name = "txtMaNLQSearch",
                Dock = DockStyle.Fill,
                Margin = new Padding(2),
                PlaceholderText = "Nhiều mã cách nhau bởi dấu phẩy"
            };

            var btnSearch = new Button
            {
                Name = "btnSearchKH",
                Text = "TÌM KIẾM",
                Location = new Point(0, 3),
                Size = new Size(90, 26),
                Margin = new Padding(2),
                BackColor = Color.SteelBlue,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };

            btnKH.Click += (s, e) => SelectExcelFile(txtKH, "Chọn file Khách hàng");
            btnKhoanNo.Click += (s, e) => SelectExcelFile(txtKhoanNo, "Chọn file Khoản nợ");
            btnTSBD.Click += (s, e) => SelectExcelFileTSDB(txtTSBD, "Chọn file TSĐB");
            var btnXuatExcel = new Button
            {
                Name = "btnXuatExcelKH",
                Text = "XUẤT EXCEL",
                Location = new Point(96, 3),
                Size = new Size(110, 26),
                Margin = new Padding(2),
                BackColor = Color.SeaGreen,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnSearch.Click += BtnSearch_Click;
            btnXuatExcel.Click += BtnXuatExcelTraCuu_Click;
            txtMaKH.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; BtnSearch_Click(s, e); } };
            txtMaNLQ.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; BtnSearch_Click(s, e); } };

            tableLayout.Controls.Add(new Label { Text = "Khách hàng:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 0);
            tableLayout.Controls.Add(txtKH, 1, 0);
            tableLayout.Controls.Add(btnKH, 2, 0);
            tableLayout.Controls.Add(new Label { Text = "Khoản nợ:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 0);
            tableLayout.Controls.Add(txtKhoanNo, 4, 0);
            tableLayout.Controls.Add(btnKhoanNo, 5, 0);

            tableLayout.Controls.Add(new Label { Text = "TSĐB:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 1);
            tableLayout.Controls.Add(txtTSBD, 1, 1);
            tableLayout.Controls.Add(btnTSBD, 2, 1);
            tableLayout.Controls.Add(new Label { Text = "Mã KH:", Anchor = AnchorStyles.Left, AutoSize = true }, 3, 1);
            tableLayout.Controls.Add(txtMaKH, 4, 1);

            tableLayout.Controls.Add(new Label { Text = "Mã người liên quan:", Anchor = AnchorStyles.Left, AutoSize = true }, 0, 2);
            tableLayout.Controls.Add(txtMaNLQ, 1, 2);
            var btnHost = new Panel { Dock = DockStyle.Fill, Margin = new Padding(2, 0, 0, 0) };
            btnHost.Controls.Add(btnSearch);
            btnHost.Controls.Add(btnXuatExcel);
            tableLayout.Controls.Add(btnHost, 2, 2);
            tableLayout.SetColumnSpan(btnHost, 3);

            var dgv = new DataGridView
            {
                Name = "dgvSearch",
                Location = new Point(0, 0),
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AllowUserToAddRows = false,
                ReadOnly = true,
                ScrollBars = ScrollBars.None,
                ColumnHeadersVisible = false,
                BackgroundColor = SystemColors.AppWorkspace,
                BorderStyle = BorderStyle.None
            };
            dgv.Columns.Add("MaKH", "Mã KH");
            dgv.Columns.Add("Truong", "Trường thông tin");
            dgv.Columns.Add("GiaTriExcel", "Giá trị Excel");
            dgv.Columns["MaKH"].FillWeight = 17;
            dgv.Columns["Truong"].FillWeight = 25;
            dgv.Columns["GiaTriExcel"].FillWeight = 58;

            // Cùng padding và cách dựng khung như tab Kiểm tra tờ trình
            tab.Padding = new Padding(10, 5, 10, 10);
            tab.Controls.Add(tableLayout);
            var gridFrame = BuildSmoothScrollGrid(dgv);
            tab.Controls.Add(gridFrame);
            gridFrame.BringToFront();
            tab.PerformLayout();
        }

        /// <summary>Tìm kiếm KH: đọc 3 file Excel đã chọn, lọc theo mã KH rồi hiển thị toàn bộ thông tin (chỉ giá trị Excel).</summary>
        private async void BtnSearch_Click(object? sender, EventArgs e) => await TimKiemAsync();

        /// <summary>Kết quả tìm kiếm gần nhất (dữ liệu Excel) và khóa các ô nhập tương ứng — dùng cho nút Xuất Excel.</summary>
        private List<CustomerData> _searchResults = new();
        private string _searchKey = "";

        private string CurrentSearchKey()
        {
            string Tag(string name)
            {
                var tag = (Controls.Find(name, true).FirstOrDefault() as TextBox)?.Tag;
                return tag is string[] arr ? string.Join("|", arr) : tag as string ?? "";
            }
            string Text(string name) => (Controls.Find(name, true).FirstOrDefault() as TextBox)?.Text.Trim() ?? "";
            return string.Join("#", Tag("txtKhoanNoSearch"), Tag("txtKHSearch"), Tag("txtTSBDSearch"),
                Text("txtMaKHSearch"), Text("txtMaNLQSearch"));
        }

        /// <summary>Xuất kết quả tìm kiếm ra Excel theo cùng mẫu "Theo dõi tờ trình SBA" như nút Xuất báo cáo; trường không có thì để trống.</summary>
        private async void BtnXuatExcelTraCuu_Click(object? sender, EventArgs e)
        {
            try
            {
                if ((_searchResults.Count == 0 || _searchKey != CurrentSearchKey()) && !await TimKiemAsync())
                    return;
                if (_searchResults.Count == 0)
                {
                    MessageBox.Show("Không có khách hàng nào để xuất.");
                    return;
                }

                var items = new List<BaoCaoKhachHang>();
                foreach (var kh in _searchResults)
                {
                    var item = new BaoCaoKhachHang { Word = new CustomerData(), Excel = kh };
                    var loans = kh.Loans?
                        .Where(l => (l.TheoMaKH || !string.IsNullOrEmpty(l.SoHDTD)) && l.SoHDTD != "TTD")
                        .ToList() ?? new List<LoanData>();
                    if (loans.Count == 0 && kh.LoanTheoMaKH != null) loans.Add(kh.LoanTheoMaKH);
                    foreach (var l in loans)
                        item.Loans.Add((new LoanData(), l));
                    items.Add(item);
                }

                var templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Templates", "Theo dõi tờ trình SBA.xlsx");
                if (!File.Exists(templatePath))
                {
                    MessageBox.Show($"Không tìm thấy file mẫu báo cáo:\n{templatePath}");
                    return;
                }

                using var sfd = new SaveFileDialog
                {
                    Filter = "Excel|*.xlsx",
                    FileName = $"Tra cứu KH_{DateTime.Now:dd-MM-yyyy}.xlsx"
                };
                if (sfd.ShowDialog() != DialogResult.OK) return;

                BaoCaoService.Export(templatePath, sfd.FileName, items, boCotToTrinh: true);
                Process.Start(new ProcessStartInfo(sfd.FileName) { UseShellExecute = true });
            }
            catch (IOException)
            {
                MessageBox.Show("File Excel đang được mở. Vui lòng đóng file và thử lại.");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi xuất Excel: {ex.Message}");
            }
        }

        private async Task<bool> TimKiemAsync()
        {
            var txtKH = Controls.Find("txtKHSearch", true).FirstOrDefault() as TextBox;
            var txtKhoanNo = Controls.Find("txtKhoanNoSearch", true).FirstOrDefault() as TextBox;
            var txtTSBD = Controls.Find("txtTSBDSearch", true).FirstOrDefault() as TextBox;
            var txtMaKH = Controls.Find("txtMaKHSearch", true).FirstOrDefault() as TextBox;
            var txtMaNLQ = Controls.Find("txtMaNLQSearch", true).FirstOrDefault() as TextBox;
            var dgv = Controls.Find("dgvSearch", true).FirstOrDefault() as DataGridView;
            if (dgv == null) return false;

            var khoanNoFile = txtKhoanNo?.Tag as string ?? "";
            var khFile = txtKH?.Tag as string;
            var tsbdFiles = txtTSBD?.Tag as string[] ?? (txtTSBD?.Tag is string s ? new[] { s } : null);

            static string[] TachMa(string? text) => (text ?? "")
                .Split(new[] { ',', ';', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(m => m.Trim()).Where(m => m.Length > 0).ToArray();

            var maKHList = TachMa(txtMaKH?.Text);
            if (string.IsNullOrEmpty(khoanNoFile))
            {
                MessageBox.Show("Vui lòng chọn file Khoản nợ!", "Thiếu file", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            if (maKHList.Length == 0)
            {
                MessageBox.Show("Vui lòng nhập mã khách hàng!", "Thiếu thông tin", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var maKHFilter = new HashSet<string>(maKHList, StringComparer.OrdinalIgnoreCase);
            var maNLQ = TachMa(txtMaNLQ?.Text).Where(m => !maKHFilter.Contains(m)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var khoanNoFilter = new HashSet<string>(maKHFilter.Concat(maNLQ), StringComparer.OrdinalIgnoreCase);

            var hdvayFiles = tsbdFiles?.Where(f => Path.GetFileName(f).ToUpper().Contains("HDVAY")).ToArray() ?? Array.Empty<string>();
            var tsbdOnlyFiles = tsbdFiles?.Where(f => !Path.GetFileName(f).ToUpper().Contains("HDVAY")).ToArray() ?? Array.Empty<string>();

            dgv.Rows.Clear();
            _progressBar.Style = ProgressBarStyle.Continuous;
            _progressBar.Value = 0;
            _progressBar.Visible = true;
            _lblLoading.Visible = true;

            try
            {
                int totalSteps = 3, step = 0;

                UpdateProgress(++step, totalSteps, "Đang đọc file Khoản nợ...");
                var khoanNoTask = Task.Run(() => _excelService.ReadCustomers(khoanNoFile, khoanNoFilter));
                var hdvayTask = Task.Run(() =>
                {
                    var data = new List<HDVayTSBD>();
                    foreach (var file in hdvayFiles)
                        data.AddRange(_excelService.ReadHDVayTSBD(file, maKHFilter));
                    return data;
                });
                await Task.WhenAll(khoanNoTask, hdvayTask);
                var excelData = khoanNoTask.Result;
                var hdvayData = hdvayTask.Result;
                WarnMissingLoanColumns(khoanNoFile);

                // Thẻ của người liên quan tính vào KH (giống tab Kiểm tra tờ trình)
                if (maNLQ.Count > 0)
                {
                    var related = excelData.Where(c => maNLQ.Contains(c.MaKH)).ToList();
                    var notFound = maNLQ.Where(m => related.All(r => !r.MaKH.Equals(m, StringComparison.OrdinalIgnoreCase))).ToList();
                    foreach (var main in excelData.Where(c => maKHFilter.Contains(c.MaKH)))
                        foreach (var r in related)
                            MergeRelatedCards(main, r);
                    excelData.RemoveAll(c => maNLQ.Contains(c.MaKH));
                    if (notFound.Count > 0)
                        MessageBox.Show($"Không tìm thấy dư nợ của mã người liên quan: {string.Join(", ", notFound)} trong file Khoản nợ.",
                            "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                UpdateProgress(++step, totalSteps, "Đang đọc file Khách hàng và TSĐB...");
                var followTasks = new List<Task>();
                if (!string.IsNullOrEmpty(khFile))
                    followTasks.Add(Task.Run(() => _excelService.ReadCustomerInfo(khFile, excelData, maKHFilter)));
                foreach (var file in tsbdOnlyFiles)
                {
                    var f = file;
                    followTasks.Add(Task.Run(() =>
                    {
                        lock (excelData) { _excelService.ReadTSBD(f, excelData, maKHFilter); }
                    }));
                }
                if (followTasks.Count > 0)
                    await Task.WhenAll(followTasks);

                UpdateProgress(++step, totalSteps, "Đang hiển thị kết quả...");
                var ctx = new SoSanhContext(excelData, hdvayData, khoanNoFile, _excelService);
                var timThay = maKHList
                    .Select(m => excelData.FirstOrDefault(c => c.MaKH.Equals(m, StringComparison.OrdinalIgnoreCase)))
                    .ToList();

                _searchResults = timThay.Where(c => c != null).Select(c => c!).ToList();
                _searchKey = CurrentSearchKey();
                TraCuuKhachHang.HienThi(dgv, _searchResults, ctx);
                for (int i = 0; i < maKHList.Length; i++)
                    if (timThay[i] == null) TraCuuKhachHang.ThongBaoKhongThay(dgv, maKHList[i]);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi: {ex.Message}");
                return false;
            }
            finally
            {
                _progressBar.Visible = false;
                _lblLoading.Visible = false;
            }
        }

        private void WarnMissingLoanColumns(string khoanNoFile)
        {
            var missing = _excelService.LastMissingLoanColumns;
            if (missing.Count == 0) return;

            var tenCot = new Dictionary<string, string>
            {
                ["HUB_MAX"] = "Tên bộ phận",
                ["CBXLN"] = "CBXLN",
                ["VALUE_DT"] = "Ngày ký",
                ["MATURITY_DT"] = "Thời hạn",
                ["COMMITMENT_ID"] = "Số HĐTD",
                ["CARD_CDE"] = "Thẻ tín dụng"
            };
            var lines = missing.Select(c => $"  • {c} ({(tenCot.TryGetValue(c, out var t) ? t : c)})");
            MessageBox.Show(
                $"File Khoản nợ \"{Path.GetFileName(khoanNoFile)}\" thiếu cột:\n{string.Join("\n", lines)}\n\nCác trường tương ứng sẽ để trống.",
                "Thiếu cột trong file Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <summary>
        /// Thêm thẻ tín dụng của vợ/chồng / người liên quan vào KH (cộng cả tổng thẻ và tổng nghĩa vụ).
        /// </summary>
        private static void MergeRelatedCards(CustomerData customer, CustomerData related)
        {
            customer.TheTinDungs ??= new List<TheTinDungData>();
            foreach (var the in related.TheTinDungs ?? new List<TheTinDungData>())
            {
                if (customer.TheTinDungs.Any(t => t.SoHopDong == the.SoHopDong)) continue;
                if (string.IsNullOrEmpty(the.MaKHChuThe)) the.MaKHChuThe = related.MaKH;
                customer.TheTinDungs.Add(the);
                customer.TheTinDung_NoGoc += the.NoGoc;
                customer.TheTinDung_LaiPhi += the.LaiPhi;
                customer.TheTinDung_Tong += the.Tong;
                customer.TongDuNo += the.Tong;
            }
        }

        /// <summary>
        /// Mẫu 06: thêm thẻ tín dụng của vợ/chồng vào tờ trình (khoản vay của vợ/chồng không gộp).
        /// </summary>
        private static void MergeVoChong(CustomerData customer, CustomerData spouse)
        {
            MergeRelatedCards(customer, spouse);

            if (!string.IsNullOrWhiteSpace(spouse.TenKH))
                customer.VoChong_Ten = spouse.TenKH.Trim();
            customer.VoChong_MaKH = spouse.MaKH ?? "";
            customer.VoChong_GioiTinh = spouse.GioiTinh ?? "";
            // Format cũ mẫu 05/06: Tên – Năm sinh – Mã khách hàng: …
            var tenVC = WordGenerator.ToTitleCaseVi(spouse.TenKH);
            var parts = new[] { tenVC, spouse.NamSinh_ThanhLap }
                .Where(p => !string.IsNullOrWhiteSpace(p));
            var maPart = string.IsNullOrWhiteSpace(spouse.MaKH) ? "" : $"Mã khách hàng: {spouse.MaKH}";
            customer.VoChong_DDPL = string.Join(" – ", parts.Concat(string.IsNullOrEmpty(maPart) ? Array.Empty<string>() : new[] { maPart }));
        }

        /// <summary>Mẫu 01/02/05/06/07: hiện ô Mã người liên quan để cộng thẻ tín dụng của họ vào tờ trình.</summary>
        private static bool HasVoChongInput(string? templateName) =>
            templateName != null && (templateName.Contains("QTXLN.01") || templateName.Contains("QTXLN.02")
                || templateName.Contains("QTXLN.05") || templateName.Contains("QTXLN.06")
                || templateName.Contains("QTXLN.07"));

        /// <summary>
        /// Mẫu 06: KH chính + NLQ đều cá nhân. Mẫu 07: KH chính DN, NLQ (nếu có) cá nhân.
        /// </summary>
        private static bool KiemTraLoaiKhTheoMau(
            MauToTrinhId mau, CustomerData khChinh, string maNLQ, CustomerData? nlq)
        {
            if (mau is not (MauToTrinhId.Mau06 or MauToTrinhId.Mau07))
                return true;

            static bool LaDn(CustomerData c) =>
                c.LoaiKH == "DoanhNghiep" || ExcelService.DetectLoaiKH("", c.TenKH) == "DoanhNghiep";

            static string MoTa(CustomerData c) =>
                $"{c.TenKH} (mã {c.MaKH}) — {(LaDn(c) ? "doanh nghiệp" : "cá nhân")}";

            if (mau == MauToTrinhId.Mau06)
            {
                if (LaDn(khChinh))
                {
                    MessageBox.Show(
                        $"Mẫu 06 dành cho khách hàng cá nhân.\nMã KH chính đang là doanh nghiệp:\n{MoTa(khChinh)}\n\nVui lòng chọn mẫu 07 hoặc nhập đúng mã KH cá nhân.",
                        "Sai loại khách hàng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (!string.IsNullOrEmpty(maNLQ))
                {
                    if (nlq == null)
                    {
                        MessageBox.Show(
                            $"Không tìm thấy mã người liên quan {maNLQ} trong file Khoản nợ để kiểm tra loại KH.",
                            "Sai mã người liên quan", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (LaDn(nlq))
                    {
                        MessageBox.Show(
                            $"Mẫu 06: mã người liên quan phải là cá nhân.\nĐang là doanh nghiệp:\n{MoTa(nlq)}",
                            "Sai loại khách hàng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                }
            }
            else // Mau07
            {
                if (!LaDn(khChinh))
                {
                    MessageBox.Show(
                        $"Mẫu 07 dành cho khách hàng doanh nghiệp.\nMã KH chính đang là cá nhân:\n{MoTa(khChinh)}\n\nVui lòng chọn mẫu 06 hoặc nhập đúng mã KH doanh nghiệp.",
                        "Sai loại khách hàng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
                if (!string.IsNullOrEmpty(maNLQ))
                {
                    if (nlq == null)
                    {
                        MessageBox.Show(
                            $"Không tìm thấy mã người liên quan {maNLQ} trong file Khoản nợ để kiểm tra loại KH.",
                            "Sai mã người liên quan", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                    if (LaDn(nlq))
                    {
                        MessageBox.Show(
                            $"Mẫu 07: mã người liên quan phải là cá nhân.\nĐang là doanh nghiệp:\n{MoTa(nlq)}",
                            "Sai loại khách hàng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return false;
                    }
                }
            }

            return true;
        }

        private async void BtnCreate_Click(object? sender, EventArgs e)
        {
            var txtKH = Controls.Find("txtKHCreate", true).FirstOrDefault() as TextBox;
            var txtKhoanNo = Controls.Find("txtKhoanNoCreate", true).FirstOrDefault() as TextBox;
            var txtTSBD = Controls.Find("txtTSBDCreate", true).FirstOrDefault() as TextBox;
            var cboTemplate = Controls.Find("cboTemplate", true).FirstOrDefault() as ComboBox;
            var txtMaKH = Controls.Find("txtMaKH", true).FirstOrDefault() as TextBox;
            var dtpNgayDuNo = Controls.Find("dtpNgayDuNo", true).FirstOrDefault() as DateTimePicker;
            var lblStatus = Controls.Find("lblStatus", true).FirstOrDefault() as Label;

            var khFile = txtKH?.Tag as string;
            var khoanNoFile = txtKhoanNo?.Tag as string;
            var tsbdFiles = txtTSBD?.Tag as string[] ?? (txtTSBD?.Tag is string s ? new[] { s } : null);
            var maKH = txtMaKH?.Text.Trim() ?? "";
            var ngayDuNo = (dtpNgayDuNo?.Value ?? DateTime.Today).ToString("dd/MM/yyyy");
            var txtMaKHVC = Controls.Find("txtMaKHVC", true).FirstOrDefault() as TextBox;
            var maKHVC = HasVoChongInput(cboTemplate?.SelectedItem?.ToString())
                ? txtMaKHVC?.Text.Trim() ?? ""
                : "";

            if (string.IsNullOrEmpty(khoanNoFile))
            {
                MessageBox.Show("Vui lòng chọn file Khoản nợ!");
                return;
            }

            if (string.IsNullOrEmpty(maKH))
            {
                MessageBox.Show("Vui lòng nhập mã khách hàng!");
                return;
            }

            if (!string.IsNullOrEmpty(maKHVC) && maKHVC.Equals(maKH, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(
                    "Mã KH chính và Mã người liên quan phải khác nhau.\nVui lòng kiểm tra lại.",
                    "Trùng mã khách hàng", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var templateName = cboTemplate?.SelectedItem?.ToString() ?? "";

            _progressBar.Style = ProgressBarStyle.Continuous;
            _progressBar.Value = 0;
            _progressBar.Visible = true;
            _lblLoading.Visible = true;

            try
            {
                int totalSteps = 4;
                int currentStep = 0;

                // Bước 1: Đọc file Khoản nợ — chỉ đúng mã KH cần tạo
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file Khoản nợ...");
                var maKHSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { maKH };
                if (!string.IsNullOrEmpty(maKHVC)) maKHSet.Add(maKHVC);
                var excelData = await Task.Run(() => _excelService.ReadCustomers(khoanNoFile, maKHSet));
                WarnMissingLoanColumns(khoanNoFile);

                var customer = excelData.FirstOrDefault(c => c.MaKH.Equals(maKH, StringComparison.OrdinalIgnoreCase));
                if (customer == null)
                {
                    MessageBox.Show($"Không tìm thấy khách hàng mã {maKH}!");
                    return;
                }

                customer.LoaiToTrinh = templateName;

                // Bước 2: Đọc file Khách hàng (chỉ mã KH)
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file Khách hàng...");
                if (!string.IsNullOrEmpty(khFile))
                {
                    await Task.Run(() => _excelService.ReadCustomerInfo(khFile, excelData, maKHSet));
                }

                // Bổ sung nhận diện CN/DN theo tên nếu chưa có từ LHDN
                foreach (var c in excelData)
                {
                    if (c.LoaiKH != "DoanhNghiep")
                        c.LoaiKH = ExcelService.DetectLoaiKH("", c.TenKH);
                }

                // Mẫu 06/07: kiểm tra loại KH chính + người liên quan khớp mẫu
                var mauId = MauToTrinhInfo.TuTenFile(templateName);
                var spousePreview = string.IsNullOrEmpty(maKHVC)
                    ? null
                    : excelData.FirstOrDefault(c => c.MaKH.Equals(maKHVC, StringComparison.OrdinalIgnoreCase));
                if (!KiemTraLoaiKhTheoMau(mauId, customer, maKHVC, spousePreview))
                    return;

                customer.LoaiKH = mauId == MauToTrinhId.Mau07 ? "DoanhNghiep" : "CaNhan";

                // Bước 3: Đọc file TSBD + HDVAY (cả mã KH chính và người liên quan — ưu tiên tên có dấu từ cột Chủ TS)
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file TSĐB...");
                var hdvayData = new List<HDVayTSBD>();
                if (tsbdFiles != null)
                {
                    var tsbdTasks = tsbdFiles.Select(file => Task.Run(() =>
                    {
                        if (Path.GetFileName(file).ToUpper().Contains("HDVAY"))
                        {
                            var data = _excelService.ReadHDVayTSBD(file, maKHSet);
                            lock (hdvayData) { hdvayData.AddRange(data); }
                        }
                        else
                        {
                            lock (excelData) { _excelService.ReadTSBD(file, excelData, maKHSet); }
                        }
                    }));
                    await Task.WhenAll(tsbdTasks);
                }

                // Merge người liên quan sau TSĐB để dùng tên có dấu + giới tính đã cập nhật
                if (!string.IsNullOrEmpty(maKHVC))
                {
                    var spouse = excelData.FirstOrDefault(c => c.MaKH.Equals(maKHVC, StringComparison.OrdinalIgnoreCase));
                    if (spouse == null)
                        MessageBox.Show($"Không tìm thấy dư nợ của mã người liên quan {maKHVC} trong file Khoản nợ.\nTờ trình sẽ không có thẻ tín dụng của người liên quan.",
                            "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    else
                        MergeVoChong(customer, spouse);
                }

                // Đồng bộ Title Case với nội dung tờ trình (không dùng ALL CAPS từ Excel)
                var tenKH = SanitizeFileName(WordGenerator.ToTitleCaseVi(customer.TenKH));
                if (string.IsNullOrEmpty(tenKH)) tenKH = maKH;
                var saveDialog = new SaveFileDialog
                {
                    Filter = "Word|*.docx",
                    FileName = $"{templateName}_{tenKH}.docx"
                };
                if (saveDialog.ShowDialog() != DialogResult.OK)
                    return;

                // Bước 4: Tạo tờ trình (không mở lại file Khoản nợ — dùng cache LD)
                UpdateProgress(++currentStep, totalSteps, "Đang tạo tờ trình...");
                var templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Templates", $"{templateName}.docx");
                await Task.Run(() => _wordGenerator.GenerateToTrinh(
                    templatePath,
                    saveDialog.FileName,
                    customer,
                    _excelService,
                    khoanNoFile,
                    hdvayData,
                    ngayDuNo));

                if (lblStatus != null)
                    lblStatus.Text = $"Đã tạo: {Path.GetFileName(saveDialog.FileName)}";

                Process.Start(new ProcessStartInfo(saveDialog.FileName) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi: {ex.Message}");
            }
            finally
            {
                _progressBar.Visible = false;
                _lblLoading.Visible = false;
            }
        }

        private async void BtnCheck_Click(object? sender, EventArgs e) => await RunCheckAsync();

        /// <summary>Bộ file của lần kiểm tra gần nhất — xuất báo cáo dùng lại kết quả nếu file không đổi.</summary>
        private string _checkedFilesKey = "";

        private string CurrentCheckFilesKey()
        {
            string Tag(string name)
            {
                var tag = (Controls.Find(name, true).FirstOrDefault() as TextBox)?.Tag;
                return tag is string[] arr ? string.Join("|", arr) : tag as string ?? "";
            }
            var nlq = (Controls.Find("txtMaNLQ", true).FirstOrDefault() as TextBox)?.Text ?? "";
            return string.Join("#", Tag("txtKhoanNo"), Tag("txtKH"), Tag("txtTSBD"), Tag("txtWord"), nlq.Trim());
        }

        private async void BtnBaoCao_Click(object? sender, EventArgs e)
        {
            try
            {
                if (_checkedFilesKey != CurrentCheckFilesKey() && !await RunCheckAsync(yeuCauDayDu: false))
                    return;

                var items = BuildBaoCaoItems();
                if (items.Count == 0)
                {
                    MessageBox.Show("Không đọc được khách hàng nào trong tờ trình để thống kê.");
                    return;
                }

                var templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Templates", "Theo dõi tờ trình SBA.xlsx");
                if (!File.Exists(templatePath))
                {
                    MessageBox.Show($"Không tìm thấy file mẫu báo cáo:\n{templatePath}");
                    return;
                }

                using var sfd = new SaveFileDialog
                {
                    Filter = "Excel|*.xlsx",
                    FileName = $"Theo dõi tờ trình SBA_{DateTime.Now:dd-MM-yyyy}.xlsx"
                };
                if (sfd.ShowDialog() != DialogResult.OK) return;

                BaoCaoService.Export(templatePath, sfd.FileName, items);
                Process.Start(new ProcessStartInfo(sfd.FileName) { UseShellExecute = true });
            }
            catch (IOException)
            {
                MessageBox.Show("File báo cáo đang được mở. Vui lòng đóng file và thử lại.");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi xuất báo cáo: {ex.Message}");
            }
        }

        /// <summary>Ghép từng KH trên tờ trình với dữ liệu Excel, khoản vay khớp theo HĐTD như phần kiểm tra.</summary>
        private List<BaoCaoKhachHang> BuildBaoCaoItems()
        {
            var items = new List<BaoCaoKhachHang>();
            foreach (var (_, wordCustomers) in _wordData)
            {
                foreach (var word in wordCustomers ?? new List<CustomerData>())
                {
                    static string KeyKH(string? m) => (m ?? "").Trim().TrimStart('0');
                    var excel = _excelData.FirstOrDefault(x => KeyKH(x.MaKH) == KeyKH(word.MaKH));
                    var tenMau = MauToTrinhInfo.TenHienThi(word);
                    var item = new BaoCaoKhachHang
                    {
                        Word = word,
                        Excel = excel,
                        PhuongAn = Regex.Replace(tenMau, @"^BM-QTXLN\.\d+\.\s*(Tờ trình\s*)?", "", RegexOptions.IgnoreCase)
                    };
                    if (item.PhuongAn.Length > 0)
                        item.PhuongAn = char.ToUpper(item.PhuongAn[0]) + item.PhuongAn[1..];

                    if (word.Loans.Count > 0)
                    {
                        for (int i = 0; i < word.Loans.Count; i++)
                        {
                            var wl = word.Loans[i];
                            var xl = excel?.Loans?.FirstOrDefault(l => !string.IsNullOrEmpty(l.SoHDTD) &&
                                         string.Equals(l.SoHDTD.Trim(), wl.SoHDTD?.Trim(), StringComparison.OrdinalIgnoreCase))
                                     ?? (string.IsNullOrEmpty(wl.SoHDTD) ? null : VanBanSoSanh.FindLoanByHdtdBase(excel?.Loans, wl.SoHDTD))
                                     ?? (word.Loans.Count == 1 ? excel?.LoanTheoMaKH ?? excel?.Loans?.FirstOrDefault() : null)
                                     ?? (excel?.Loans?.Count == word.Loans.Count ? excel.Loans[i] : null);
                            item.Loans.Add((wl, xl));
                        }
                    }
                    else if (excel != null)
                    {
                        foreach (var xl in excel.Loans)
                            item.Loans.Add((new LoanData(), xl));
                    }
                    items.Add(item);
                }
            }
            return items;
        }

        /// <param name="yeuCauDayDu">true: kiểm tra tờ trình (bắt buộc đủ 3 file Excel + Word/PDF);
        /// false: xuất báo cáo (chỉ cần Word/PDF, file Excel nào có thì đọc thêm).</param>
        private async Task<bool> RunCheckAsync(bool yeuCauDayDu = true)
        {
            var txtKhoanNo = Controls.Find("txtKhoanNo", true).FirstOrDefault() as TextBox;
            var txtKH = Controls.Find("txtKH", true).FirstOrDefault() as TextBox;
            var txtTSBD = Controls.Find("txtTSBD", true).FirstOrDefault() as TextBox;
            var txtWord = Controls.Find("txtWord", true).FirstOrDefault() as TextBox;
            var dgv = Controls.Find("dgvResult", true).FirstOrDefault() as DataGridView;

            if (dgv == null) return false;

            // Bắt buộc chọn đủ file Excel (Khách hàng, Khoản nợ, TSĐB) và file Word/PDF cần kiểm tra
            static bool CoFile(TextBox? tb) => tb?.Tag switch
            {
                string[] arr => arr.Any(f => !string.IsNullOrWhiteSpace(f)),
                string s => !string.IsNullOrWhiteSpace(s),
                _ => false
            };
            var thieu = new List<string>();
            if (!CoFile(txtKH)) thieu.Add("file Khách hàng");
            if (!CoFile(txtKhoanNo)) thieu.Add("file Khoản nợ");
            if (!CoFile(txtTSBD)) thieu.Add("file TSĐB");
            if (!CoFile(txtWord)) thieu.Add("file Word/PDF cần kiểm tra");
            bool duFile = thieu.Count == 0;
            if (!yeuCauDayDu)
            {
                // Xuất báo cáo: chỉ bắt buộc file Word/PDF
                if (!CoFile(txtWord))
                {
                    MessageBox.Show("Vui lòng chọn file Word/PDF cần xuất báo cáo.",
                        "Thiếu file", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return false;
                }
            }
            else if (!duFile)
            {
                MessageBox.Show("Vui lòng chọn đầy đủ file trước khi kiểm tra.\nCòn thiếu: " + string.Join(", ", thieu) + ".",
                    "Thiếu file", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            dgv.Rows.Clear();
            _checkedFilesKey = "";
            var filesKey = CurrentCheckFilesKey();

            _progressBar.Style = ProgressBarStyle.Continuous;
            _progressBar.Value = 0;
            _progressBar.Visible = true;
            _lblLoading.Visible = true;

            try
            {
                _khoanNoFile = txtKhoanNo?.Tag as string ?? "";
                _hdvayData.Clear();
                _excelData = new List<CustomerData>();
                _wordData.Clear();

                int totalSteps = 4;
                int currentStep = 0;

                var wordFiles = txtWord?.Tag as string[];
                if (wordFiles == null || wordFiles.Length == 0)
                {
                    MessageBox.Show("Vui lòng chọn file Word!");
                    return false;
                }

                // Bước 1: Đọc Word trước để biết mã KH cần đối chiếu
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file Word...");
                var wordTasks = wordFiles.Select(wordFile => Task.Run(() =>
                {
                    var customers = _wordService.ExtractCustomersFromWord(wordFile);
                    return (Path.GetFileName(wordFile), customers);
                }));
                var wordResults = await Task.WhenAll(wordTasks);
                _wordData.AddRange(wordResults);

                var maKHFilter = new HashSet<string>(
                    _wordData.SelectMany(w => w.Data ?? new List<CustomerData>())
                        .Select(c => c.MaKH)
                        .Where(m => !string.IsNullOrWhiteSpace(m)),
                    StringComparer.OrdinalIgnoreCase);

                var khFile = txtKH?.Tag as string;
                var tsbdFiles = txtTSBD?.Tag as string[] ?? (txtTSBD?.Tag is string s ? new[] { s } : null);
                var hdvayFiles = tsbdFiles?
                    .Where(f => Path.GetFileName(f).ToUpper().Contains("HDVAY"))
                    .ToArray() ?? Array.Empty<string>();
                var tsbdOnlyFiles = tsbdFiles?
                    .Where(f => !Path.GetFileName(f).ToUpper().Contains("HDVAY"))
                    .ToArray() ?? Array.Empty<string>();

                // Bước 2: Khoản nợ (lọc mã KH) song song với HDVAY
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file Khoản nợ...");
                var txtMaNLQ = Controls.Find("txtMaNLQ", true).FirstOrDefault() as TextBox;
                var maNLQ = (txtMaNLQ?.Text ?? "")
                    .Split(new[] { ',', ';', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(m => m.Trim())
                    .Where(m => !maKHFilter.Contains(m))
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);
                var khoanNoFilter = new HashSet<string>(maKHFilter.Concat(maNLQ), StringComparer.OrdinalIgnoreCase);

                var khoanNoTask = Task.Run(() =>
                    string.IsNullOrEmpty(_khoanNoFile)
                        ? new List<CustomerData>()
                        : _excelService.ReadCustomers(_khoanNoFile, khoanNoFilter));

                var hdvayTask = Task.Run(() =>
                {
                    var data = new List<HDVayTSBD>();
                    foreach (var file in hdvayFiles)
                        data.AddRange(_excelService.ReadHDVayTSBD(file, maKHFilter));
                    return data;
                });

                await Task.WhenAll(khoanNoTask, hdvayTask);
                _excelData = khoanNoTask.Result;
                _hdvayData.AddRange(hdvayTask.Result);

                // Thẻ của người liên quan tính vào KH trên tờ trình; bỏ người liên quan khỏi danh sách so sánh
                if (maNLQ.Count > 0)
                {
                    var related = _excelData.Where(c => maNLQ.Contains(c.MaKH)).ToList();
                    var notFound = maNLQ.Where(m => related.All(r => !r.MaKH.Equals(m, StringComparison.OrdinalIgnoreCase))).ToList();
                    foreach (var main in _excelData.Where(c => maKHFilter.Contains(c.MaKH)))
                        foreach (var r in related)
                            MergeRelatedCards(main, r);
                    _excelData.RemoveAll(c => maNLQ.Contains(c.MaKH));

                    if (notFound.Count > 0)
                        MessageBox.Show($"Không tìm thấy dư nợ của mã người liên quan: {string.Join(", ", notFound)} trong file Khoản nợ.",
                            "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                // Bước 3: KH + TSĐB — chỉ các mã có trong Word
                UpdateProgress(++currentStep, totalSteps, "Đang đọc file Khách hàng và TSĐB...");
                var followTasks = new List<Task>();
                if (!string.IsNullOrEmpty(khFile))
                    followTasks.Add(Task.Run(() => _excelService.ReadCustomerInfo(khFile, _excelData, maKHFilter)));
                foreach (var file in tsbdOnlyFiles)
                {
                    var f = file;
                    followTasks.Add(Task.Run(() =>
                    {
                        lock (_excelData) { _excelService.ReadTSBD(f, _excelData, maKHFilter); }
                    }));
                }
                if (followTasks.Count > 0)
                    await Task.WhenAll(followTasks);

                // Bước 4: So sánh (giữ nguyên logic)
                UpdateProgress(++currentStep, totalSteps, "Đang so sánh dữ liệu...");
                if (duFile)
                    ShowComparisonResult(dgv);

                if (!string.IsNullOrEmpty(_khoanNoFile))
                    WarnMissingLoanColumns(_khoanNoFile);
                _checkedFilesKey = filesKey;
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Lỗi: {ex.Message}");
                return false;
            }
            finally
            {
                _progressBar.Visible = false;
                _lblLoading.Visible = false;
            }
        }

        private static string SanitizeFileName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return "";
            foreach (var c in Path.GetInvalidFileNameChars())
                name = name.Replace(c, ' ');
            return name.Trim();
        }

        private void UpdateProgress(int current, int total, string message)
        {
            if (InvokeRequired)
            {
                Invoke(() => UpdateProgress(current, total, message));
                return;
            }
            _progressBar.Value = (int)((double)current / total * 100);
            _lblLoading.Text = $"{message} ({current}/{total})";
            Application.DoEvents();
        }

        private void ShowComparisonResult(DataGridView dgv)
            => SoSanhRunner.HienThi(dgv, _wordData, new SoSanhContext(_excelData, _hdvayData, _khoanNoFile, _excelService));

        private void ShowLoading(string message)
        {
            _lblLoading.Text = message;
            _lblLoading.Visible = true;
            _progressBar.Visible = true;
            Application.DoEvents();
        }

        private void HideLoading()
        {
            _lblLoading.Visible = false;
            _progressBar.Visible = false;
        }

    }
}
