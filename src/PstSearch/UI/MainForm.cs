using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using PstSearchTool.Config;
using PstSearchTool.Data;
using PstSearchTool.Diagnostics;
using PstSearchTool.Indexing;
using PstSearchTool.Models;
using PstSearchTool.Outlook;
using PstSearchTool.Search;

namespace PstSearchTool.UI
{
    /// <summary>主視窗：來源選擇 → 資料夾勾選 → 建立索引 → 搜尋 → 於 Outlook 開啟。</summary>
    internal class MainForm : Form
    {
        // 頂端來源列
        private RadioButton _rbCurrentPst;
        private RadioButton _rbExternalPst;
        private TextBox _txtDir;
        private Button _btnBrowseDir;
        private Button _btnRefreshStores;
        // 左側
        private ListView _lvStores;
        private TreeView _tvFolders;
        private Button _btnInbox;
        private Button _btnSent;
        private Button _btnAllFolders;
        private Button _btnClearFolders;
        private Button _btnAllStores;
        private Button _btnClearStores;
        private bool _loadingStores;
        // 啟動時自動建立/更新索引
        private System.Windows.Forms.Timer _autoIndexTimer;
        private bool _autoIndexPending;
        private bool _autoIndexOnNextRefresh;
        private bool _treeLoading;
        private int _autoIndexTicks;
        // 右側搜尋條件
        private TextBox _txtKeyword;
        private Button _btnSearch;
        private Button _btnClearSearch;
        private CheckBox _chkDate;
        private DateTimePicker _dtFrom;
        private DateTimePicker _dtTo;
        private TextBox _txtSender;
        private ComboBox _cmbFolderFilter;
        private DataGridView _grid;
        private List<string> _highlightTerms = new List<string>();
        // 底部
        private Button _btnIndex;
        private Button _btnRebuild;
        private Button _btnCancel;
        private ProgressBar _progress;
        private Label _lblStatus;

        private readonly AppSettings _settings = Settings.Load();
        private IndexStore _db;
        private CancellationTokenSource _cts;
        private Task _indexTask;
        private List<StoreInfo> _stores = new List<StoreInfo>();
        private bool _loadingTree;
        private bool _busy;
        private bool _indexing;          // 索引中（前景或背景）
        private bool _backgroundIndex;   // 啟動時自動索引：背景執行（仍可搜尋）
        private ToolStripMenuItem _miRefresh;
        private ToolStripMenuItem _miAutoIndex;
        private bool _searchResultShown;   // 目前狀態列顯示的是搜尋結果
        private bool _suppressSource;
        private string _currentTreeStoreId = "";
        private SplitContainer _sc;
        private float _dpiScale = 1f;
        private Panel _pnlSearch;
        private Button _btnStats;
        private Button _btnExport;
        private Panel _pnlBottom;
        private Button _btnDiag;
        private MenuStrip _menu;
        private Panel _pnlTop;

        public MainForm()
        {
            StartupLog.Log("MainForm 建構開始");
            Lang.Simplified = IsZhCnTest() || (_settings.Language == "zh-CN");
            // 套用程式圖示到視窗標題列
            try { Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            _dpiScale = IsDpi150Test() ? 1.5f : UiScale.Factor(this);
            Font = new Font("Microsoft JhengHei", 9.5f * _dpiScale);
            Size = UiScale.ScaleSize(new Size(1180, 760), _dpiScale);
            MinimumSize = UiScale.ScaleSize(new Size(940, 620), _dpiScale);
            BuildUi();
            UiScale.ScaleTree(this, _dpiScale);
            StartupLog.Log("BuildUi 完成（DPI 縮放：" + _dpiScale.ToString("0.00") + "）");
            Load += OnLoad;
            Shown += OnShown;
            FormClosing += OnFormClosing;
        }

        // ------------------------------------------------------------------ UI 建置
        private void BuildUi()
        {
            var ver = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            Text = "Outlook PST 搜尋工具 v" + (ver == null ? "1.0.1" : ver.ToString(3));
            Font = new Font("Microsoft JhengHei", 9F);
            Size = new Size(1180, 760);
            MinimumSize = new Size(940, 620);
            StartPosition = FormStartPosition.CenterScreen;
            KeyPreview = true;

            // --- 頂端來源列（流式排版：控制項自動排列/換行，任何視窗寬度都不會被裁掉）---
            var pnlTop = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Padding = new Padding(8, 8, 8, 4)
            };
            pnlTop.MinimumSize = new Size(0, 62);
            _pnlTop = pnlTop;
            var tm = new Padding(4, 6, 8, 0);
            _rbCurrentPst = new RadioButton { Text = "目前 Outlook 中的 PST", AutoSize = true, Margin = tm };
            _rbExternalPst = new RadioButton { Text = "外掛 PST", AutoSize = true, Margin = tm };
            _txtDir = new TextBox { Width = 400, ReadOnly = true, Margin = tm };
            _btnBrowseDir = new Button { Text = "瀏覽…", Width = 76, Margin = tm };
            _btnRefreshStores = new Button { Text = "重新整理來源", Width = 110, Margin = tm };
            _btnDiag = new Button { Text = "複製診斷資訊", Width = 110, Margin = tm };
            var lblHint = new Label
            {
                Text = "外掛 PST 會加入 Outlook 設定檔以建立索引與開啟郵件（之後可於 Outlook「檔案→資料檔管理」移除）。",
                AutoSize = true, ForeColor = Color.Gray, Margin = tm
            };
            pnlTop.Controls.AddRange(new Control[] { _rbCurrentPst, _rbExternalPst, _txtDir, _btnBrowseDir, _btnRefreshStores, _btnDiag, lblHint });
            pnlTop.SetFlowBreak(_btnDiag, true); // 提示文字另起一列

            // --- 主分割（分隔距離與最小尺寸需於表單配置完成後設定，見 OnLoad）---
            _sc = new SplitContainer { Orientation = Orientation.Vertical };
            _sc.SplitterWidth = 5;

            // ==== 左側：存放區 + 資料夾 ====
            var lblStores = new Label { Text = "2. 郵件來源（勾選要索引的）", Left = 10, Top = 8, AutoSize = true, Font = new Font(Font, FontStyle.Bold) };
            _lvStores = new ListView
            {
                Left = 10, Top = 32, Width = 360, Height = 120,
                View = View.Details, CheckBoxes = true, FullRowSelect = true, MultiSelect = false, HideSelection = false,
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right
            };
            _lvStores.Columns.Add("名稱", 160);
            _lvStores.Columns.Add("檔案", 520);
            _btnAllStores = new Button { Text = "全選", Left = 10, Top = 158, Width = 70 };
            _btnClearStores = new Button { Text = "取消", Left = 88, Top = 158, Width = 70 };

            var lblFolders = new Label { Text = "3. 資料夾（勾選要索引的；含其子資料夾）", Left = 10, Top = 192, AutoSize = true, Font = new Font(Font, FontStyle.Bold) };
            _btnInbox = new Button { Text = "收件匣", Left = 10, Top = 214, Width = 72 };
            _btnSent = new Button { Text = "寄件匣", Left = 90, Top = 214, Width = 72 };
            _btnAllFolders = new Button { Text = "全選", Left = 170, Top = 214, Width = 60 };
            _btnClearFolders = new Button { Text = "清空", Left = 238, Top = 214, Width = 60 };
            _tvFolders = new TreeView
            {
                Left = 10, Top = 246, Width = 360, CheckBoxes = true, HideSelection = false,
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            _sc.Panel1.Controls.AddRange(new Control[] { lblStores, _lvStores, _btnAllStores, _btnClearStores, lblFolders, _btnInbox, _btnSent, _btnAllFolders, _btnClearFolders, _tvFolders });
            // ==== 右側：搜尋 + 結果 ====
            // 搜尋區採固定高度表格排版（TableLayoutPanel）：4 列固定列高，欄位放入指定格子。
            // 注意：三個區塊不依賴 Dock 排版（實測在部分環境 Dock=Top 面板會消失），
            // 改用 LayoutRightPanel() 手動指定位置（見 Resize 事件）。
            // 搜尋區採流式排版（FlowLayoutPanel）：控制項自動排列/換行，日期三件組自然相鄰，
            // 任何 DPI 縮放下都不會出現欄位消失或間距異常。
            var pnlSearch = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Padding = new Padding(8, 6, 8, 4)
            };
            pnlSearch.MinimumSize = new Size(0, 60);
            _pnlSearch = pnlSearch;

            var sm = new Padding(4, 6, 6, 0);
            var lblKw = new Label { Text = "4. 搜尋條件", AutoSize = true, Font = new Font(Font, FontStyle.Bold), Margin = sm };
            _txtKeyword = new TextBox { Width = 300, Margin = sm };
            _btnSearch = new Button { Text = "搜尋", Width = 90, Margin = sm };
            _btnClearSearch = new Button { Text = "清除", Width = 70, Margin = sm };
            _chkDate = new CheckBox { Text = "日期：", AutoSize = true, Margin = sm };
            _dtFrom = new DateTimePicker { Width = 145, Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy/MM/dd", Margin = sm };
            var lblDash = new Label { Text = "～", AutoSize = true, Margin = sm };
            _dtTo = new DateTimePicker { Width = 145, Format = DateTimePickerFormat.Custom, CustomFormat = "yyyy/MM/dd", Margin = sm };
            var lblSender = new Label { Text = "寄件者：", AutoSize = true, Margin = sm };
            _txtSender = new TextBox { Width = 240, Margin = sm };
            var lblFolderF = new Label { Text = "資料夾：", AutoSize = true, Margin = sm };
            _cmbFolderFilter = new ComboBox { Width = 160, DropDownStyle = ComboBoxStyle.DropDownList, Margin = sm };
            _cmbFolderFilter.Items.AddRange(new object[] { "全部資料夾", "收件匣", "寄件匣", "自訂（左側勾選）" });
            _btnStats = new Button { Text = "統計", Width = 70, Margin = sm };
            _btnExport = new Button { Text = "匯出 CSV", Width = 90, Margin = sm };

            pnlSearch.Controls.Add(lblKw);
            pnlSearch.Controls.Add(_txtKeyword);
            pnlSearch.Controls.Add(_btnSearch);
            pnlSearch.Controls.Add(_btnClearSearch);
            pnlSearch.SetFlowBreak(_btnClearSearch, true); // 日期列換行
            pnlSearch.Controls.Add(_chkDate);
            pnlSearch.Controls.Add(_dtFrom);
            pnlSearch.Controls.Add(lblDash);
            pnlSearch.Controls.Add(_dtTo);
            pnlSearch.SetFlowBreak(_dtTo, true);           // 寄件者列換行
            pnlSearch.Controls.Add(lblSender);
            pnlSearch.Controls.Add(_txtSender);
            pnlSearch.Controls.Add(lblFolderF);
            pnlSearch.Controls.Add(_cmbFolderFilter);
            pnlSearch.Controls.Add(_btnStats);
            pnlSearch.Controls.Add(_btnExport);

            var pnlBottom = new Panel { Height = 44 };
            _pnlBottom = pnlBottom;
            _btnIndex = new Button { Text = "建立/更新索引", Left = 10, Top = 9, Width = 120 };
            _btnRebuild = new Button { Text = "完整重建索引", Left = 140, Top = 9, Width = 110 };
            _btnCancel = new Button { Text = "取消", Left = 260, Top = 9, Width = 70, Enabled = false };
            _progress = new ProgressBar { Left = 345, Top = 11, Width = 280 };
            _lblStatus = new Label { Left = 640, Top = 13, Width = 520, AutoEllipsis = true, Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right };
            pnlBottom.Controls.AddRange(new Control[] { _btnIndex, _btnRebuild, _btnCancel, _progress, _lblStatus });

            _grid = new DataGridView
            {
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                AutoGenerateColumns = false,
                RowHeadersVisible = false,
                BackgroundColor = SystemColors.Window,
                AllowUserToResizeRows = false
            };
            var c0 = new DataGridViewTextBoxColumn { HeaderText = "日期", Width = 110, SortMode = DataGridViewColumnSortMode.Automatic };
            var c1 = new DataGridViewTextBoxColumn { HeaderText = "寄件者", Width = 160, SortMode = DataGridViewColumnSortMode.Automatic };
            var c2 = new DataGridViewTextBoxColumn { HeaderText = "主旨", Width = 260, SortMode = DataGridViewColumnSortMode.Automatic };
            var c3 = new DataGridViewTextBoxColumn { HeaderText = "資料夾", Width = 130, SortMode = DataGridViewColumnSortMode.Automatic };
            var c4 = new DataGridViewTextBoxColumn { HeaderText = "摘要", Width = 320, SortMode = DataGridViewColumnSortMode.NotSortable };
            var c5 = new DataGridViewTextBoxColumn { HeaderText = "存放區", Width = 90, SortMode = DataGridViewColumnSortMode.NotSortable };
            var c6 = new DataGridViewTextBoxColumn { HeaderText = "附件", Width = 120, SortMode = DataGridViewColumnSortMode.NotSortable };
            _grid.Columns.AddRange(new DataGridViewColumn[] { c0, c1, c2, c3, c4, c5, c6 });

            // 加入 Panel2（位置由 LayoutRightPanel 統一安排）
            _sc.Panel2.Controls.Add(pnlSearch);
            _sc.Panel2.Controls.Add(pnlBottom);
            _sc.Panel2.Controls.Add(_grid);
            _sc.Panel2.Resize += (s, e) => LayoutRightPanel();

            // --- 頂端選單列（主題切換、重新整理、關於）---
            var menu = new MenuStrip();
            var mFile = new ToolStripMenuItem("檔案");
            var mExit = new ToolStripMenuItem("結束");
            mExit.Click += (s, e) => Close();
            mFile.DropDownItems.Add(mExit);
            var mTools = new ToolStripMenuItem("工具");
            _miRefresh = new ToolStripMenuItem("重新整理來源");
            _miRefresh.Click += (s, e) => RefreshStores();
            mTools.DropDownItems.Add(_miRefresh);
            _miAutoIndex = new ToolStripMenuItem("啟動時自動建立/更新索引") { CheckOnClick = true, Checked = _settings.AutoIndexOnStartup };
            _miAutoIndex.Click += (s, e) =>
            {
                _settings.AutoIndexOnStartup = _miAutoIndex.Checked;
                Settings.Save(_settings);
                _lblStatus.Text = Lang.T(_settings.AutoIndexOnStartup
                    ? "啟動時自動建立/更新索引：已開啟。"
                    : "啟動時自動建立/更新索引：已關閉。");
            };
            mTools.DropDownItems.Add(_miAutoIndex);
            LanguageMenu(mTools);
            var mHelp = new ToolStripMenuItem("說明");
            var mAbout = new ToolStripMenuItem("關於");
            mAbout.Click += (s, e) => ShowAbout();
            var mDiag = new ToolStripMenuItem("複製診斷資訊");
            mDiag.Click += (s, e) => CopyDiagnostics();
            mHelp.DropDownItems.Add(mAbout);
            mHelp.DropDownItems.Add(mDiag);
            menu.Items.Add(mFile);
            menu.Items.Add(mTools);
            menu.Items.Add(mHelp);
            _menu = menu;

            // 表單層排版：選單/頂端列/主分割 由 LayoutMainForm 手動放置（不依賴 Dock，避免重疊）
            Controls.Add(menu);
            Controls.Add(pnlTop);
            Controls.Add(_sc);
            Resize += (s, e) => LayoutMainForm();

            // --- 事件 ---
            _rbCurrentPst.CheckedChanged += SourceModeChanged;
            _rbExternalPst.CheckedChanged += SourceModeChanged;
            _btnBrowseDir.Click += BtnBrowseDir_Click;
            _btnRefreshStores.Click += (s, e) => RefreshStores();
            _btnDiag.Click += (s, e) => CopyDiagnostics();
            _lvStores.ItemSelectionChanged += LvStores_ItemSelectionChanged;
            _lvStores.ItemChecked += LvStores_ItemChecked;
            _btnAllStores.Click += (s, e) => SetAllStoresChecked(true);
            _btnClearStores.Click += (s, e) => SetAllStoresChecked(false);
            _tvFolders.AfterCheck += TvFolders_AfterCheck;
            _btnInbox.Click += (s, e) => CheckKindOnly("inbox");
            _btnSent.Click += (s, e) => CheckKindOnly("sent");
            _btnAllFolders.Click += (s, e) => SetAllChecked(true);
            _btnClearFolders.Click += (s, e) => SetAllChecked(false);
            _btnIndex.Click += (s, e) => StartIndex(false);
            _btnRebuild.Click += (s, e) => StartIndex(true);
            _btnCancel.Click += (s, e) => { try { _cts?.Cancel(); } catch { } _lblStatus.Text = "正在取消…"; };
            _btnSearch.Click += (s, e) => DoSearch();
            _btnStats.Click += (s, e) => ShowStats();
            _btnExport.Click += (s, e) => ExportCsv();
            _btnClearSearch.Click += (s, e) =>
            {
                _txtKeyword.Clear();
                _txtSender.Clear();
                _chkDate.Checked = false;
                _cmbFolderFilter.SelectedIndex = 0;
            };
            _txtKeyword.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; DoSearch(); } };
            _grid.CellDoubleClick += (s, e) => { if (e.RowIndex >= 0) OpenSelected(); };
            _grid.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter && _grid.SelectedRows.Count > 0) { e.Handled = true; OpenSelected(); } };
            _grid.CellPainting += Grid_CellPainting;

            // 啟動時自動索引：等存放區 / 資料夾樹載入完成後再啟動（僅啟動時一次）
            _autoIndexTimer = new System.Windows.Forms.Timer { Interval = 700 };
            _autoIndexTimer.Tick += AutoIndexTimer_Tick;
        }

        // ------------------------------------------------------------------ 生命週期
        private void OnLoad(object sender, EventArgs e)
        {
            StartupLog.Log("OnLoad 開始");
            try
            {
                StartupLog.Log("開啟索引資料庫：" + _settings.DbPath);
                _db = new IndexStore(_settings.DbPath);
                StartupLog.Log("索引資料庫開啟成功");
            }
            catch (Exception ex)
            {
                StartupLog.LogException("開啟索引資料庫失敗", ex);
                MessageBox.Show(this, "無法開啟索引資料庫：\n" + ex.Message + "\n\n請確認磁碟空間與寫入權限。", "錯誤",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                _btnIndex.Enabled = _btnRebuild.Enabled = _btnSearch.Enabled = false;
            }

            try
            {
                // 視窗一律以「工作區減邊距」的固定尺寸開啟並置中；
                // 不沿用舊尺寸/最大化狀態，避免多螢幕或解析度變更造成視窗超出畫面。
                try
                {
                    var wa = Screen.PrimaryScreen.WorkingArea;
                    int w = Math.Max(wa.Width - 40, 800);
                    int h = Math.Max(wa.Height - 80, 600);
                    w = Math.Min(w, wa.Width - 20);
                    h = Math.Min(h, wa.Height - 40);
                    StartPosition = FormStartPosition.Manual;
                    SetBounds(wa.Left + (wa.Width - w) / 2, wa.Top + (wa.Height - h) / 2, w, h, BoundsSpecified.All);
                    StartupLog.Log("螢幕工作區：" + wa.Width + "x" + wa.Height + " 視窗尺寸：" + w + "x" + h);
                }
                catch (Exception ex)
                {
                    StartupLog.LogException("設定視窗尺寸失敗", ex);
                }

                // SplitContainer 需於表單完成配置後才設定分隔距離（建構時寬度為 0 會拋例外）
                try
                {
                    LayoutMainForm();
                    _sc.SplitterDistance = (int)Math.Round(380 * _dpiScale);
                    _sc.Panel1MinSize = (int)Math.Round(300 * _dpiScale);
                    _sc.Panel2MinSize = (int)Math.Round(520 * _dpiScale);
                }
                catch (Exception ex)
                {
                    StartupLog.LogException("設定 SplitContainer 失敗", ex);
                }
                LayoutRightPanel();

                _suppressSource = true;
                if (_settings.SourceMode == 1) _rbExternalPst.Checked = true;
                else _rbCurrentPst.Checked = true;
                _suppressSource = false;
                UpdateSourceControls();

                _cmbFolderFilter.SelectedIndex = 0;
                _txtKeyword.Text = _settings.LastKeyword;
                _txtSender.Text = _settings.SenderFilter;
                _chkDate.Checked = _settings.DateFilterEnabled;
                DateTime df, dt;
                if (DateTime.TryParse(_settings.DateFrom, out df) && df != DateTime.MinValue) _dtFrom.Value = df;
                else _dtFrom.Value = DateTime.Today.AddMonths(-3);
                if (DateTime.TryParse(_settings.DateTo, out dt) && dt != DateTime.MinValue) _dtTo.Value = dt;
                else _dtTo.Value = DateTime.Today;

                if (_db != null) _lblStatus.Text = Lang.T("已索引 " + _db.CountMessages() + " 封郵件。");

                // 套用簡體（若設定為簡體）：集中轉換介面鍍鉻（不轉資料控制項）
                Lang.Apply(this);

                StartupLog.Log("OnLoad 完成");
            }
            catch (Exception ex)
            {
                StartupLog.LogException("OnLoad 後段例外", ex);
            }
        }

        /// <summary>視窗已顯示後才載入郵件來源（避免 COM 呼叫阻塞視窗顯示）。</summary>
        private void OnShown(object sender, EventArgs e)
        {
            LayoutMainForm();
            LayoutRightPanel();
            // 最終防護：若視窗仍超出螢幕工作區則修正（多螢幕/解析度變更等情況）
            try
            {
                var wa = Screen.PrimaryScreen.WorkingArea;
                if (Width > wa.Width) Width = wa.Width - 20;
                if (Height > wa.Height) Height = wa.Height - 40;
                if (Left < wa.Left - 10) Left = wa.Left;
                if (Top < wa.Top - 10) Top = wa.Top;
                if (Right > wa.Right) Left = wa.Right - Width;
                if (Bottom > wa.Bottom) Top = wa.Bottom - Height;
                StartupLog.Log("視窗顯示最終：" + Width + "x" + Height + " @ " + Left + "," + Top);
            }
            catch { }
            if (IsUiTestMode())
            {
                StartupLog.Log("UI 測試模式：不連線 Outlook");
                _lblStatus.Text = "UI 測試模式（未連線 Outlook）";
                FillUiTestResults();
                WriteUiTestDiag();
                return;
            }
            StartupLog.Log("視窗已顯示，開始載入郵件來源");
            _autoIndexOnNextRefresh = _settings.AutoIndexOnStartup;
            RefreshStores();
        }

        /// <summary>UI 測試模式：填入假結果以驗證表格反白繪製。</summary>
        private void FillUiTestResults()
        {
            var list = new List<SearchResultItem>();
            for (int i = 0; i < 6; i++)
            {
                list.Add(new SearchResultItem
                {
                    ReceivedTime = "2026-08-2" + i + " 10:00:00",
                    FromName = "Johnson " + (i % 2 == 0 ? "測試" : "Wang"),
                    FromEmail = "johnson" + i + "@example.com",
                    Subject = "RE: 測試 訂單確認 #" + i + " johnson",
                    FolderPath = i % 2 == 0 ? "收件匣" : "寄件匣",
                    Snippet = "…內容 johnson 測試 反白效果 " + i + "…",
                    StoreName = "2026_test",
                    Attachments = i % 2 == 0 ? "image001.png; report.pdf" : "",
                    EntryId = "E" + i,
                    StoreId = "S1"
                });
            }
            _highlightTerms = BuildHighlightTerms(new[] { "johnson", "測試" }, "johnson");
            PopulateGrid(list);
        }

        /// <summary>UI 測試模式：CI 畫面驗證用。</summary>
        private static bool IsUiTestMode()
        {
            try
            {
                foreach (string a in Environment.GetCommandLineArgs())
                    if (a == "--uitest") return true;
            }
            catch { }
            return false;
        }

        /// <summary>CI 模擬 150% 縮放：強制 DPI 係數 1.5，驗證縮放後版面。</summary>
        private static bool IsDpi150Test()
        {
            try
            {
                foreach (string a in Environment.GetCommandLineArgs())
                    if (a == "--dpi150") return true;
            }
            catch { }
            return false;
        }

        /// <summary>CI 簡體測試：以簡體介面啟動。</summary>
        private static bool IsZhCnTest()
        {
            try
            {
                foreach (string a in Environment.GetCommandLineArgs())
                    if (a == "zhcn") return true;
            }
            catch { }
            return false;
        }

        /// <summary>手動排版表單層：選單在上、頂端列其次、主分割填滿其餘（不依賴 Dock，避免重疊遮蓋）。</summary>
        private void LayoutMainForm()
        {
            try
            {
                int w = ClientSize.Width;
                int h = ClientSize.Height;
                if (w <= 0 || h <= 0) return;
                int mh = _menu != null ? _menu.Height : 24;
                int th = _pnlTop != null ? _pnlTop.Height : 62;
                if (mh < 18) mh = 24;
                if (th < 40) th = 62;
                _menu.SetBounds(0, 0, w, mh);
                _pnlTop.SetBounds(0, mh, w, th);
                _sc.SetBounds(0, mh + th, w, Math.Max(0, h - mh - th));
            }
            catch { }
        }

        /// <summary>手動排版右側面板：搜尋列在上、底列在下、表格填滿中間（不依賴 Dock 順序）。</summary>
        private void LayoutRightPanel()
        {
            try
            {
                var p2 = _sc.Panel2;
                int w = p2.ClientSize.Width;
                int h = p2.ClientSize.Height;
                if (w <= 0 || h <= 0) return;
                int sh = _pnlSearch != null ? _pnlSearch.Height : 124;
                int bh = _pnlBottom != null ? _pnlBottom.Height : 44;
                _pnlSearch.SetBounds(0, 0, w, sh);
                _pnlBottom.SetBounds(0, h - bh, w, bh);
                _grid.SetBounds(0, sh, w, Math.Max(0, h - sh - bh));
            }
            catch { }
        }

        /// <summary>UI 測試模式：把每個控制項的實際座標寫成文字檔（隨截圖上傳，供精確診斷）。</summary>
        private void WriteUiTestDiag()
        {
            try
            {
                var sb = new System.Text.StringBuilder();
                sb.AppendLine("Panel2: " + _sc.Panel2.Width + "x" + _sc.Panel2.Height
                    + " client=" + _sc.Panel2.ClientSize.Width + "x" + _sc.Panel2.ClientSize.Height);
                sb.AppendLine("搜尋列面板: " + _pnlSearch.GetType().Name + " bounds=" + _pnlSearch.Bounds
                    + " visible=" + _pnlSearch.Visible + " enabled=" + _pnlSearch.Enabled
                    + " parent=" + (_pnlSearch.Parent == null ? "null" : _pnlSearch.Parent.GetType().Name));
                sb.AppendLine("表格: " + _grid.GetType().Name + " bounds=" + _grid.Bounds + " visible=" + _grid.Visible);
                sb.AppendLine("底列: " + _pnlBottom.GetType().Name + " bounds=" + _pnlBottom.Bounds + " visible=" + _pnlBottom.Visible);
                foreach (Control c in _pnlSearch.Controls)
                {
                    sb.AppendLine("  子控制項: " + c.GetType().Name + " bounds=" + c.Bounds
                        + " visible=" + c.Visible + " enabled=" + c.Enabled
                        + " text=\"" + (c.Text ?? "") + "\"");
                }
                string dir = System.IO.Path.Combine(Environment.CurrentDirectory, "screenshots");
                System.IO.Directory.CreateDirectory(dir);
                System.IO.File.WriteAllText(System.IO.Path.Combine(dir, "diag.txt"), sb.ToString());
                StartupLog.Log("已寫出 diag.txt");
            }
            catch (Exception ex)
            {
                StartupLog.LogException("寫出 diag.txt 失敗", ex);
            }
        }

        /// <summary>在「工具」選單加入語言子選單（繁/簡）。</summary>
        private void LanguageMenu(ToolStripMenuItem parent)
        {
            var mLang = new ToolStripMenuItem("語言");
            var mZhTw = new ToolStripMenuItem("繁體中文");
            var mZhCn = new ToolStripMenuItem("简体中文");
            mZhTw.Click += (s, e) => SetLanguage("zh-TW");
            mZhCn.Click += (s, e) => SetLanguage("zh-CN");
            mLang.DropDownItems.Add(mZhTw);
            mLang.DropDownItems.Add(mZhCn);
            parent.DropDownItems.Add(mLang);
        }

        private void SetLanguage(string code)
        {
            if (_settings.Language == code) return;
            _settings.Language = code;
            Settings.Save(_settings);
            MessageBox.Show(this, Lang.T("已切換語言。請重新啟動程式以套用。"), Lang.T("語言"), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void OnFormClosing(object sender, FormClosingEventArgs e)        {
            StartupLog.Log("程式關閉中");
            SaveCurrentTreeChecks();
            _settings.LastKeyword = _txtKeyword.Text;
            _settings.SenderFilter = _txtSender.Text;
            _settings.DateFilterEnabled = _chkDate.Checked;
            _settings.DateFrom = _dtFrom.Value.ToString("yyyy-MM-dd");
            _settings.DateTo = _dtTo.Value.ToString("yyyy-MM-dd");
            _settings.SourceMode = _rbExternalPst.Checked ? 1 : 0;
            _settings.ExternalDir = _txtDir.Text;
            if (WindowState == FormWindowState.Normal)
            {
                // 以 96 DPI 邏輯單位儲存，還原時乘回縮放比例（跨 DPI / 版本一致）
                _settings.WindowX = (int)Math.Round(Location.X / _dpiScale);
                _settings.WindowY = (int)Math.Round(Location.Y / _dpiScale);
                _settings.WindowW = (int)Math.Round(Size.Width / _dpiScale);
                _settings.WindowH = (int)Math.Round(Size.Height / _dpiScale);
                _settings.WindowMaximized = false;
            }
            else _settings.WindowMaximized = (WindowState == FormWindowState.Maximized);
            Settings.Save(_settings);
            try { _autoIndexTimer?.Stop(); _autoIndexPending = false; } catch { }
            try { _cts?.Cancel(); } catch { }
            // 等索引執行緒收尾：中斷時會提交已讀進度並標記「未完成」，下次啟動續傳
            try
            {
                if (_indexTask != null && !_indexTask.IsCompleted)
                {
                    _lblStatus.Text = "正在收尾索引並儲存進度…";
                    _indexTask.Wait(8000);
                }
            }
            catch { }
            if (_db != null) { try { _db.Dispose(); } catch { } }
        }

        // ------------------------------------------------------------------ 來源與資料夾
        private void ShowAbout()
        {
            var ver = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            var wa = Screen.PrimaryScreen.WorkingArea;
            string msg = "Outlook PST 搜尋工具 v" + (ver == null ? "?" : ver.ToString(3)) + "\n\n"
                + "DPI 縮放：" + _dpiScale.ToString("0.00") + "\n"
                + "視窗：" + Width + " x " + Height + " @ " + Left + "," + Top + "（最大化：" + (WindowState == FormWindowState.Maximized) + "）\n"
                + "螢幕工作區：" + wa.Width + " x " + wa.Height + "\n\n"
                + "--- 診斷 ---\n"
                + "搜尋列：寬 " + (_pnlSearch != null ? _pnlSearch.Width.ToString() : "?") + " 高 " + (_pnlSearch != null ? _pnlSearch.Height.ToString() : "?") + "\n"
                + "起始日期：" + _dtFrom.Left + "," + _dtFrom.Top + " " + _dtFrom.Width + "x" + _dtFrom.Height + " 可見:" + _dtFrom.Visible + "\n"
                + "結束日期：" + _dtTo.Left + "," + _dtTo.Top + " " + _dtTo.Width + "x" + _dtTo.Height + " 可見:" + _dtTo.Visible + "\n"
                + "結果表格：" + _grid.Width + "x" + _grid.Height + "\n\n"
                + "索引資料庫：" + _settings.DbPath + "\n"
                + "設定檔：" + System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PstSearchTool", "config.xml");
            MessageBox.Show(this, msg, "關於", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void CopyDiagnostics()
        {
            try
            {
                Clipboard.SetText(BuildDiagnostics());
                MessageBox.Show(this, "診斷資訊已複製到剪貼簿。\n請直接到對話框按 Ctrl+V 貼上。", "診斷",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Err("複製失敗：" + ex.Message + "\n\n請改為執行下面指令後貼上 startup.log：\nGet-Content \"$env:APPDATA\\PstSearchTool\\startup.log\" -Encoding UTF8");
            }
        }

        private void DumpControl(System.Text.StringBuilder sb, string name, Control c)
        {
            if (c == null) { sb.AppendLine(name + ": (null)"); return; }
            sb.AppendLine(name + ": " + (c.Visible ? "可見" : "隱藏") + " @ " + c.Left + "," + c.Top + " 尺寸 " + c.Width + "x" + c.Height);
        }

        private string BuildDiagnostics()
        {
            var sb = new System.Text.StringBuilder();
            var ver = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version;
            var wa = Screen.PrimaryScreen.WorkingArea;
            sb.AppendLine("版本: v" + (ver == null ? "?" : ver.ToString(3)));
            sb.AppendLine("DPI 縮放: " + _dpiScale.ToString("0.00"));
            sb.AppendLine("視窗: " + Width + "x" + Height + " @ " + Left + "," + Top + " 最大化=" + (WindowState == FormWindowState.Maximized));
            sb.AppendLine("螢幕工作區: " + wa.Width + "x" + wa.Height);
            sb.AppendLine("SplitContainer: 總寬=" + _sc.Width + " 分隔距離=" + _sc.SplitterDistance + " 左欄=" + _sc.Panel1.Width + " 右欄=" + _sc.Panel2.Width + "x" + _sc.Panel2.Height);
            sb.AppendLine("搜尋列面板: " + (_pnlSearch == null ? "(null)" : "高=" + _pnlSearch.Height + " 寬=" + _pnlSearch.Width + " 可見=" + _pnlSearch.Visible));
            DumpControl(sb, "關鍵字框", _txtKeyword);
            DumpControl(sb, "搜尋鈕", _btnSearch);
            DumpControl(sb, "清除鈕", _btnClearSearch);
            DumpControl(sb, "日期勾選", _chkDate);
            DumpControl(sb, "起始日期", _dtFrom);
            DumpControl(sb, "結束日期", _dtTo);
            DumpControl(sb, "寄件者框", _txtSender);
            DumpControl(sb, "資料夾下拉", _cmbFolderFilter);
            DumpControl(sb, "結果表格", _grid);
            DumpControl(sb, "存放區清單", _lvStores);
            DumpControl(sb, "資料夾樹", _tvFolders);
            sb.AppendLine("--- 最近日誌 ---");
            try
            {
                string log = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PstSearchTool", "startup.log");
                if (System.IO.File.Exists(log))
                {
                    string[] lines = System.IO.File.ReadAllLines(log);
                    int start = Math.Max(0, lines.Length - 15);
                    for (int i = start; i < lines.Length; i++) sb.AppendLine(lines[i]);
                }
                else sb.AppendLine("(無日誌)");
            }
            catch { sb.AppendLine("(日誌讀取失敗)"); }
            return sb.ToString();
        }

        private void SourceModeChanged(object sender, EventArgs e)
        {
            if (_suppressSource) return;
            UpdateSourceControls();
            RefreshStores();
        }

        private void UpdateSourceControls()
        {
            bool ext = _rbExternalPst.Checked;
            _txtDir.Enabled = ext;
            _btnBrowseDir.Enabled = ext;
        }

        private void BtnBrowseDir_Click(object sender, EventArgs e)
        {
            if (!_rbExternalPst.Checked) { _rbExternalPst.Checked = true; return; }
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "選擇包含 .pst 檔案的資料夾（會掃描子資料夾）";
                dlg.SelectedPath = _settings.ExternalDir;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                _txtDir.Text = dlg.SelectedPath;
                _settings.ExternalDir = dlg.SelectedPath;
            }
            List<string> psts;
            try
            {
                psts = Directory.GetFiles(_txtDir.Text, "*.pst", SearchOption.AllDirectories).OrderBy(x => x).ToList();
            }
            catch (Exception ex) { Err("讀取資料夾失敗：" + ex.Message); return; }
            if (psts.Count == 0) { Err("此資料夾中找不到 .pst 檔案。"); return; }

            using (var dlg = new CheckedListDialog(psts, "選擇要掛載的 PST 檔案", "勾選要加入 Outlook 並建立索引的 .pst 檔案："))
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                if (dlg.SelectedItems.Count == 0) return;
                if (MessageBox.Show(this,
                    "將把下列 " + dlg.SelectedItems.Count + " 個 PST 加入 Outlook 設定檔以建立索引：\n\n" +
                    string.Join("\n", dlg.SelectedItems.Select(Path.GetFileName)) +
                    "\n\n加入後它們會出現在 Outlook 的資料夾清單中，可隨時於 Outlook「檔案→資料檔管理」移除。是否繼續？",
                    "確認掛載", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;

                var files = dlg.SelectedItems.ToList();
                SetBusy(true, "正在掛載 PST…");
                Task.Run(() =>
                {
                    var errs = new List<string>();
                    foreach (var f in files)
                    {
                        try { OutlookService.AddStore(f); }
                        catch (Exception ex) { errs.Add(Path.GetFileName(f) + "：" + ex.Message); }
                    }
                    Ui(() =>
                    {
                        _settings.ExternalPstFiles = files;
                        if (errs.Count > 0) Err("部分 PST 掛載失敗：\n" + string.Join("\n", errs));
                        RefreshStores();
                    });
                });
            }
        }

        private void RefreshStores()
        {
            StartupLog.Log("RefreshStores 開始（模式：" + (_rbExternalPst.Checked ? "外掛 PST" : "目前 PST") + "）");
            SetBusy(true, "正在讀取 Outlook 郵件來源…");
            Task.Run(() =>
            {
                try
                {
                    List<StoreInfo> all = OutlookService.GetStores();
                    StartupLog.Log("GetStores 回傳 " + all.Count + " 個存放區");
                    List<StoreInfo> shown;
                    if (_rbExternalPst.Checked && _settings.ExternalPstFiles.Count > 0)
                        shown = all.Where(s => _settings.ExternalPstFiles.Any(f => PathEquals(f, s.FilePath))).ToList();
                    else if (_rbExternalPst.Checked)
                        shown = new List<StoreInfo>();
                    else
                        shown = all;

                    Ui(() =>
                    {
                        _stores = shown;
                        _loadingStores = true;
                        _lvStores.BeginUpdate();
                        _lvStores.Items.Clear();
                        foreach (var s in shown)
                        {
                            var li = new ListViewItem(s.DisplayName) { Tag = s, Checked = IsStoreChecked(s.StoreId) };
                            li.SubItems.Add(s.FilePath);
                            _lvStores.Items.Add(li);
                        }
                        _lvStores.EndUpdate();
                        _loadingStores = false;
                        if (shown.Count == 0 && _rbExternalPst.Checked)
                            _lblStatus.Text = "尚未選擇外掛 PST（請按「瀏覽…」選取 .pst 檔案）。";
                        else if (shown.Count == 0)
                            _lblStatus.Text = "Outlook 設定檔中沒有可用的郵件存放區。";
                        SetBusy(false, "就緒");
                        SelectFirstCheckedStore();
                        if (_autoIndexOnNextRefresh)
                        {
                            _autoIndexOnNextRefresh = false;
                            ArmAutoIndexOnStartup();
                        }
                    });
                }
                catch (Exception ex)
                {
                    StartupLog.LogException("RefreshStores 失敗", ex);
                    _autoIndexOnNextRefresh = false;
                    Ui(() => { Err("讀取 Outlook 失敗：" + ex.Message); SetBusy(false, "就緒"); });
                }
            });
        }

        private bool IsStoreChecked(string storeId)
        {
            var st = _settings.Stores.FirstOrDefault(x => x.StoreId == storeId);
            if (st != null) return st.Checked ?? true; // 舊版設定無 Checked 欄位 → 視為已勾選（相容）
            if (_settings.Stores.Count == 0)
            {
                var s = _stores.FirstOrDefault(x => x.StoreId == storeId);
                return s != null && s.IsDefault;
            }
            return false;
        }

        private void LvStores_ItemChecked(object sender, ItemCheckedEventArgs e)
        {
            if (_loadingStores || _busy) return;
            var store = e.Item.Tag as StoreInfo;
            if (store == null) return;
            SetStoreCheckedSetting(store, e.Item.Checked);
            Settings.Save(_settings);
        }

        /// <summary>寫入單一存放區的勾選狀態（含建立/更新設定項目）。</summary>
        private void SetStoreCheckedSetting(StoreInfo store, bool checkedValue)
        {
            var st = _settings.Stores.FirstOrDefault(x => x.StoreId == store.StoreId);
            if (st == null)
            {
                st = new StoreSetting { StoreId = store.StoreId, DisplayName = store.DisplayName };
                _settings.Stores.Add(st);
            }
            st.Checked = checkedValue;
        }

        private void SetAllStoresChecked(bool checkedValue)
        {
            if (_busy || _lvStores.Items.Count == 0) return;
            _loadingStores = true;
            _lvStores.BeginUpdate();
            foreach (ListViewItem li in _lvStores.Items) li.Checked = checkedValue;
            _lvStores.EndUpdate();
            _loadingStores = false;
            foreach (ListViewItem li in _lvStores.Items)
            {
                var store = li.Tag as StoreInfo;
                if (store != null) SetStoreCheckedSetting(store, checkedValue);
            }
            Settings.Save(_settings);
        }

        private void SelectFirstCheckedStore()
        {
            foreach (ListViewItem li in _lvStores.Items)
                if (li.Checked) { li.Selected = true; break; }
        }

        private void LvStores_ItemSelectionChanged(object sender, ListViewItemSelectionChangedEventArgs e)
        {
            if (!e.Item.Selected || _busy) return;
            var store = e.Item.Tag as StoreInfo;
            if (store == null || store.StoreId == _currentTreeStoreId) return;
            SaveCurrentTreeChecks();
            LoadTree(store);
        }

        private void LoadTree(StoreInfo store)
        {
            _treeLoading = true;
            _tvFolders.Nodes.Clear();
            _currentTreeStoreId = store.StoreId;
            _lblStatus.Text = "正在讀取資料夾…";
            string storeId = store.StoreId;
            Task.Run(() =>
            {
                List<FolderNode> tree = null;
                string err = null;
                long rootCount = 0;
                try
                {
                    tree = OutlookService.GetFolderTree(storeId);
                    try { rootCount = OutlookService.CountFolderItems(storeId, ""); } catch { }
                }
                catch (Exception ex) { err = ex.Message; }
                Ui(() =>
                {
                    if (_currentTreeStoreId != storeId) return;
                    _loadingTree = true;
                    _tvFolders.BeginUpdate();
                    _tvFolders.Nodes.Clear();
                    if (tree != null)
                    {
                        var st = _settings.Stores.FirstOrDefault(x => x.StoreId == storeId);
                        HashSet<string> sel = st == null
                            ? null
                            : new HashSet<string>(st.SelectedFolders.Select(DecodeFolder).Select(f => f.Path));
                        foreach (var fn in tree) _tvFolders.Nodes.Add(BuildNode(fn, sel));
                        if (sel == null)
                        {
                            CheckKind("inbox");
                            CheckKind("sent");
                            // 根目錄（最上層）若直接有郵件，預設也勾選它
                            if (rootCount > 0)
                            {
                                foreach (TreeNode n in _tvFolders.Nodes)
                                {
                                    var rn = n.Tag as FolderNode;
                                    if (rn != null && rn.Kind == "root") { n.Checked = true; break; }
                                }
                            }
                        }
                        _tvFolders.ExpandAll();
                    }
                    _tvFolders.EndUpdate();
                    _loadingTree = false;
                    _treeLoading = false;
                    _lblStatus.Text = err != null ? "讀取資料夾失敗：" + err : "資料夾已載入。";
                });
            });
        }

        private TreeNode BuildNode(FolderNode fn, HashSet<string> sel)
        {
            var tn = new TreeNode(fn.Name) { Tag = fn };
            if (sel != null && sel.Contains(fn.Path)) tn.Checked = true;
            foreach (var c in fn.Children) tn.Nodes.Add(BuildNode(c, sel));
            return tn;
        }

        private void TvFolders_AfterCheck(object sender, TreeViewEventArgs e)
        {
            if (!_loadingTree) SaveCurrentTreeChecks();
        }

        private void CheckKindOnly(string kind)
        {
            if (_tvFolders.Nodes.Count == 0) return;
            _loadingTree = true;
            SetAllChecked(false);
            CheckKind(kind);
            _loadingTree = false;
            SaveCurrentTreeChecks();
        }

        private void SetAllChecked(bool ck)
        {
            if (_tvFolders.Nodes.Count == 0) return;
            _loadingTree = true;
            SetAllCheckedRec(_tvFolders.Nodes, ck);
            _loadingTree = false;
            SaveCurrentTreeChecks();
        }

        private void SetAllCheckedRec(TreeNodeCollection nodes, bool ck)
        {
            foreach (TreeNode n in nodes)
            {
                n.Checked = ck;
                SetAllCheckedRec(n.Nodes, ck);
            }
        }

        private void CheckKind(string kind)
        {
            foreach (TreeNode n in _tvFolders.Nodes) CheckKindRec(n, kind);
        }

        private void CheckKindRec(TreeNode n, string kind)
        {
            var fn = n.Tag as FolderNode;
            if (fn != null && fn.Kind == kind) n.Checked = true;
            foreach (TreeNode c in n.Nodes) CheckKindRec(c, kind);
        }

        private List<FolderInfo> GetCheckedFolderPaths()
        {
            var result = new List<FolderInfo>();
            CollectChecked(_tvFolders.Nodes, result);
            return result;
        }

        private void CollectChecked(TreeNodeCollection nodes, List<FolderInfo> list)
        {
            foreach (TreeNode n in nodes)
            {
                var fn = n.Tag as FolderNode;
                if (fn != null && n.Checked)
                {
                    list.Add(new FolderInfo { Path = fn.Path, Kind = fn.Kind });
                    AddDescendants(fn, list);
                }
                else CollectChecked(n.Nodes, list);
            }
        }

        private void AddDescendants(FolderNode fn, List<FolderInfo> list)
        {
            foreach (var c in fn.Children)
            {
                list.Add(new FolderInfo { Path = c.Path, Kind = c.Kind });
                AddDescendants(c, list);
            }
        }

        private void SaveCurrentTreeChecks()
        {
            if (_tvFolders.Nodes.Count == 0) return;
            var store = CurrentStore();
            if (store == null) return;
            var sel = GetCheckedFolderPaths().Select(EncodeFolder).ToList();
            var st = _settings.Stores.FirstOrDefault(x => x.StoreId == store.StoreId);
            if (st == null)
            {
                st = new StoreSetting { StoreId = store.StoreId, DisplayName = store.DisplayName };
                _settings.Stores.Add(st);
            }
            st.SelectedFolders = sel;
        }

        private StoreInfo CurrentStore()
        {
            if (_lvStores.SelectedItems.Count > 0) return _lvStores.SelectedItems[0].Tag as StoreInfo;
            return null;
        }

        private static string EncodeFolder(FolderInfo f) => f.Kind + "::" + f.Path;

        private static FolderInfo DecodeFolder(string s)
        {
            int i = s.IndexOf("::", StringComparison.Ordinal);
            if (i < 0) return new FolderInfo { Kind = "other", Path = s };
            return new FolderInfo { Kind = s.Substring(0, i), Path = s.Substring(i + 2) };
        }

        private List<FolderInfo> GetSavedFolderSelection(string storeId)
        {
            var st = _settings.Stores.FirstOrDefault(x => x.StoreId == storeId);
            if (st == null) return new List<FolderInfo>();
            return st.SelectedFolders.Select(DecodeFolder).ToList();
        }

        // ------------------------------------------------------------------ 啟動時自動索引
        private void ArmAutoIndexOnStartup()
        {
            if (!_settings.AutoIndexOnStartup || _autoIndexPending) return;
            _autoIndexPending = true;
            _autoIndexTicks = 0;
            _autoIndexTimer.Stop();
            _autoIndexTimer.Start();
        }

        private void AutoIndexTimer_Tick(object sender, EventArgs e)
        {
            if (!_autoIndexPending) { _autoIndexTimer.Stop(); return; }
            if (_busy) return;                        // 使用者已手動開始動作 → 等它結束
            _autoIndexTicks++;
            if ((_treeLoading || _tvFolders.Nodes.Count == 0) && _autoIndexTicks < 20)
                return;                               // 等資料夾樹載入（最多等約 14 秒）
            _autoIndexTimer.Stop();
            _autoIndexPending = false;
            if (_db == null) return;
            if (GetCheckedStores().Count == 0)
            {
                _lblStatus.Text = Lang.T("未勾選郵件來源，略過啟動時自動建立索引。");
                return;
            }
            StartupLog.Log("啟動時自動建立/更新索引");
            StartIndex(false, true);
        }

        // ------------------------------------------------------------------ 索引
        private void StartIndex(bool rebuild, bool auto = false)
        {
            if (_db == null) { Err("索引資料庫不可用。"); return; }
            if (!auto && _autoIndexPending)
            {
                // 使用者手動按下索引 → 取消尚未啟動的「啟動時自動索引」
                _autoIndexPending = false;
                _autoIndexTimer.Stop();
            }
            SaveCurrentTreeChecks();
            var stores = GetCheckedStores();
            if (stores.Count == 0) { Err("請先在「郵件來源」勾選至少一個存放區。"); return; }

            var plan = new List<KeyValuePair<StoreInfo, List<FolderInfo>>>();
            var defaulted = new List<StoreInfo>();
            foreach (var s in stores)
            {
                var sel = GetSavedFolderSelection(s.StoreId);
                if (sel.Count == 0)
                {
                    // 未設定資料夾的存放區：建立索引時自動採用預設（收件匣＋寄件匣）
                    defaulted.Add(s);
                    plan.Add(new KeyValuePair<StoreInfo, List<FolderInfo>>(s, null));
                }
                else
                {
                    plan.Add(new KeyValuePair<StoreInfo, List<FolderInfo>>(s, sel));
                }
            }
            if (plan.Count == 0)
            {
                Err("請先在「郵件來源」勾選至少一個存放區。");
                return;
            }

            if (!auto && !_settings.HintShown)
            {
                MessageBox.Show(this,
                    "首次建立索引前的小提醒：\n\n" +
                    "1. 索引期間請不要關閉 Outlook；\n" +
                    "2. 若 Outlook 彈出「程式嘗試存取…」安全性警告，請點選「允許」；\n" +
                    "3. 大型 PST 首次索引可能需要一段時間，可隨時按「取消」。",
                    "開始索引", MessageBoxButtons.OK, MessageBoxIcon.Information);
                _settings.HintShown = true;
            }

            string skipMsg = defaulted.Count > 0
                ? "\n（未設定資料夾的存放區將使用預設：收件匣＋寄件匣 → " + string.Join("、", defaulted.Select(x => x.DisplayName)) + "）"
                : "";
            if (!auto && MessageBox.Show(this,
                "開始建立/更新索引？（" + plan.Count + " 個存放區）" + skipMsg,
                "確認", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK) return;

            _cts = new CancellationTokenSource();
            var token = _cts.Token;
            if (auto) BeginBackgroundIndex();
            else SetBusy(true, "正在建立索引…", true);
            var db = _db;
            _indexTask = Task.Run(() =>
            {
                long total = 0;
                try
                {
                    var indexer = new Indexer(db);
                    indexer.StatusChanged += (fp, msg) => Ui(() =>
                    {
                        // 背景索引期間若狀態列正顯示搜尋結果，不要用索引進度蓋掉
                        if (auto && _searchResultShown) return;
                        _lblStatus.Text = "[" + fp + "] " + msg;
                    });
                    indexer.FolderProgress += (fp, done, all) => Ui(() =>
                    {
                        if (all > 0)
                        {
                            _progress.Style = ProgressBarStyle.Blocks;
                            _progress.Maximum = (int)Math.Min(all, int.MaxValue);
                            _progress.Value = (int)Math.Min(done, int.MaxValue);
                        }
                        else _progress.Style = ProgressBarStyle.Marquee;
                    });
                    foreach (var kv in plan)
                    {
                        if (token.IsCancellationRequested) break;
                        var folders = kv.Value;
                        if (folders == null)
                        {
                            folders = ResolveDefaultFolders(kv.Key.StoreId);
                            if (folders.Count == 0)
                                Ui(() => _lblStatus.Text = "[" + kv.Key.DisplayName + "] 找不到預設資料夾（收件匣／寄件匣），已略過");
                        }
                        // 先移除「先前已索引、但本次未勾選」的資料夾，讓索引嚴格反映勾選狀態
                        var keepPaths = new HashSet<string>(folders.Select(f => f.Path));
                        indexer.PurgeUnselected(kv.Key, keepPaths, () => token.IsCancellationRequested);
                        if (folders.Count > 0)
                            total += indexer.Run(kv.Key, folders, rebuild, () => token.IsCancellationRequested);
                    }
                }
                catch (Exception ex)
                {
                    Ui(() => Err("索引失敗：" + ex.Message));
                }
                finally
                {
                    string final = token.IsCancellationRequested
                        ? "索引已取消（已保留進度）；下次「建立/更新索引」會從中斷的資料夾續傳。"
                        : (total > 0 ? "索引完成，共 " + total + " 封。索引涵蓋左側勾選的資料夾；取消勾選後請再按「建立/更新索引」以同步更新。" : "沒有可索引的郵件。");
                    Ui(() =>
                    {
                        if (auto) EndBackgroundIndex();
                        else SetBusy(false, "");
                        _lblStatus.Text = final;
                    });
                    try { _cts.Dispose(); } catch { }
                    _cts = null;
                }
            });
        }

        /// <summary>解析存放區的預設資料夾（收件匣＋寄件匣與其子資料夾）。</summary>
        private static List<FolderInfo> ResolveDefaultFolders(string storeId)
        {
            var result = new List<FolderInfo>();
            try
            {
                var tree = OutlookService.GetFolderTree(storeId);
                CollectDefaultFolders(tree, result);
            }
            catch { }
            return result;
        }

        private static void CollectDefaultFolders(List<FolderNode> nodes, List<FolderInfo> list)
        {
            foreach (var fn in nodes)
            {
                if (fn.Kind == "inbox" || fn.Kind == "sent")
                {
                    list.Add(new FolderInfo { Path = fn.Path, Kind = fn.Kind });
                    AddDescendantInfos(fn, list);
                }
                else
                {
                    CollectDefaultFolders(fn.Children, list);
                }
            }
        }

        private static void AddDescendantInfos(FolderNode fn, List<FolderInfo> list)
        {
            foreach (var c in fn.Children)
            {
                list.Add(new FolderInfo { Path = c.Path, Kind = c.Kind });
                AddDescendantInfos(c, list);
            }
        }

        private List<StoreInfo> GetCheckedStores()
        {
            return _lvStores.CheckedItems.Cast<ListViewItem>().Select(li => li.Tag as StoreInfo).Where(s => s != null).ToList();
        }

        // ------------------------------------------------------------------ 搜尋
        private void DoSearch()
        {
            if (_db == null) { Err("索引資料庫不可用。"); return; }
            SaveCurrentTreeChecks();
            string kw = _txtKeyword.Text.Trim();
            var keywords = kw.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);

            string folderKind = null;
            List<string> folderPaths = null;
            switch (_cmbFolderFilter.SelectedIndex)
            {
                case 1: folderKind = "inbox"; break;
                case 2: folderKind = "sent"; break;
                case 3:
                    folderPaths = GetCheckedFolderPaths().Select(f => f.Path).Distinct().ToList();
                    if (folderPaths.Count == 0) { Err("請先在左側資料夾樹勾選要搜尋的資料夾（自訂模式）。"); return; }
                    break;
            }
            DateTime? from = _chkDate.Checked ? (DateTime?)_dtFrom.Value.Date : null;
            DateTime? to = _chkDate.Checked ? (DateTime?)_dtTo.Value.Date : null;
            string sender = _txtSender.Text.Trim();
            if (keywords.Length == 0 && sender.Length == 0 && !from.HasValue && folderKind == null && folderPaths == null)
            { Err("請輸入至少一個搜尋條件（關鍵字、寄件者或日期）。"); return; }

            _highlightTerms = BuildHighlightTerms(keywords, sender);
            _searchResultShown = false;
            SetBusy(true, "搜尋中…");
            var db = _db;
            Task.Run(() =>
            {
                try
                {
                    var results = db.Search(keywords, folderPaths, from, to, sender, folderKind, 500);
                    Ui(() =>
                    {
                        PopulateGrid(results);
                        SetBusy(false, "");
                    });
                }
                catch (Exception ex)
                {
                    Ui(() => { Err("搜尋失敗：" + ex.Message); SetBusy(false, "就緒"); });
                }
            });
        }

        private void PopulateGrid(List<SearchResultItem> results)
        {
            _searchResultShown = true;
            _grid.Rows.Clear();
            foreach (var r in results)
            {
                int idx = _grid.Rows.Add();
                var row = _grid.Rows[idx];
                row.Cells[0].Value = r.ReceivedTime;
                row.Cells[1].Value = r.FromName + (string.IsNullOrEmpty(r.FromEmail) ? "" : " <" + r.FromEmail + ">");
                row.Cells[2].Value = r.Subject;
                row.Cells[3].Value = FolderDisplay(r.FolderPath);
                row.Cells[4].Value = r.Snippet;
                row.Cells[5].Value = r.StoreName;
                row.Cells[6].Value = r.Attachments;
                row.Tag = r;
            }
            _lblStatus.Text = "找到 " + results.Count + " 筆" + (results.Count >= 500 ? "（已達顯示上限 500 筆）" : "")
                + "。" + (_backgroundIndex ? Lang.T("（背景索引進行中，部分結果可能尚未更新）") : "")
                + "雙擊即可於 Outlook 開啟。";
        }

        // ------------------------------------------------------------------ 搜尋反白（關鍵字／寄件者）
        private static List<string> BuildHighlightTerms(string[] keywords, string sender)
        {
            var list = new List<string>();
            if (keywords != null)
                foreach (var k in keywords) if (!string.IsNullOrWhiteSpace(k)) list.Add(k.Trim());
            if (!string.IsNullOrWhiteSpace(sender)) list.Add(sender.Trim());
            return list.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }

        private struct MatchRange
        {
            public int Start;
            public int Length;
            public MatchRange(int start, int length) { Start = start; Length = length; }
        }

        private static List<MatchRange> FindMatchRanges(string text, List<string> terms)
        {
            var ranges = new List<MatchRange>();
            foreach (var term in terms)
            {
                if (string.IsNullOrEmpty(term)) continue;
                int idx = 0;
                while (idx < text.Length)
                {
                    int p = text.IndexOf(term, idx, StringComparison.OrdinalIgnoreCase);
                    if (p < 0) break;
                    ranges.Add(new MatchRange(p, term.Length));
                    idx = p + term.Length;
                }
            }
            if (ranges.Count == 0) return ranges;
            ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            var merged = new List<MatchRange>();
            int coverEnd = -1;
            foreach (var r in ranges)
            {
                int s = Math.Max(r.Start, coverEnd);
                int e = r.Start + r.Length;
                if (e <= s) continue;
                merged.Add(new MatchRange(s, e - s));
                coverEnd = e;
            }
            return merged;
        }

        private void Grid_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            var terms = _highlightTerms;
            if (terms == null || terms.Count == 0) return;
            if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
            int col = e.ColumnIndex;
            // 反白欄位：寄件者(1) / 主旨(2) / 資料夾(3) / 摘要(4) / 附件(6)
            if (col != 1 && col != 2 && col != 3 && col != 4 && col != 6) return;
            string text = e.FormattedValue as string;
            if (string.IsNullOrEmpty(text)) return;
            var ranges = FindMatchRanges(text, terms);
            if (ranges.Count == 0) return;   // 沒命中→維持預設繪製
            var g = e.Graphics;
            if (g == null) return;
            try
            {
                var style = e.CellStyle;
                bool selected = (e.State & DataGridViewElementStates.Selected) != 0;
                Color fore = selected ? style.SelectionForeColor : style.ForeColor;
                var font = style.Font ?? _grid.DefaultCellStyle.Font ?? _grid.Font;
                var flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine;

                e.PaintBackground(e.CellBounds, true);
                e.Paint(e.CellBounds, DataGridViewPaintParts.Border);

                int left = e.CellBounds.Left + 2 + style.Padding.Left;
                int right = e.CellBounds.Right - 2 - style.Padding.Right;
                var lineH = TextRenderer.MeasureText("Ag", font, new Size(int.MaxValue, int.MaxValue), flags).Height;
                int top = e.CellBounds.Top + Math.Max(0, (e.CellBounds.Height - lineH) / 2);

                var saved = g.Save();
                g.SetClip(new Rectangle(e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Width, e.CellBounds.Height));
                int cursor = 0;
                int x = left;
                bool truncated = false;
                using (var hl = new SolidBrush(Color.FromArgb(255, 235, 59)))
                {
                    foreach (var r in ranges)
                    {
                        if (r.Start > cursor)
                        {
                            string seg = text.Substring(cursor, r.Start - cursor);
                            int wSeg = MeasureTextWidth(seg, font, flags);
                            if (x + wSeg > right) { truncated = true; break; }
                            TextRenderer.DrawText(g, seg, font, new Point(x, top), fore, flags);
                            x += wSeg;
                        }
                        string mt = text.Substring(r.Start, r.Length);
                        int wm = MeasureTextWidth(mt, font, flags);
                        if (x + wm > right) { truncated = true; break; }
                        g.FillRectangle(hl, x, top, wm, lineH);
                        TextRenderer.DrawText(g, mt, font, new Point(x, top), Color.Black, flags);
                        x += wm;
                        cursor = r.Start + r.Length;
                    }
                    if (!truncated && cursor < text.Length)
                    {
                        string tail = text.Substring(cursor);
                        int wt = MeasureTextWidth(tail, font, flags);
                        if (x + wt > right) truncated = true;
                        else TextRenderer.DrawText(g, tail, font, new Point(x, top), fore, flags);
                    }
                    if (truncated)
                        TextRenderer.DrawText(g, "…", font, new Point(x, top), fore, flags);
                }
                g.Restore(saved);

                e.Paint(e.CellBounds, DataGridViewPaintParts.Focus);
                e.Handled = true;
            }
            catch { /* 失敗時維持預設繪製 */ }
        }

        private static int MeasureTextWidth(string s, Font font, TextFormatFlags flags)
        {
            return TextRenderer.MeasureText(s, font, new Size(int.MaxValue, int.MaxValue), flags).Width;
        }

        // ------------------------------------------------------------------ 開啟郵件
        private void OpenSelected()
        {
            if (_grid.SelectedRows.Count == 0) return;
            var item = _grid.SelectedRows[0].Tag as SearchResultItem;
            if (item == null) return;
            SetBusy(true, "正在於 Outlook 開啟…");
            Task.Run(() =>
            {
                try { OutlookService.OpenItem(item.EntryId, item.StoreId); }
                catch (Exception ex) { Ui(() => Err("無法開啟郵件：" + ex.Message)); }
                finally { Ui(() => SetBusy(false, "就緒")); }
            });
        }

        // ------------------------------------------------------------------ V2：統計 / 匯出
        private void ShowStats()
        {
            if (_db == null) { Err("索引資料庫不可用。"); return; }
            SetBusy(true, "計算統計…");
            var db = _db;
            Task.Run(() =>
            {
                try
                {
                    var stats = db.GetStats();
                    if (stats.Total <= 0) { Ui(() => { Err("尚未建立索引，無統計資料。"); SetBusy(false, "就緒"); }); return; }
                    Ui(() => { SetBusy(false, ""); using (var d = new UI.StatsDialog(stats)) d.ShowDialog(this); });
                }
                catch (Exception ex)
                {
                    Ui(() => { Err("統計失敗：" + ex.Message); SetBusy(false, "就緒"); });
                }
            });
        }

        private void ExportCsv()
        {
            if (_grid.Rows.Count == 0) { Err("目前沒有可匯出的搜尋結果（請先搜尋）。"); return; }
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = "匯出搜尋結果";
                dlg.Filter = "CSV 檔 (*.csv)|*.csv|所有檔案 (*.*)|*.*";
                dlg.FileName = "PstSearch結果_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv";
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("日期,寄件者,寄件者Email,主旨,資料夾,存放區,附件,摘要");
                    foreach (DataGridViewRow row in _grid.Rows)
                    {
                        var it = row.Tag as SearchResultItem;
                        if (it == null) continue;
                        sb.AppendLine(string.Join(",",
                            Csv(it.ReceivedTime), Csv(it.FromName), Csv(it.FromEmail),
                            Csv(it.Subject), Csv(FolderDisplay(it.FolderPath)), Csv(it.StoreName),
                            Csv(it.Attachments), Csv(it.Snippet)));
                    }
                    System.IO.File.WriteAllText(dlg.FileName, sb.ToString(), new System.Text.UTF8Encoding(true));
                    MessageBox.Show(this, "已匯出 " + _grid.Rows.Count + " 列至：\n" + dlg.FileName, "匯出", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex) { Err("匯出失敗：" + ex.Message); }
            }
        }

        /// <summary>CSV 欄位脫逸（含逗號/引號/換行時以雙引號包裹）。</summary>
        private static string Csv(string s)
        {
            if (s == null) return "";
            s = s.Replace("\"", "\"\"");
            if (s.Contains(",") || s.Contains("\"") || s.Contains("\n") || s.Contains("\r"))
                return "\"" + s + "\"";
            return s;
        }

        /// <summary>資料夾顯示文字：根目錄（空路徑）顯示為「(最上層)」。</summary>
        private static string FolderDisplay(string path)
        {
            return string.IsNullOrEmpty(path) ? Lang.T("(最上層)") : path;
        }

        // ------------------------------------------------------------------ 工具
        private static bool PathEquals(string a, string b)
        {
            try
            {
                return string.Equals(Path.GetFullPath(a ?? ""), Path.GetFullPath(b ?? ""), StringComparison.OrdinalIgnoreCase);
            }
            catch { return string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }
        }

        private void SetBusy(bool busy, string status, bool indexing = false)
        {
            _busy = busy;
            if (indexing) _indexing = busy;
            else if (!busy && !_backgroundIndex) _indexing = false;
            ApplyBusyState();
            if (!string.IsNullOrEmpty(status)) _lblStatus.Text = status;
            if (!busy && !_indexing) { _progress.Style = ProgressBarStyle.Blocks; _progress.Value = 0; }
        }

        /// <summary>
        /// 依目前狀態（前景操作／索引中／背景索引）計算控制項可用性。
        /// 背景索引時：仍可輸入搜尋條件、搜尋、匯出、統計；僅停用來源/資料夾設定與索引按鈕。
        /// </summary>
        private void ApplyBusyState()
        {
            bool idle = !_busy && !_indexing;
            bool searchReady = !_busy && _db != null;
            _btnIndex.Enabled = idle && _db != null;
            _btnRebuild.Enabled = idle && _db != null;
            _btnSearch.Enabled = searchReady;
            _btnCancel.Enabled = _indexing;
            _btnBrowseDir.Enabled = idle && _rbExternalPst.Checked;
            _btnRefreshStores.Enabled = idle;
            _rbCurrentPst.Enabled = idle;
            _rbExternalPst.Enabled = idle;
            _lvStores.Enabled = idle;
            _tvFolders.Enabled = idle;
            _btnInbox.Enabled = idle;
            _btnSent.Enabled = idle;
            _btnAllFolders.Enabled = idle;
            _btnClearFolders.Enabled = idle;
            _btnAllStores.Enabled = idle;
            _btnClearStores.Enabled = idle;
            _txtKeyword.Enabled = !_busy;
            _txtSender.Enabled = !_busy;
            _chkDate.Enabled = !_busy;
            _dtFrom.Enabled = !_busy;
            _dtTo.Enabled = !_busy;
            _cmbFolderFilter.Enabled = !_busy;
            _btnClearSearch.Enabled = !_busy;
            _btnStats.Enabled = !_busy;
            _btnExport.Enabled = !_busy;
            if (_miRefresh != null) _miRefresh.Enabled = idle;
            if (_miAutoIndex != null) _miAutoIndex.Enabled = idle;
        }

        /// <summary>啟動時自動索引：以背景方式進行，不鎖住搜尋介面。</summary>
        private void BeginBackgroundIndex()
        {
            _backgroundIndex = true;
            _indexing = true;
            ApplyBusyState();
            _lblStatus.Text = Lang.T("啟動時自動建立/更新索引（背景執行，可同時搜尋）…");
        }

        private void EndBackgroundIndex()
        {
            _backgroundIndex = false;
            _indexing = false;
            ApplyBusyState();
            _progress.Style = ProgressBarStyle.Blocks;
            _progress.Value = 0;
        }

        private void Ui(Action a)
        {
            if (IsDisposed) return;
            try
            {
                if (InvokeRequired) BeginInvoke(a);
                else a();
            }
            catch { }
        }

        private void Err(string text)
        {
            MessageBox.Show(this, Lang.T(text), Lang.T("錯誤"), MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
