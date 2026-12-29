using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 步骤 2：配置四个目标台账路径与导入策略选项（2×2 卡片网格 + 自动识别年份/最新寿期表）
    /// </summary>
    public class StepTargetPanel : UserControl
    {
        private class TargetCardRefs
        {
            public int Key;
            public CheckBox ChkEnable;
            public TextBox TxtPath;
            public Button BtnBrowse;
            public Label LblStatusDot;
            public Label LblStatusText;
            public Label LblMeta;
        }

        private readonly Dictionary<int, TargetCardRefs> _cards = new Dictionary<int, TargetCardRefs>();
        private Button _btnScanDir;
        private Button _btnRefreshInfo;
        private Label _lblScanHint;

        private RadioButton _rbOutputDir;
        private RadioButton _rbOverwrite;
        private TextBox _txtOutputDir;
        private Button _btnBrowseOut;
        private CheckBox _chkPreferFullPower;
        private CheckBox _chkUpdateCharts;
        private CheckBox _chkOverwriteRight;

        private bool _isInspecting;

        public event EventHandler ConfigChanged;
        public event Action<bool, string> BusyStateChanged;

        public StepTargetPanel()
        {
            Dock = DockStyle.Fill;
            BackColor = Theme.BgPage;
            Font = Theme.FontBody;
            Padding = new Padding(20, 14, 20, 12);
            InitializeUI();
        }

        private void InitializeUI()
        {
            var root = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.BgPage
            };
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 148));

            // 1. 顶部工具栏
            var topBar = new Panel { Dock = DockStyle.Fill };
            var leftFlow = new FlowLayoutPanel { Dock = DockStyle.Left, Width = 390, Padding = new Padding(0, 3, 0, 0) };
            _btnScanDir = Theme.CreatePrimaryButton("一键扫描目录匹配 4 个台账...", 220, 32);
            _btnRefreshInfo = Theme.CreateDefaultButton("刷新台账信息", 118, 32);
            _btnScanDir.Click += BtnScanDir_Click;
            _btnRefreshInfo.Click += (s, e) => RefreshTargetMetaAsync();
            leftFlow.Controls.Add(_btnScanDir);
            leftFlow.Controls.Add(_btnRefreshInfo);

            _lblScanHint = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Theme.TextSecondary,
                Text = "勾选需要更新的台账，系统会自动识别文件名年份与最新寿期工作表"
            };
            topBar.Controls.Add(_lblScanHint);
            topBar.Controls.Add(leftFlow);

            // 2. 2×2 台账卡片网格
            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 2,
                Margin = new Padding(0, 6, 0, 10)
            };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            grid.RowStyles.Add(new RowStyle(SizeType.Percent, 50));

            grid.Controls.Add(CreateTargetCard(1, "1. 放射性总碘趋势跟踪图", "Excel 文件|*.xlsx;*.xls", "按寿期跟踪 SUM(I-131~135) 与均值控制线"), 0, 0);
            grid.Controls.Add(CreateTargetCard(2, "2. 一回路放化趋势跟踪 (.xls)", "Excel 文件|*.xls;*.xlsx", "原生保留旧版 .xls 与所有核素趋势图表"), 1, 0);
            grid.Controls.Add(CreateTargetCard(3, "3. 排污水阳电导率和氯离子跟踪", "Excel 文件|*.xlsx;*.xls", "按 1#X月 / 2#X月 映射 JEA10~JEA40 四通道"), 0, 1);
            grid.Controls.Add(CreateTargetCard(4, "4. 一回路控制指标及重要指标跟踪", "Excel 文件|*.xlsx;*.xls", "左侧每日常规指标 + 右侧三班 H2(在线表)/NH3"), 1, 1);

            // 3. 底部策略与输出选项卡片
            var optCard = Theme.CreateCardPanel();
            optCard.Dock = DockStyle.Fill;
            optCard.Padding = new Padding(14, 10, 14, 10);

            var optLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 4 };
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 290));
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92));
            optLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            optLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            optLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            optLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));

            var lblOptTitle = new Label
            {
                Text = "输出模式与导入策略",
                Font = Theme.FontCardTitle,
                ForeColor = Theme.TextPrimary,
                AutoSize = true
            };

            _rbOutputDir = new RadioButton { Text = "输出到指定目录（不修改原文件，推荐）", Checked = true, AutoSize = true, Anchor = AnchorStyles.Left };
            _txtOutputDir = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right };
            _btnBrowseOut = Theme.CreateDefaultButton("浏览...", 82, 26);
            _btnBrowseOut.Click += (s, e) =>
            {
                using (var dlg = new FolderBrowserDialog { Description = "选择导出结果保存目录" })
                {
                    if (dlg.ShowDialog() == DialogResult.OK)
                    {
                        _txtOutputDir.Text = dlg.SelectedPath;
                        NotifyChanged();
                    }
                }
            };

            _rbOverwrite = new RadioButton { Text = "直接更新原文件（更新前自动创建 .bak 备份）", AutoSize = true, Anchor = AnchorStyles.Left };
            _rbOutputDir.CheckedChanged += (s, e) => { SyncOutputModeUI(); NotifyChanged(); };
            _rbOverwrite.CheckedChanged += (s, e) => { SyncOutputModeUI(); NotifyChanged(); };

            _chkPreferFullPower = new CheckBox { Text = "总碘图同日多条数据时优先取满功率(100%)", Checked = true, AutoSize = true, Anchor = AnchorStyles.Left };
            _chkUpdateCharts = new CheckBox { Text = "自动扩展趋势图 Series 数据区域", Checked = true, AutoSize = true, Anchor = AnchorStyles.Left };
            _chkOverwriteRight = new CheckBox { Text = "覆盖更新已有的 H2(在线表)/NH3 数值", Checked = false, AutoSize = true, Anchor = AnchorStyles.Left };

            _chkPreferFullPower.CheckedChanged += (s, e) => NotifyChanged();
            _chkUpdateCharts.CheckedChanged += (s, e) => NotifyChanged();
            _chkOverwriteRight.CheckedChanged += (s, e) => NotifyChanged();

            optLayout.Controls.Add(lblOptTitle, 0, 0);
            optLayout.SetColumnSpan(lblOptTitle, 3);
            optLayout.Controls.Add(_rbOutputDir, 0, 1);
            optLayout.Controls.Add(_txtOutputDir, 1, 1);
            optLayout.Controls.Add(_btnBrowseOut, 2, 1);
            optLayout.Controls.Add(_rbOverwrite, 0, 2);
            optLayout.Controls.Add(_chkPreferFullPower, 1, 2);
            optLayout.Controls.Add(_chkUpdateCharts, 0, 3);
            optLayout.Controls.Add(_chkOverwriteRight, 1, 3);

            optCard.Controls.Add(optLayout);

            root.Controls.Add(topBar, 0, 0);
            root.Controls.Add(grid, 0, 1);
            root.Controls.Add(optCard, 0, 2);
            Controls.Add(root);
        }

        private Panel CreateTargetCard(int key, string title, string filter, string subtitle)
        {
            var card = Theme.CreateCardPanel();
            card.Dock = DockStyle.Fill;
            card.Margin = new Padding(5);
            card.Padding = new Padding(14, 10, 14, 10);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 4 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 20));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var headerPanel = new Panel { Dock = DockStyle.Fill };
            var chk = new CheckBox
            {
                Text = title,
                Checked = true,
                AutoSize = true,
                Font = Theme.FontCardTitle,
                ForeColor = Theme.TextPrimary,
                Location = new Point(0, 2)
            };

            var statusFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Padding = new Padding(0, 3, 0, 0)
            };
            var lblDot = new Label
            {
                Text = "●",
                AutoSize = true,
                ForeColor = Theme.Error,
                Font = Theme.FontBodyBold
            };
            var lblStatus = new Label
            {
                Text = "未配置",
                AutoSize = true,
                ForeColor = Theme.Error,
                Font = Theme.FontSmall
            };
            statusFlow.Controls.Add(lblDot);
            statusFlow.Controls.Add(lblStatus);

            headerPanel.Controls.Add(chk);
            headerPanel.Controls.Add(statusFlow);

            var lblSub = new Label
            {
                Text = subtitle,
                ForeColor = Theme.TextSecondary,
                Font = Theme.FontSmall,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };

            var txt = new TextBox
            {
                Dock = DockStyle.Fill,
                Anchor = AnchorStyles.Left | AnchorStyles.Right,
                Font = Theme.FontBody
            };
            var btn = Theme.CreateDefaultButton("浏览...", 76, 26);

            var lblMeta = new Label
            {
                Dock = DockStyle.Fill,
                ForeColor = Theme.TextSecondary,
                Font = Theme.FontSmall,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "年份：-    |    工作表：-"
            };

            var refs = new TargetCardRefs
            {
                Key = key,
                ChkEnable = chk,
                TxtPath = txt,
                BtnBrowse = btn,
                LblStatusDot = lblDot,
                LblStatusText = lblStatus,
                LblMeta = lblMeta
            };
            _cards[key] = refs;

            chk.CheckedChanged += (s, e) =>
            {
                txt.Enabled = chk.Checked;
                btn.Enabled = chk.Checked;
                UpdateCardQuickStatus(refs);
                NotifyChanged();
            };
            txt.TextChanged += (s, e) =>
            {
                UpdateCardQuickStatus(refs);
                NotifyChanged();
            };
            btn.Click += (s, e) =>
            {
                using (var dlg = new OpenFileDialog { Filter = filter, Title = "选择 " + title })
                {
                    if (dlg.ShowDialog() == DialogResult.OK)
                    {
                        txt.Text = dlg.FileName;
                        RefreshTargetMetaAsync();
                    }
                }
            };

            layout.Controls.Add(headerPanel, 0, 0);
            layout.SetColumnSpan(headerPanel, 2);
            layout.Controls.Add(lblSub, 0, 1);
            layout.SetColumnSpan(lblSub, 2);
            layout.Controls.Add(txt, 0, 2);
            layout.Controls.Add(btn, 1, 2);
            layout.Controls.Add(lblMeta, 0, 3);
            layout.SetColumnSpan(lblMeta, 2);

            card.Controls.Add(layout);
            return card;
        }

        private void UpdateCardQuickStatus(TargetCardRefs refs)
        {
            string p = (refs.TxtPath.Text ?? "").Trim();
            bool exists = !string.IsNullOrWhiteSpace(p) && File.Exists(p);
            int? yr = ExcelHelper.ExtractYearFromFileName(p);
            string yrText = yr.HasValue ? (yr.Value + "年") : "按寿期/不限";

            if (!refs.ChkEnable.Checked)
            {
                refs.LblStatusDot.ForeColor = Theme.SkipGray;
                refs.LblStatusText.ForeColor = Theme.SkipGray;
                refs.LblStatusText.Text = "已禁用";
            }
            else if (exists)
            {
                refs.LblStatusDot.ForeColor = Theme.Success;
                refs.LblStatusText.ForeColor = Theme.Success;
                refs.LblStatusText.Text = "文件存在";
            }
            else
            {
                refs.LblStatusDot.ForeColor = Theme.Error;
                refs.LblStatusText.ForeColor = Theme.Error;
                refs.LblStatusText.Text = string.IsNullOrEmpty(p) ? "未配置" : "文件不存在";
                refs.LblMeta.Text = "年份：" + yrText + "    |    工作表：-";
            }
        }

        private void BtnScanDir_Click(object sender, EventArgs e)
        {
            using (var dlg = new FolderBrowserDialog { Description = "选择存放四个目标台账文件的文件夹" })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                var files = Directory.GetFiles(dlg.SelectedPath, "*.xls*");
                int matched = 0;
                foreach (var f in files)
                {
                    string name = Path.GetFileName(f);
                    if (name.StartsWith("~$")) continue;
                    if (name.Contains("总碘")) { _cards[1].TxtPath.Text = f; matched++; }
                    else if (name.Contains("放化趋势")) { _cards[2].TxtPath.Text = f; matched++; }
                    else if (name.Contains("排污水")) { _cards[3].TxtPath.Text = f; matched++; }
                    else if (name.Contains("控制指标") || name.Contains("重要指标")) { _cards[4].TxtPath.Text = f; matched++; }
                }
                _lblScanHint.Text = string.Format("自动扫描完成：已匹配 {0} 个台账文件", matched);
                RefreshTargetMetaAsync();
            }
        }

        public async void RefreshTargetMetaAsync()
        {
            if (_isInspecting) return;
            _isInspecting = true;
            SetBusy(true, "正在读取目标台账年份与最新寿期工作表...");
            _btnRefreshInfo.Enabled = false;
            _btnScanDir.Enabled = false;

            string p1 = _cards[1].TxtPath.Text.Trim();
            string p2 = _cards[2].TxtPath.Text.Trim();
            string p3 = _cards[3].TxtPath.Text.Trim();
            string p4 = _cards[4].TxtPath.Text.Trim();

            try
            {
                var infos = await Task.Run(() =>
                {
                    var engine = new ImportEngine(null, null);
                    return engine.InspectTargets(p1, p2, p3, p4);
                });

                foreach (var kv in infos)
                {
                    if (!_cards.ContainsKey(kv.Key)) continue;
                    var refs = _cards[kv.Key];
                    var info = kv.Value;
                    UpdateCardQuickStatus(refs);
                    string yrText = info.FileYear.HasValue ? (info.FileYear.Value + "年（自动按年过滤）") : "不限年份（按寿期）";
                    refs.LblMeta.Text = string.Format("年份：{0}    |    最新工作表：{1}", yrText, info.LatestSheets ?? "-");
                }
            }
            catch (Exception ex)
            {
                _lblScanHint.Text = "读取台账信息异常：" + ex.Message;
            }
            finally
            {
                _isInspecting = false;
                _btnRefreshInfo.Enabled = true;
                _btnScanDir.Enabled = true;
                SetBusy(false, "目标台账检测完成");
                NotifyChanged();
            }
        }

        public void ApplySettings(AppSettings s)
        {
            if (s == null) return;
            _cards[1].TxtPath.Text = s.T1 ?? "";
            _cards[2].TxtPath.Text = s.T2 ?? "";
            _cards[3].TxtPath.Text = s.T3 ?? "";
            _cards[4].TxtPath.Text = s.T4 ?? "";
            _cards[1].ChkEnable.Checked = s.Enable1;
            _cards[2].ChkEnable.Checked = s.Enable2;
            _cards[3].ChkEnable.Checked = s.Enable3;
            _cards[4].ChkEnable.Checked = s.Enable4;

            _txtOutputDir.Text = s.OutputDir ?? "";
            if (string.Equals(s.Mode, "OVERWRITE", StringComparison.OrdinalIgnoreCase))
                _rbOverwrite.Checked = true;
            else
                _rbOutputDir.Checked = true;

            _chkPreferFullPower.Checked = s.PreferFullPower;
            _chkUpdateCharts.Checked = s.UpdateChart;
            _chkOverwriteRight.Checked = s.OverwriteRight;

            foreach (var refs in _cards.Values) UpdateCardQuickStatus(refs);
            SyncOutputModeUI();
        }

        public AppSettings ExtractSettings()
        {
            return new AppSettings
            {
                T1 = _cards[1].TxtPath.Text.Trim(),
                T2 = _cards[2].TxtPath.Text.Trim(),
                T3 = _cards[3].TxtPath.Text.Trim(),
                T4 = _cards[4].TxtPath.Text.Trim(),
                Enable1 = _cards[1].ChkEnable.Checked,
                Enable2 = _cards[2].ChkEnable.Checked,
                Enable3 = _cards[3].ChkEnable.Checked,
                Enable4 = _cards[4].ChkEnable.Checked,
                OutputDir = _txtOutputDir.Text.Trim(),
                Mode = _rbOverwrite.Checked ? "OVERWRITE" : "OUTPUT_DIR",
                PreferFullPower = _chkPreferFullPower.Checked,
                UpdateChart = _chkUpdateCharts.Checked,
                OverwriteRight = _chkOverwriteRight.Checked
            };
        }

        public void PopulateConfig(ImportConfig config)
        {
            config.TargetTotalIodinePath = _cards[1].TxtPath.Text.Trim();
            config.TargetRadiochemPath = _cards[2].TxtPath.Text.Trim();
            config.TargetBlowdownPath = _cards[3].TxtPath.Text.Trim();
            config.TargetPrimaryChemPath = _cards[4].TxtPath.Text.Trim();

            config.EnableTotalIodine = _cards[1].ChkEnable.Checked;
            config.EnableRadiochem = _cards[2].ChkEnable.Checked;
            config.EnableBlowdown = _cards[3].ChkEnable.Checked;
            config.EnablePrimaryChem = _cards[4].ChkEnable.Checked;

            config.OverwriteOriginal = _rbOverwrite.Checked;
            config.OutputDirectory = _txtOutputDir.Text.Trim();
            config.PreferFullPowerForTotalIodine = _chkPreferFullPower.Checked;
            config.UpdateChartRanges = _chkUpdateCharts.Checked;
            config.OverwriteExistingPrimaryRightValues = _chkOverwriteRight.Checked;
        }

        public bool HasAnyValidEnabledTarget()
        {
            return _cards.Values.Any(c =>
                c.ChkEnable.Checked &&
                !string.IsNullOrWhiteSpace(c.TxtPath.Text) &&
                File.Exists(c.TxtPath.Text.Trim()));
        }

        private void SyncOutputModeUI()
        {
            _txtOutputDir.Enabled = _rbOutputDir.Checked;
            _btnBrowseOut.Enabled = _rbOutputDir.Checked;
        }

        private void SetBusy(bool busy, string msg)
        {
            if (BusyStateChanged != null) BusyStateChanged(busy, msg);
        }

        private void NotifyChanged()
        {
            if (ConfigChanged != null) ConfigChanged(this, EventArgs.Empty);
        }
    }
}
