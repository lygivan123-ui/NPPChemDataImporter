using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 步骤 3：数据预览与异常值校验（按 4 个台账 Tab 分页 + 统计条 + 动作/机组/月份筛选 + 导出 UTF-8 BOM CSV）
    /// </summary>
    public class StepPreviewPanel : UserControl
    {
        private Label _lblStatAdd;
        private Label _lblStatFill;
        private Label _lblStatOverwrite;
        private Label _lblStatSkip;
        private Label _lblStatAbnormal;

        private ComboBox _cboAction;
        private ComboBox _cboUnit;
        private ComboBox _cboMonth;
        private Button _btnRefresh;
        private Button _btnExportCsv;

        private TabControl _tabControl;
        private readonly Dictionary<int, DataGridView> _grids = new Dictionary<int, DataGridView>();

        private PreviewResult _previewResult;
        private bool _isLoading;

        public event Action<bool, string> BusyStateChanged;
        public event Action<int> ProgressChanged;

        public PreviewResult LastPreviewResult { get { return _previewResult; } }

        public StepPreviewPanel()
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
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // 1. 顶部统计胶囊栏
            var statCard = Theme.CreateCardPanel();
            statCard.Dock = DockStyle.Fill;
            statCard.Padding = new Padding(12, 8, 12, 8);
            statCard.Margin = new Padding(0, 0, 0, 6);

            var statFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false
            };
            _lblStatAdd = CreateBadge("新增 0", Theme.Success, Theme.SuccessBg);
            _lblStatFill = CreateBadge("补全 0", Theme.FillBlue, Theme.FillBlueBg);
            _lblStatOverwrite = CreateBadge("覆盖 0", Theme.Warning, Theme.WarningBg);
            _lblStatSkip = CreateBadge("跳过 0", Theme.SkipGray, Color.FromArgb(243, 244, 246));
            _lblStatAbnormal = CreateBadge("异常标红 0", Theme.Error, Theme.ErrorBg);

            statFlow.Controls.Add(_lblStatAdd);
            statFlow.Controls.Add(_lblStatFill);
            statFlow.Controls.Add(_lblStatOverwrite);
            statFlow.Controls.Add(_lblStatSkip);
            statFlow.Controls.Add(_lblStatAbnormal);
            statCard.Controls.Add(statFlow);

            // 2. 筛选与导出栏
            var filterBar = new Panel { Dock = DockStyle.Fill };
            var leftFilter = new FlowLayoutPanel { Dock = DockStyle.Left, Width = 540, Padding = new Padding(0, 4, 0, 0) };

            leftFilter.Controls.Add(new Label { Text = "动作:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) });
            _cboAction = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 112 };
            _cboAction.Items.AddRange(new object[] { "全部动作", "仅写入项", "新增", "补全", "覆盖", "跳过", "仅异常标红" });
            _cboAction.SelectedIndex = 0;
            _cboAction.SelectedIndexChanged += (s, e) => RefreshGridBinding();
            leftFilter.Controls.Add(_cboAction);

            leftFilter.Controls.Add(new Label { Text = "机组:", AutoSize = true, Margin = new Padding(12, 6, 4, 0) });
            _cboUnit = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 80 };
            _cboUnit.Items.AddRange(new object[] { "全部", "1#", "2#" });
            _cboUnit.SelectedIndex = 0;
            _cboUnit.SelectedIndexChanged += (s, e) => RefreshGridBinding();
            leftFilter.Controls.Add(_cboUnit);

            leftFilter.Controls.Add(new Label { Text = "月份:", AutoSize = true, Margin = new Padding(12, 6, 4, 0) });
            _cboMonth = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 86 };
            _cboMonth.Items.Add("全部月份");
            for (int m = 1; m <= 12; m++) _cboMonth.Items.Add(m + "月");
            _cboMonth.SelectedIndex = 0;
            _cboMonth.SelectedIndexChanged += (s, e) => RefreshGridBinding();
            leftFilter.Controls.Add(_cboMonth);

            var rightBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                Width = 285,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(0, 3, 0, 0)
            };
            _btnExportCsv = Theme.CreateDefaultButton("导出预览报告 (.csv)", 152, 30);
            _btnRefresh = Theme.CreatePrimaryButton("重新预览", 96, 30);
            _btnExportCsv.Click += BtnExportCsv_Click;
            rightBtns.Controls.Add(_btnExportCsv);
            rightBtns.Controls.Add(_btnRefresh);

            filterBar.Controls.Add(leftFilter);
            filterBar.Controls.Add(rightBtns);

            // 3. 四个台账分页 TabControl
            _tabControl = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = Theme.FontBody,
                Padding = new Point(14, 6)
            };
            AddTab(1, "1. 放射性总碘趋势跟踪图");
            AddTab(2, "2. 一回路放化趋势跟踪");
            AddTab(3, "3. 排污水阳电导率和氯离子");
            AddTab(4, "4. 一回路控制指标及重要指标");

            root.Controls.Add(statCard, 0, 0);
            root.Controls.Add(filterBar, 0, 1);
            root.Controls.Add(_tabControl, 0, 2);
            Controls.Add(root);
        }

        public void BindRefreshHandler(EventHandler handler)
        {
            _btnRefresh.Click += handler;
        }

        private Label CreateBadge(string text, Color fg, Color bg)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = fg,
                BackColor = bg,
                Font = Theme.FontBodyBold,
                Padding = new Padding(10, 4, 10, 4),
                Margin = new Padding(0, 0, 10, 0)
            };
        }

        private void AddTab(int targetKey, string title)
        {
            var page = new TabPage(title) { BackColor = Color.White, Padding = new Padding(6) };
            var dgv = new DataGridView { Dock = DockStyle.Fill };
            Theme.StyleDataGridView(dgv);

            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "工作表", DataPropertyName = "Sheet", Width = 140 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "位置", DataPropertyName = "CellAddress", Width = 68 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "列名/指标", DataPropertyName = "ColumnName", Width = 135 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "动作", DataPropertyName = "ActionText", Width = 66 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "原值", DataPropertyName = "OldValue", Width = 92 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "新值", DataPropertyName = "NewValue", Width = 98 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "取样日期", DataPropertyName = "SampleDateText", Width = 96 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "机组", DataPropertyName = "UnitText", Width = 54 });
            dgv.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "说明 / 异常提示", DataPropertyName = "Reason", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });

            dgv.CellFormatting += Dgv_CellFormatting;

            page.Controls.Add(dgv);
            _tabControl.TabPages.Add(page);
            _grids[targetKey] = dgv;
        }

        private void Dgv_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            var dgv = sender as DataGridView;
            if (dgv == null || e.RowIndex < 0 || e.RowIndex >= dgv.Rows.Count) return;
            var item = dgv.Rows[e.RowIndex].DataBoundItem as PreviewItem;
            if (item == null) return;

            if (item.IsAbnormal)
            {
                e.CellStyle.BackColor = Theme.ErrorBg;
                e.CellStyle.ForeColor = Theme.Error;
                e.CellStyle.Font = Theme.FontBodyBold;
                return;
            }

            if (dgv.Columns[e.ColumnIndex].DataPropertyName == "ActionText")
            {
                e.CellStyle.Font = Theme.FontBodyBold;
                switch (item.Action)
                {
                    case PreviewAction.Add:
                        e.CellStyle.ForeColor = Theme.Success;
                        e.CellStyle.BackColor = Theme.SuccessBg;
                        break;
                    case PreviewAction.Fill:
                        e.CellStyle.ForeColor = Theme.FillBlue;
                        e.CellStyle.BackColor = Theme.FillBlueBg;
                        break;
                    case PreviewAction.Overwrite:
                        e.CellStyle.ForeColor = Theme.Warning;
                        e.CellStyle.BackColor = Theme.WarningBg;
                        break;
                    default:
                        e.CellStyle.ForeColor = Theme.SkipGray;
                        break;
                }
            }
            else if (item.Action == PreviewAction.Skip)
            {
                e.CellStyle.ForeColor = Theme.SkipGray;
            }
        }

        public async Task LoadPreviewAsync(ImportConfig config)
        {
            if (_isLoading) return;
            _isLoading = true;
            _btnRefresh.Enabled = false;
            _btnExportCsv.Enabled = false;
            SetBusy(true, "正在只读扫描源文件与四个目标台账，生成数据预览与异常校验...");
            ReportProgress(5);

            try
            {
                _previewResult = await Task.Run(() =>
                {
                    var engine = new ImportEngine(
                        null,
                        pct => BeginInvoke(new Action(() => ReportProgress(pct)))
                    );
                    return engine.BuildPreview(config);
                });

                RefreshStatsAndTabs();
                RefreshGridBinding();
                SetBusy(false, string.Format("预览完成：共分析 JAA {0} 条、LCQ {1} 条",
                    _previewResult.JaaTotal, _previewResult.LcqTotal));
            }
            catch (Exception ex)
            {
                SetBusy(false, "预览失败：" + ex.Message);
                MessageBox.Show("生成数据预览时发生错误：\r\n" + ex.Message, "预览错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                _isLoading = false;
                _btnRefresh.Enabled = true;
                _btnExportCsv.Enabled = (_previewResult != null && _previewResult.Items.Count > 0);
            }
        }

        private void RefreshStatsAndTabs()
        {
            if (_previewResult == null) return;
            var items = _previewResult.Items;

            int addCellCount = items.Count(x => x.Action == PreviewAction.Add);
            int fillCount = items.Count(x => x.Action == PreviewAction.Fill);
            int overwriteCount = items.Count(x => x.Action == PreviewAction.Overwrite);
            int skipCount = items.Count(x => x.Action == PreviewAction.Skip);
            int abnormalCount = items.Count(x => x.IsAbnormal);

            int bizAddTotal = _previewResult.Summaries.Sum(s => s.AddedCount);
            int bizUpdTotal = _previewResult.Summaries.Sum(s => s.UpdatedCount);

            _lblStatAdd.Text = string.Format("新增 {0} 项 ({1} 格)", bizAddTotal, addCellCount);
            _lblStatFill.Text = string.Format("补全 {0}", fillCount);
            _lblStatOverwrite.Text = string.Format("覆盖 {0} (更新项 {1})", overwriteCount, bizUpdTotal);
            _lblStatSkip.Text = string.Format("跳过 {0}", skipCount);
            _lblStatAbnormal.Text = string.Format("异常标红 {0}", abnormalCount);

            var tabTitles = new Dictionary<int, string>
            {
                { 1, "1. 放射性总碘" },
                { 2, "2. 一回路放化" },
                { 3, "3. 排污水跟踪" },
                { 4, "4. 一回路指标" }
            };
            for (int i = 0; i < 4; i++)
            {
                int key = i + 1;
                var sum = _previewResult.Summaries.FirstOrDefault(s => s.TargetKey == key);
                int writeCount = sum != null ? (sum.AddedCount + sum.UpdatedCount) : 0;
                _tabControl.TabPages[i].Text = string.Format("{0} ({1})", tabTitles[key], writeCount);
            }
        }

        private void RefreshGridBinding()
        {
            if (_previewResult == null) return;
            string actFilter = Convert.ToString(_cboAction.SelectedItem) ?? "全部动作";
            string unitFilter = Convert.ToString(_cboUnit.SelectedItem) ?? "全部";
            int monthIndex = _cboMonth.SelectedIndex; // 0=全部, 1..12=月份

            for (int key = 1; key <= 4; key++)
            {
                IEnumerable<PreviewItem> q = _previewResult.Items.Where(x => x.TargetKey == key);

                if (actFilter == "仅写入项") q = q.Where(x => x.Action != PreviewAction.Skip);
                else if (actFilter == "新增") q = q.Where(x => x.Action == PreviewAction.Add);
                else if (actFilter == "补全") q = q.Where(x => x.Action == PreviewAction.Fill);
                else if (actFilter == "覆盖") q = q.Where(x => x.Action == PreviewAction.Overwrite);
                else if (actFilter == "跳过") q = q.Where(x => x.Action == PreviewAction.Skip);
                else if (actFilter == "仅异常标红") q = q.Where(x => x.IsAbnormal);

                if (unitFilter == "1#") q = q.Where(x => x.Unit == 1);
                else if (unitFilter == "2#") q = q.Where(x => x.Unit == 2);

                if (monthIndex >= 1 && monthIndex <= 12) q = q.Where(x => x.Month == monthIndex);

                // 写入项与异常项排在前面，跳过项排在后面，便于一眼审阅
                var list = q
                    .OrderBy(x => x.IsAbnormal ? 0 : 1)
                    .ThenBy(x => x.Action == PreviewAction.Skip ? 1 : 0)
                    .ThenBy(x => x.SampleDate)
                    .ThenBy(x => x.Row)
                    .ThenBy(x => x.Column)
                    .ToList();

                _grids[key].DataSource = list;
            }
        }

        private void BtnExportCsv_Click(object sender, EventArgs e)
        {
            if (_previewResult == null || _previewResult.Items.Count == 0) return;
            using (var dlg = new SaveFileDialog
            {
                Title = "导出数据预览报告",
                Filter = "CSV 文件 (*.csv)|*.csv",
                FileName = "导入数据预览报告_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".csv"
            })
            {
                if (dlg.ShowDialog() != DialogResult.OK) return;
                var sb = new StringBuilder();
                sb.AppendLine("台账,工作表,行,列,位置,列名,动作,原值,新值,取样日期,机组,异常标红,说明");
                foreach (var it in _previewResult.Items)
                {
                    sb.AppendLine(string.Join(",", new[]
                    {
                        CsvEsc(it.Target),
                        CsvEsc(it.Sheet),
                        it.Row.ToString(),
                        it.Column.ToString(),
                        CsvEsc(it.CellAddress),
                        CsvEsc(it.ColumnName),
                        CsvEsc(it.ActionText),
                        CsvEsc(it.OldValue),
                        CsvEsc(it.NewValue),
                        CsvEsc(it.SampleDateText),
                        CsvEsc(it.UnitText),
                        it.IsAbnormal ? "是" : "否",
                        CsvEsc(it.Reason)
                    }));
                }
                // UTF-8 BOM，确保 Windows Excel 直接双击不乱码
                File.WriteAllText(dlg.FileName, sb.ToString(), new UTF8Encoding(true));
                SetBusy(false, "已导出预览报告: " + Path.GetFileName(dlg.FileName));
            }
        }

        private static string CsvEsc(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            if (s.Contains(",") || s.Contains("\"") || s.Contains("\r") || s.Contains("\n"))
            {
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            }
            return s;
        }

        private void SetBusy(bool busy, string msg)
        {
            if (BusyStateChanged != null) BusyStateChanged(busy, msg);
        }

        private void ReportProgress(int pct)
        {
            if (ProgressChanged != null) ProgressChanged(pct);
        }
    }
}
