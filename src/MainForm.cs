using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NPPChemDataImporter
{
    public class MainForm : Form
    {
        private ListBox _lstSources;
        private Button _btnAddSources;
        private Button _btnRemoveSource;
        private Button _btnClearSources;

        private CheckBox _chkT1, _chkT2, _chkT3, _chkT4;
        private TextBox _txtT1, _txtT2, _txtT3, _txtT4;
        private Button _btnScanFolder;

        private RadioButton _rbOutputDir;
        private RadioButton _rbOverwrite;
        private TextBox _txtOutputDir;
        private Button _btnBrowseOutputDir;
        private CheckBox _chkPreferFullPower;
        private CheckBox _chkUpdateCharts;
        private CheckBox _chkOverwriteRightValues;

        private Button _btnStart;
        private Button _btnOpenOutput;
        private ProgressBar _progressBar;
        private TextBox _txtLog;

        private readonly string _configFilePath;

        public MainForm()
        {
            _configFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "importer_config.txt");
            InitializeUI();
            LoadSavedPaths();
        }

        private void InitializeUI()
        {
            Text = "核电化学/放化数据自动导入工具 v1.0.1";
            Size = new Size(880, 740);
            MinimumSize = new Size(820, 680);
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
            BackColor = Color.FromArgb(246, 248, 252);

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12),
                ColumnCount = 1,
                RowCount = 5
            };
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 145)); // 源文件区
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 185)); // 目标台账区
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 105)); // 选项区
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));  // 操作区
            mainLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));  // 日志区

            // 1. 源文件区
            var grpSrc = new GroupBox
            {
                Text = "一、选择“默认导出结果”源文件（支持一次多选 JAA / LCQ 导出表，支持直接拖入文件）",
                Dock = DockStyle.Fill,
                Padding = new Padding(8)
            };
            var srcPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            srcPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            srcPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 125));

            _lstSources = new ListBox
            {
                Dock = DockStyle.Fill,
                AllowDrop = true,
                HorizontalScrollbar = true,
                SelectionMode = SelectionMode.MultiExtended
            };
            _lstSources.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
            };
            _lstSources.DragDrop += (s, e) =>
            {
                var files = (string[])e.Data.GetData(DataFormats.FileDrop);
                AddSourceFiles(files);
            };

            var srcBtnFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false
            };
            _btnAddSources = new Button { Text = "添加导出文件...", Width = 115, Height = 30 };
            _btnRemoveSource = new Button { Text = "移除选中", Width = 115, Height = 28 };
            _btnClearSources = new Button { Text = "清空列表", Width = 115, Height = 28 };
            _btnAddSources.Click += BtnAddSources_Click;
            _btnRemoveSource.Click += (s, e) =>
            {
                var selected = _lstSources.SelectedItems.Cast<object>().ToList();
                foreach (var item in selected) _lstSources.Items.Remove(item);
            };
            _btnClearSources.Click += (s, e) => _lstSources.Items.Clear();

            srcBtnFlow.Controls.Add(_btnAddSources);
            srcBtnFlow.Controls.Add(_btnRemoveSource);
            srcBtnFlow.Controls.Add(_btnClearSources);

            srcPanel.Controls.Add(_lstSources, 0, 0);
            srcPanel.Controls.Add(srcBtnFlow, 1, 0);
            grpSrc.Controls.Add(srcPanel);
            mainLayout.Controls.Add(grpSrc, 0, 0);

            // 2. 目标台账区
            var grpTargets = new GroupBox
            {
                Text = "二、设置四个目标台账附件路径（可点击右侧“自动扫描目录”一键匹配）",
                Dock = DockStyle.Fill,
                Padding = new Padding(8)
            };
            var tgtLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 5 };
            tgtLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 215));
            tgtLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            tgtLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 95));

            AddTargetRow(tgtLayout, 0, "1. 放射性总碘趋势跟踪图", out _chkT1, out _txtT1, "Excel文件|*.xlsx;*.xls");
            AddTargetRow(tgtLayout, 1, "2. 一回路放化趋势跟踪 (.xls)", out _chkT2, out _txtT2, "Excel文件|*.xls;*.xlsx");
            AddTargetRow(tgtLayout, 2, "3. 排污水阳电导率和氯离子", out _chkT3, out _txtT3, "Excel文件|*.xlsx;*.xls");
            AddTargetRow(tgtLayout, 3, "4. 一回路控制及重要指标", out _chkT4, out _txtT4, "Excel文件|*.xlsx;*.xls");

            _btnScanFolder = new Button { Text = "一键扫描目录匹配 4 个台账...", Width = 220, Height = 27 };
            _btnScanFolder.Click += BtnScanFolder_Click;
            tgtLayout.Controls.Add(_btnScanFolder, 1, 4);

            grpTargets.Controls.Add(tgtLayout);
            mainLayout.Controls.Add(grpTargets, 0, 1);

            // 3. 输出与导入选项区
            var grpOpt = new GroupBox
            {
                Text = "三、输出模式与导入策略",
                Dock = DockStyle.Fill,
                Padding = new Padding(8)
            };
            var optLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3 };
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 265));
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            optLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 95));

            _rbOutputDir = new RadioButton { Text = "输出到指定目录（不修改原文件，推荐）", Checked = true, AutoSize = true };
            _txtOutputDir = new TextBox { Dock = DockStyle.Fill, Text = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "核电台账导入结果") };
            _btnBrowseOutputDir = new Button { Text = "浏览...", Dock = DockStyle.Fill };
            _btnBrowseOutputDir.Click += (s, e) =>
            {
                using (var dlg = new FolderBrowserDialog { Description = "选择导出结果保存目录" })
                {
                    if (dlg.ShowDialog() == DialogResult.OK) _txtOutputDir.Text = dlg.SelectedPath;
                }
            };

            _rbOverwrite = new RadioButton { Text = "直接更新原文件（更新前自动创建 .bak 备份）", AutoSize = true };
            _rbOverwrite.CheckedChanged += (s, e) =>
            {
                _txtOutputDir.Enabled = _rbOutputDir.Checked;
                _btnBrowseOutputDir.Enabled = _rbOutputDir.Checked;
            };

            _chkPreferFullPower = new CheckBox { Text = "总碘图同日多条数据时优先取满功率(100%)", Checked = true, AutoSize = true };
            _chkUpdateCharts = new CheckBox { Text = "自动扩展趋势图 Series 数据区域", Checked = true, AutoSize = true };
            _chkOverwriteRightValues = new CheckBox { Text = "覆盖更新已有的 H2(在线表)/NH3 数值", Checked = false, AutoSize = true };

            optLayout.Controls.Add(_rbOutputDir, 0, 0);
            optLayout.Controls.Add(_txtOutputDir, 1, 0);
            optLayout.Controls.Add(_btnBrowseOutputDir, 2, 0);
            optLayout.Controls.Add(_rbOverwrite, 0, 1);
            optLayout.Controls.Add(_chkPreferFullPower, 1, 1);
            optLayout.Controls.Add(_chkUpdateCharts, 0, 2);
            optLayout.Controls.Add(_chkOverwriteRightValues, 1, 2);

            grpOpt.Controls.Add(optLayout);
            mainLayout.Controls.Add(grpOpt, 0, 2);

            // 4. 操作区
            var actPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
            actPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 175));
            actPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            actPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));

            _btnStart = new Button
            {
                Text = "开始自动导入并验证",
                Dock = DockStyle.Fill,
                BackColor = Color.FromArgb(24, 119, 242),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold)
            };
            _btnStart.Click += BtnStart_Click;

            _progressBar = new ProgressBar { Dock = DockStyle.Fill, Margin = new Padding(10, 8, 10, 8) };

            _btnOpenOutput = new Button { Text = "打开输出目录", Dock = DockStyle.Fill };
            _btnOpenOutput.Click += (s, e) =>
            {
                string dir = _rbOverwrite.Checked
                    ? (File.Exists(_txtT1.Text) ? Path.GetDirectoryName(_txtT1.Text) : Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory))
                    : _txtOutputDir.Text;
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir))
                {
                    Process.Start("explorer.exe", dir);
                }
                else
                {
                    MessageBox.Show("输出目录尚未创建。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            };

            actPanel.Controls.Add(_btnStart, 0, 0);
            actPanel.Controls.Add(_progressBar, 1, 0);
            actPanel.Controls.Add(_btnOpenOutput, 2, 0);
            mainLayout.Controls.Add(actPanel, 0, 3);

            // 5. 日志区
            var grpLog = new GroupBox { Text = "运行日志与导入汇总", Dock = DockStyle.Fill, Padding = new Padding(6) };
            _txtLog = new TextBox
            {
                Dock = DockStyle.Fill,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Font = new Font("Consolas", 9F),
                BackColor = Color.White
            };
            grpLog.Controls.Add(_txtLog);
            mainLayout.Controls.Add(grpLog, 0, 4);

            Controls.Add(mainLayout);
        }

        private void AddTargetRow(TableLayoutPanel panel, int row, string label, out CheckBox chk, out TextBox txt, string filter)
        {
            chk = new CheckBox { Text = label, Checked = true, AutoSize = true, Anchor = AnchorStyles.Left };
            txt = new TextBox { Dock = DockStyle.Fill, Anchor = AnchorStyles.Left | AnchorStyles.Right };
            var localTxt = txt;
            var btn = new Button { Text = "浏览...", Dock = DockStyle.Fill };
            btn.Click += (s, e) =>
            {
                using (var dlg = new OpenFileDialog { Filter = filter, Title = "选择 " + label })
                {
                    if (dlg.ShowDialog() == DialogResult.OK) localTxt.Text = dlg.FileName;
                }
            };
            panel.Controls.Add(chk, 0, row);
            panel.Controls.Add(txt, 1, row);
            panel.Controls.Add(btn, 2, row);
        }

        private void BtnAddSources_Click(object sender, EventArgs e)
        {
            using (var dlg = new OpenFileDialog
            {
                Title = "选择默认导出结果文件（可按住 Ctrl 多选）",
                Filter = "Excel 文件|*.xlsx;*.xls|所有文件|*.*",
                Multiselect = true
            })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    AddSourceFiles(dlg.FileNames);
                }
            }
        }

        private void AddSourceFiles(IEnumerable<string> files)
        {
            foreach (var f in files)
            {
                if (File.Exists(f) && (f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".xls", StringComparison.OrdinalIgnoreCase)))
                {
                    if (!_lstSources.Items.Contains(f)) _lstSources.Items.Add(f);
                }
            }
        }

        private void BtnScanFolder_Click(object sender, EventArgs e)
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
                    if (name.Contains("总碘")) { _txtT1.Text = f; matched++; }
                    else if (name.Contains("放化趋势")) { _txtT2.Text = f; matched++; }
                    else if (name.Contains("排污水")) { _txtT3.Text = f; matched++; }
                    else if (name.Contains("控制指标") || name.Contains("重要指标")) { _txtT4.Text = f; matched++; }
                }
                AppendLog(string.Format("自动扫描目录完成：共匹配到 {0} 个目标台账文件。", matched));
            }
        }

        private async void BtnStart_Click(object sender, EventArgs e)
        {
            if (_lstSources.Items.Count == 0)
            {
                MessageBox.Show("请先添加至少一个“默认导出结果”源文件。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var config = new ImportConfig
            {
                SourceFiles = _lstSources.Items.Cast<string>().ToList(),
                TargetTotalIodinePath = _txtT1.Text.Trim(),
                TargetRadiochemPath = _txtT2.Text.Trim(),
                TargetBlowdownPath = _txtT3.Text.Trim(),
                TargetPrimaryChemPath = _txtT4.Text.Trim(),
                EnableTotalIodine = _chkT1.Checked,
                EnableRadiochem = _chkT2.Checked,
                EnableBlowdown = _chkT3.Checked,
                EnablePrimaryChem = _chkT4.Checked,
                OverwriteOriginal = _rbOverwrite.Checked,
                OutputDirectory = _txtOutputDir.Text.Trim(),
                PreferFullPowerForTotalIodine = _chkPreferFullPower.Checked,
                UpdateChartRanges = _chkUpdateCharts.Checked,
                OverwriteExistingPrimaryRightValues = _chkOverwriteRightValues.Checked
            };

            SavePaths();
            _txtLog.Clear();
            _progressBar.Value = 0;
            SetControlsEnabled(false);

            try
            {
                var engine = new ImportEngine(
                    msg => BeginInvoke(new Action(() => AppendLog(msg))),
                    pct => BeginInvoke(new Action(() => _progressBar.Value = Math.Max(0, Math.Min(100, pct))))
                );

                var summaries = await Task.Run(() => engine.Execute(config));

                AppendLog("==================================================");
                AppendLog("导入结果汇总：");
                var sb = new StringBuilder();
                foreach (var s in summaries)
                {
                    string line = string.Format("  [{0}] {1} -> {2}",
                        s.Success ? "成功" : "失败", s.TargetName, s.Message);
                    AppendLog(line);
                    sb.AppendLine(line);
                }
                MessageBox.Show("导入完成！\r\n\r\n" + sb.ToString(), "执行完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                AppendLog("[致命错误] " + ex.Message);
                MessageBox.Show("导入过程中发生错误：\r\n" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetControlsEnabled(true);
            }
        }

        private void SetControlsEnabled(bool enabled)
        {
            _btnStart.Enabled = enabled;
            _btnAddSources.Enabled = enabled;
            _btnRemoveSource.Enabled = enabled;
            _btnClearSources.Enabled = enabled;
            _btnScanFolder.Enabled = enabled;
        }

        private void AppendLog(string msg)
        {
            _txtLog.AppendText(string.Format("[{0:HH:mm:ss}] {1}{2}", DateTime.Now, msg, Environment.NewLine));
        }

        private void SavePaths()
        {
            try
            {
                var lines = new[]
                {
                    "T1=" + _txtT1.Text.Trim(),
                    "T2=" + _txtT2.Text.Trim(),
                    "T3=" + _txtT3.Text.Trim(),
                    "T4=" + _txtT4.Text.Trim(),
                    "OUT=" + _txtOutputDir.Text.Trim()
                };
                File.WriteAllLines(_configFilePath, lines, Encoding.UTF8);
            }
            catch { }
        }

        private void LoadSavedPaths()
        {
            try
            {
                if (!File.Exists(_configFilePath)) return;
                foreach (var line in File.ReadAllLines(_configFilePath, Encoding.UTF8))
                {
                    int idx = line.IndexOf('=');
                    if (idx <= 0) continue;
                    string k = line.Substring(0, idx);
                    string v = line.Substring(idx + 1);
                    if (k == "T1") _txtT1.Text = v;
                    else if (k == "T2") _txtT2.Text = v;
                    else if (k == "T3") _txtT3.Text = v;
                    else if (k == "T4") _txtT4.Text = v;
                    else if (k == "OUT" && !string.IsNullOrWhiteSpace(v)) _txtOutputDir.Text = v;
                }
            }
            catch { }
        }
    }
}
