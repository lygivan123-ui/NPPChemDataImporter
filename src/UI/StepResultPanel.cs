using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 步骤 4：执行导入、实时彩色日志、结果汇总卡片与导入前后逐格回读对比校验
    /// </summary>
    public class StepResultPanel : UserControl
    {
        private Panel _bannerPanel;
        private Label _lblBanner;

        private RichTextBox _rtbLog;
        private Button _btnCopyLog;
        private Button _btnSaveLog;

        private FlowLayoutPanel _cardsFlow;

        private Label _lblVerifySummary;
        private ComboBox _cboVerifyFilter;
        private DataGridView _dgvCompare;

        private List<PreviewItem> _compareItems = new List<PreviewItem>();
        private bool _isRunning;

        public event Action<bool, string> BusyStateChanged;
        public event Action<int> ProgressChanged;

        public StepResultPanel()
        {
            Dock = DockStyle.Fill;
            BackColor = Theme.BgPage;
            Font = Theme.FontBody;
            Padding = new Padding(20, 12, 20, 12);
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
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 38));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 50));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 50));

            // 1. 顶部非阻塞状态横幅
            _bannerPanel = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Theme.FillBlueBg,
                Padding = new Padding(12, 0, 12, 0),
                Margin = new Padding(0, 0, 0, 8)
            };
            _lblBanner = new Label
            {
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = Theme.FillBlue,
                Font = Theme.FontBodyBold,
                Text = "点击右下角“开始导入”执行正式写入，完成后将自动回读输出文件进行逐格校验。"
            };
            _bannerPanel.Controls.Add(_lblBanner);

            // 2. 上半部：左日志 + 右结果汇总卡片
            var topSplit = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = new Padding(0, 0, 0, 8)
            };
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 56));
            topSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 44));

            // 左侧日志卡片
            var logCard = Theme.CreateCardPanel();
            logCard.Dock = DockStyle.Fill;
            logCard.Margin = new Padding(0, 0, 6, 0);
            logCard.Padding = new Padding(10);

            var logLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            logLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            logLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var logHeader = new Panel { Dock = DockStyle.Fill };
            var lblLogTitle = new Label
            {
                Text = "实时运行日志",
                Font = Theme.FontCardTitle,
                ForeColor = Theme.TextPrimary,
                AutoSize = true,
                Location = new Point(0, 4)
            };
            var logBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                Width = 175,
                FlowDirection = FlowDirection.RightToLeft
            };
            _btnSaveLog = Theme.CreateDefaultButton("保存日志", 78, 25);
            _btnCopyLog = Theme.CreateDefaultButton("复制日志", 78, 25);
            _btnCopyLog.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(_rtbLog.Text))
                {
                    Clipboard.SetText(_rtbLog.Text);
                    SetBusy(false, "已复制全部运行日志到剪贴板");
                }
            };
            _btnSaveLog.Click += BtnSaveLog_Click;
            logBtns.Controls.Add(_btnSaveLog);
            logBtns.Controls.Add(_btnCopyLog);
            logHeader.Controls.Add(lblLogTitle);
            logHeader.Controls.Add(logBtns);

            _rtbLog = new RichTextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(252, 253, 255),
                Font = Theme.FontMono,
                WordWrap = false
            };

            logLayout.Controls.Add(logHeader, 0, 0);
            logLayout.Controls.Add(_rtbLog, 0, 1);
            logCard.Controls.Add(logLayout);

            // 右侧结果汇总卡片容器
            var cardsOuter = Theme.CreateCardPanel();
            cardsOuter.Dock = DockStyle.Fill;
            cardsOuter.Margin = new Padding(6, 0, 0, 0);
            cardsOuter.Padding = new Padding(10);

            var cardsLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            cardsLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            cardsLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var lblCardsTitle = new Label
            {
                Text = "目标台账输出汇总",
                Font = Theme.FontCardTitle,
                ForeColor = Theme.TextPrimary,
                AutoSize = true
            };

            _cardsFlow = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                BackColor = Color.White
            };
            _cardsFlow.SizeChanged += (s, e) => ResizeSummaryCards();

            cardsLayout.Controls.Add(lblCardsTitle, 0, 0);
            cardsLayout.Controls.Add(_cardsFlow, 0, 1);
            cardsOuter.Controls.Add(cardsLayout);

            topSplit.Controls.Add(logCard, 0, 0);
            topSplit.Controls.Add(cardsOuter, 1, 0);

            // 3. 下半部：导入前后对比与回读校验表
            var cmpCard = Theme.CreateCardPanel();
            cmpCard.Dock = DockStyle.Fill;
            cmpCard.Padding = new Padding(10);

            var cmpLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
            cmpLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32));
            cmpLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            var cmpHeader = new Panel { Dock = DockStyle.Fill };
            var lblCmpTitle = new Label
            {
                Text = "导入前后对比与写入校验",
                Font = Theme.FontCardTitle,
                ForeColor = Theme.TextPrimary,
                AutoSize = true,
                Location = new Point(0, 4)
            };
            _lblVerifySummary = new Label
            {
                Text = "等待导入完成...",
                AutoSize = true,
                Font = Theme.FontBodyBold,
                ForeColor = Theme.TextSecondary,
                Location = new Point(195, 5)
            };
            _cboVerifyFilter = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Width = 128,
                Dock = DockStyle.Right
            };
            _cboVerifyFilter.Items.AddRange(new object[] { "仅看写入项", "仅看不一致", "查看全部(含跳过)" });
            _cboVerifyFilter.SelectedIndex = 0;
            _cboVerifyFilter.SelectedIndexChanged += (s, e) => RefreshCompareGrid();

            cmpHeader.Controls.Add(_cboVerifyFilter);
            cmpHeader.Controls.Add(_lblVerifySummary);
            cmpHeader.Controls.Add(lblCmpTitle);

            _dgvCompare = new DataGridView { Dock = DockStyle.Fill };
            Theme.StyleDataGridView(_dgvCompare);
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "台账", DataPropertyName = "Target", Width = 155 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "工作表", DataPropertyName = "Sheet", Width = 125 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "位置", DataPropertyName = "CellAddress", Width = 62 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "列名/指标", DataPropertyName = "ColumnName", Width = 115 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "动作", DataPropertyName = "ActionText", Width = 58 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "原值", DataPropertyName = "OldValue", Width = 84 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "预期新值", DataPropertyName = "NewValue", Width = 92 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "实际写入值", DataPropertyName = "ActualValue", Width = 96 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "校验状态", DataPropertyName = "VerifyStatus", Width = 72 });
            _dgvCompare.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "说明", DataPropertyName = "Reason", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill });
            _dgvCompare.CellFormatting += DgvCompare_CellFormatting;

            cmpLayout.Controls.Add(cmpHeader, 0, 0);
            cmpLayout.Controls.Add(_dgvCompare, 0, 1);
            cmpCard.Controls.Add(cmpLayout);

            root.Controls.Add(_bannerPanel, 0, 0);
            root.Controls.Add(topSplit, 0, 1);
            root.Controls.Add(cmpCard, 0, 2);
            Controls.Add(root);
        }

        public async Task ExecuteImportAsync(ImportConfig config, PreviewResult cachedPreview)
        {
            if (_isRunning) return;
            _isRunning = true;
            _rtbLog.Clear();
            _cardsFlow.Controls.Clear();
            _compareItems = new List<PreviewItem>();
            _dgvCompare.DataSource = null;

            SetBanner(Theme.FillBlueBg, Theme.FillBlue, "正在执行正式导入，请勿关闭窗口...");
            _lblVerifySummary.Text = "正在导入...";
            _lblVerifySummary.ForeColor = Theme.Primary;
            SetBusy(true, "正在执行正式导入...");
            ReportProgress(2);

            try
            {
                List<TargetImportSummary> summaries = null;
                List<PreviewItem> executedItems = null;

                await Task.Run(() =>
                {
                    var engine = new ImportEngine(
                        msg => BeginInvoke(new Action(() => AppendColoredLog(msg))),
                        pct => BeginInvoke(new Action(() => ReportProgress((int)(pct * 0.85))))
                    );
                    summaries = engine.ExecuteWithCapture(config, out executedItems);
                });

                RenderSummaryCards(summaries);

                // 优先复用步骤 3 预览项；若未在步骤 3 预览过，则直接使用本次 ExecuteWithCapture 捕获项
                List<PreviewItem> itemsToVerify = (cachedPreview != null && cachedPreview.Items != null && cachedPreview.Items.Count > 0)
                    ? cachedPreview.Items
                    : executedItems;

                // 若步骤 3 预览项与本次实际执行项写入数不一致（例如修改配置后直接点导入），以本次执行项为准
                if (itemsToVerify != executedItems && executedItems != null)
                {
                    int c1 = itemsToVerify.Count(x => x.Action != PreviewAction.Skip);
                    int c2 = executedItems.Count(x => x.Action != PreviewAction.Skip);
                    if (c1 != c2) itemsToVerify = executedItems;
                }

                AppendColoredLog("--------------------------------------------------");
                AppendColoredLog("正在重新只读打开输出文件，逐格校验实际写入值...");
                SetBusy(true, "正在执行写入后逐格回读校验...");
                ReportProgress(90);

                var verify = await Task.Run(() =>
                {
                    var engine = new ImportEngine(null, null);
                    return engine.VerifyWrittenResults(summaries, itemsToVerify);
                });

                _compareItems = itemsToVerify ?? new List<PreviewItem>();
                RefreshCompareGrid();
                ReportProgress(100);

                bool allSuccess = summaries != null && summaries.All(s => s.Success);
                string verifyText = string.Format("校验通过 {0} / 不一致 {1}", verify.PassedCount, verify.MismatchCount);
                _lblVerifySummary.Text = verifyText;
                _lblVerifySummary.ForeColor = verify.MismatchCount == 0 ? Theme.Success : Theme.Error;

                AppendColoredLog(string.Format("[成功] 写入回读校验完成：{0}（共核验 {1} 个写入单元格）。",
                    verifyText, verify.TotalChecked));

                if (allSuccess && verify.MismatchCount == 0)
                {
                    SetBanner(Theme.SuccessBg, Theme.Success,
                        string.Format("导入与校验全部完成！{0}，可在右侧直接打开输出文件或所在目录。", verifyText));
                    SetBusy(false, "导入与校验全部通过");
                }
                else
                {
                    SetBanner(Theme.WarningBg, Color.FromArgb(180, 100, 0),
                        string.Format("导入执行完毕，但存在异常或校验差异（{0}），请核查日志与下方标红行。", verifyText));
                    SetBusy(false, "导入完成（存在需核查项）");
                }
            }
            catch (Exception ex)
            {
                AppendColoredLog("[错误] 导入执行失败: " + ex.Message);
                SetBanner(Theme.ErrorBg, Theme.Error, "导入过程中发生错误：" + ex.Message);
                SetBusy(false, "导入失败");
            }
            finally
            {
                _isRunning = false;
            }
        }

        private void SetBanner(Color bg, Color fg, string text)
        {
            _bannerPanel.BackColor = bg;
            _lblBanner.ForeColor = fg;
            _lblBanner.Text = text;
        }

        private void AppendColoredLog(string msg)
        {
            string line = string.Format("[{0:HH:mm:ss}] {1}{2}", DateTime.Now, msg, Environment.NewLine);
            Color color = Theme.TextPrimary;
            if (msg.Contains("[错误]") || msg.Contains("[致命错误]")) color = Theme.Error;
            else if (msg.Contains("[警告]")) color = Theme.Warning;
            else if (msg.Contains("[成功]") || msg.Contains("执行完毕")) color = Theme.Success;

            _rtbLog.SelectionStart = _rtbLog.TextLength;
            _rtbLog.SelectionLength = 0;
            _rtbLog.SelectionColor = color;
            _rtbLog.AppendText(line);
            _rtbLog.SelectionColor = Theme.TextPrimary;
            _rtbLog.ScrollToCaret();
        }

        private void RenderSummaryCards(List<TargetImportSummary> summaries)
        {
            _cardsFlow.Controls.Clear();
            if (summaries == null) return;

            int cardWidth = Math.Max(320, _cardsFlow.ClientSize.Width - 24);
            foreach (var s in summaries)
            {
                var card = new BorderedPanel
                {
                    Width = cardWidth,
                    Height = 82,
                    BackColor = s.Success ? Color.White : Theme.ErrorBg,
                    BorderColor = s.Success ? Theme.Border : Theme.Error,
                    Margin = new Padding(0, 0, 0, 8),
                    Padding = new Padding(10, 8, 10, 8)
                };

                var lblName = new Label
                {
                    Text = s.TargetName,
                    Font = Theme.FontBodyBold,
                    ForeColor = Theme.TextPrimary,
                    Location = new Point(10, 8),
                    AutoSize = true
                };

                var lblBadge = new Label
                {
                    Text = s.Success ? "成功" : "失败",
                    Font = Theme.FontSmall,
                    ForeColor = s.Success ? Theme.Success : Theme.Error,
                    BackColor = s.Success ? Theme.SuccessBg : Theme.ErrorBg,
                    Padding = new Padding(6, 2, 6, 2),
                    AutoSize = true,
                    Anchor = AnchorStyles.Top | AnchorStyles.Right,
                    Location = new Point(cardWidth - 58, 7)
                };

                var lblStats = new Label
                {
                    Text = s.Message ?? "",
                    Font = Theme.FontSmall,
                    ForeColor = Theme.TextSecondary,
                    Location = new Point(10, 31),
                    AutoSize = true
                };

                var lblPath = new Label
                {
                    Text = string.IsNullOrEmpty(s.OutputPath) ? "-" : Path.GetFileName(s.OutputPath),
                    Font = Theme.FontSmall,
                    ForeColor = Theme.TextSecondary,
                    Location = new Point(10, 54),
                    Width = Math.Max(140, cardWidth - 190),
                    AutoEllipsis = true
                };

                string outPath = s.OutputPath;
                var btnOpenFile = Theme.CreateDefaultButton("打开文件", 74, 24);
                btnOpenFile.Location = new Point(cardWidth - 164, 49);
                btnOpenFile.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
                btnOpenFile.Enabled = !string.IsNullOrEmpty(outPath) && File.Exists(outPath);
                btnOpenFile.Click += (sender, args) =>
                {
                    if (File.Exists(outPath)) Process.Start(outPath);
                };

                var btnOpenDir = Theme.CreateDefaultButton("打开目录", 74, 24);
                btnOpenDir.Location = new Point(cardWidth - 84, 49);
                btnOpenDir.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
                btnOpenDir.Enabled = !string.IsNullOrEmpty(outPath) && Directory.Exists(Path.GetDirectoryName(outPath));
                btnOpenDir.Click += (sender, args) =>
                {
                    string dir = Path.GetDirectoryName(outPath);
                    if (Directory.Exists(dir)) Process.Start("explorer.exe", dir);
                };

                card.Controls.Add(lblName);
                card.Controls.Add(lblBadge);
                card.Controls.Add(lblStats);
                card.Controls.Add(lblPath);
                card.Controls.Add(btnOpenFile);
                card.Controls.Add(btnOpenDir);
                _cardsFlow.Controls.Add(card);
            }
        }

        private void ResizeSummaryCards()
        {
            int cardWidth = Math.Max(320, _cardsFlow.ClientSize.Width - 24);
            foreach (Control c in _cardsFlow.Controls)
            {
                c.Width = cardWidth;
            }
        }

        private void RefreshCompareGrid()
        {
            string filter = Convert.ToString(_cboVerifyFilter.SelectedItem) ?? "仅看写入项";
            IEnumerable<PreviewItem> q = _compareItems;

            if (filter == "仅看写入项") q = q.Where(x => x.Action != PreviewAction.Skip);
            else if (filter == "仅看不一致") q = q.Where(x => x.VerifyStatus == "不一致");

            _dgvCompare.DataSource = q
                .OrderBy(x => x.VerifyStatus == "不一致" ? 0 : 1)
                .ThenBy(x => x.TargetKey)
                .ThenBy(x => x.SampleDate)
                .ThenBy(x => x.Row)
                .ThenBy(x => x.Column)
                .ToList();
        }

        private void DgvCompare_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _dgvCompare.Rows.Count) return;
            var item = _dgvCompare.Rows[e.RowIndex].DataBoundItem as PreviewItem;
            if (item == null) return;

            if (item.VerifyStatus == "不一致")
            {
                e.CellStyle.BackColor = Theme.ErrorBg;
                e.CellStyle.ForeColor = Theme.Error;
                e.CellStyle.Font = Theme.FontBodyBold;
                return;
            }

            string prop = _dgvCompare.Columns[e.ColumnIndex].DataPropertyName;
            if (prop == "VerifyStatus" && item.VerifyStatus == "通过")
            {
                e.CellStyle.ForeColor = Theme.Success;
                e.CellStyle.BackColor = Theme.SuccessBg;
                e.CellStyle.Font = Theme.FontBodyBold;
            }
            else if (prop == "ActionText")
            {
                e.CellStyle.Font = Theme.FontBodyBold;
                if (item.Action == PreviewAction.Add) e.CellStyle.ForeColor = Theme.Success;
                else if (item.Action == PreviewAction.Fill) e.CellStyle.ForeColor = Theme.FillBlue;
                else if (item.Action == PreviewAction.Overwrite) e.CellStyle.ForeColor = Theme.Warning;
                else e.CellStyle.ForeColor = Theme.SkipGray;
            }
        }

        private void BtnSaveLog_Click(object sender, EventArgs e)
        {
            using (var dlg = new SaveFileDialog
            {
                Title = "保存运行日志",
                Filter = "文本日志 (*.log;*.txt)|*.log;*.txt",
                FileName = "导入日志_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".log"
            })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    File.WriteAllText(dlg.FileName, _rtbLog.Text, Encoding.UTF8);
                    SetBusy(false, "日志已保存: " + Path.GetFileName(dlg.FileName));
                }
            }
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
