using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// v2.0 向导式分栏主窗口外壳（左侧导航栏 + 顶部标题栏 + 四步面板 + 底部操作栏）
    /// </summary>
    public class MainShellForm : Form
    {
        private readonly string[] _stepTitles = new[]
        {
            "选择源文件",
            "配置目标台账",
            "数据预览与校验",
            "执行导入与结果对比"
        };

        private readonly string[] _stepDescriptions = new[]
        {
            "添加或拖入一份或多份“默认导出结果” Excel，系统自动识别 JAA / LCQ 系统与日期范围。",
            "设置需要更新的目标台账路径、输出模式及导入策略，配置将自动记忆。",
            "以只读方式预演导入结果并标红异常数值，确认无误后再执行正式写入。",
            "后台执行正式导入并输出彩色日志，完成后自动回读输出文件进行逐格校验。"
        };

        private Panel _navPanel;
        private readonly List<NavStepButton> _navButtons = new List<NavStepButton>();

        private Label _lblHeaderTitle;
        private Label _lblHeaderDesc;
        private Panel _contentHost;

        private Label _lblStatus;
        private ProgressBar _progressBar;
        private Button _btnPrev;
        private Button _btnNext;

        private StepSourcePanel _step1;
        private StepTargetPanel _step2;
        private StepPreviewPanel _step3;
        private StepResultPanel _step4;
        private UserControl[] _stepPanels;

        private int _currentStep = 0;
        private bool _isBusy = false;
        private bool _step2MetaLoaded = false;
        private bool _previewDirty = true;

        public MainShellForm()
        {
            InitializeShellUI();
            LoadInitialSettings();
            SwitchToStep(0, false);
        }

        private void InitializeShellUI()
        {
            Text = "核电化学/放化数据自动导入工具 v2.0";
            Size = new Size(1200, 800);
            MinimumSize = new Size(1000, 680);
            StartPosition = FormStartPosition.CenterScreen;
            Font = Theme.FontBody;
            BackColor = Theme.BgPage;
            Theme.EnableDoubleBuffer(this);

            // 1. 左侧深色导航栏（宽 200px）
            _navPanel = new Panel
            {
                Dock = DockStyle.Left,
                Width = 200,
                BackColor = Theme.NavBg
            };
            Theme.EnableDoubleBuffer(_navPanel);

            var brandPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 76,
                BackColor = Color.FromArgb(0, 33, 64),
                Padding = new Padding(16, 14, 12, 10)
            };
            var lblBrand = new Label
            {
                Text = "核电化学/放化\r\n自动导入工具",
                ForeColor = Color.White,
                Font = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(16, 14)
            };
            brandPanel.Controls.Add(lblBrand);

            var navItemsHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(0, 14, 0, 0)
            };
            for (int i = _stepTitles.Length - 1; i >= 0; i--)
            {
                int idx = i;
                var navBtn = new NavStepButton(idx + 1, _stepTitles[idx])
                {
                    Dock = DockStyle.Top,
                    Height = 52
                };
                navBtn.Click += (s, e) => OnNavButtonClicked(idx);
                navItemsHost.Controls.Add(navBtn);
                _navButtons.Insert(0, navBtn);
            }

            var lblVersion = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 36,
                Text = "v2.0  |  一期 1/2# 专用",
                ForeColor = Color.FromArgb(148, 163, 184),
                Font = Theme.FontSmall,
                TextAlign = ContentAlignment.MiddleCenter
            };

            _navPanel.Controls.Add(navItemsHost);
            _navPanel.Controls.Add(brandPanel);
            _navPanel.Controls.Add(lblVersion);

            // 2. 右侧主容器
            var rightMain = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BgPage };

            // 2.1 顶部标题栏
            var headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = Color.White,
                Padding = new Padding(22, 10, 22, 8)
            };
            headerPanel.Paint += (s, e) =>
            {
                using (var pen = new Pen(Theme.Border, 1))
                {
                    e.Graphics.DrawLine(pen, 0, headerPanel.Height - 1, headerPanel.Width, headerPanel.Height - 1);
                }
            };
            _lblHeaderTitle = new Label
            {
                Location = new Point(22, 11),
                AutoSize = true,
                Font = Theme.FontPageTitle,
                ForeColor = Theme.TextPrimary
            };
            _lblHeaderDesc = new Label
            {
                Location = new Point(23, 41),
                AutoSize = true,
                Font = Theme.FontBody,
                ForeColor = Theme.TextSecondary
            };
            headerPanel.Controls.Add(_lblHeaderTitle);
            headerPanel.Controls.Add(_lblHeaderDesc);

            // 2.2 底部操作栏
            var footerPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 58,
                BackColor = Color.White,
                Padding = new Padding(20, 12, 20, 12)
            };
            footerPanel.Paint += (s, e) =>
            {
                using (var pen = new Pen(Theme.Border, 1))
                {
                    e.Graphics.DrawLine(pen, 0, 0, footerPanel.Width, 0);
                }
            };

            var footerLeft = new FlowLayoutPanel
            {
                Dock = DockStyle.Left,
                Width = 600,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
                Padding = new Padding(0, 4, 0, 0)
            };
            _progressBar = new ProgressBar
            {
                Width = 180,
                Height = 16,
                Margin = new Padding(0, 4, 12, 0),
                Style = ProgressBarStyle.Continuous
            };
            _lblStatus = new Label
            {
                AutoSize = true,
                ForeColor = Theme.TextSecondary,
                Font = Theme.FontBody,
                Margin = new Padding(0, 4, 0, 0),
                Text = "就绪"
            };
            footerLeft.Controls.Add(_progressBar);
            footerLeft.Controls.Add(_lblStatus);

            var footerRight = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                Width = 260,
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false
            };
            _btnNext = Theme.CreatePrimaryButton("下一步", 116, 34);
            _btnPrev = Theme.CreateDefaultButton("上一步", 96, 34);
            _btnPrev.Margin = new Padding(0, 0, 10, 0);

            _btnPrev.Click += (s, e) =>
            {
                if (_currentStep > 0) SwitchToStep(_currentStep - 1, false);
            };
            _btnNext.Click += BtnNext_Click;

            footerRight.Controls.Add(_btnNext);
            footerRight.Controls.Add(_btnPrev);

            footerPanel.Controls.Add(footerLeft);
            footerPanel.Controls.Add(footerRight);

            // 2.3 中间四步面板容器
            _contentHost = new Panel { Dock = DockStyle.Fill, BackColor = Theme.BgPage };

            _step1 = new StepSourcePanel();
            _step2 = new StepTargetPanel();
            _step3 = new StepPreviewPanel();
            _step4 = new StepResultPanel();
            _stepPanels = new UserControl[] { _step1, _step2, _step3, _step4 };

            foreach (var p in _stepPanels)
            {
                p.Visible = false;
                _contentHost.Controls.Add(p);
            }

            // 绑定子面板事件
            _step1.SourcesChanged += (s, e) => { _previewDirty = true; UpdateNavigationState(); };
            _step1.BusyStateChanged += OnChildBusyChanged;

            _step2.ConfigChanged += (s, e) => { _previewDirty = true; UpdateNavigationState(); };
            _step2.BusyStateChanged += OnChildBusyChanged;

            _step3.BusyStateChanged += OnChildBusyChanged;
            _step3.ProgressChanged += pct => SetProgress(pct);
            _step3.BindRefreshHandler(async (s, e) =>
            {
                SaveCurrentSettings();
                _previewDirty = false;
                await _step3.LoadPreviewAsync(BuildCurrentConfig());
                UpdateNavigationState();
            });

            _step4.BusyStateChanged += OnChildBusyChanged;
            _step4.ProgressChanged += pct => SetProgress(pct);

            rightMain.Controls.Add(_contentHost);
            rightMain.Controls.Add(headerPanel);
            rightMain.Controls.Add(footerPanel);

            Controls.Add(rightMain);
            Controls.Add(_navPanel);

            FormClosing += (s, e) => SaveCurrentSettings();
        }

        private void LoadInitialSettings()
        {
            var settings = AppSettings.Load();
            _step2.ApplySettings(settings);
        }

        private void SaveCurrentSettings()
        {
            try
            {
                var settings = _step2.ExtractSettings();
                settings.Save();
            }
            catch { }
        }

        private ImportConfig BuildCurrentConfig()
        {
            var cfg = new ImportConfig
            {
                SourceFiles = _step1.GetSourceFiles()
            };
            _step2.PopulateConfig(cfg);
            return cfg;
        }

        private void OnNavButtonClicked(int targetStep)
        {
            if (_isBusy) return;
            if (targetStep == _currentStep) return;

            if (targetStep >= 1 && !_step1.HasValidSources)
            {
                SetStatus("请先在步骤 1 添加至少一个默认导出结果源文件。", Theme.Warning);
                return;
            }
            if (targetStep >= 2 && !_step2.HasAnyValidEnabledTarget())
            {
                SetStatus("请先在步骤 2 配置并启用至少一个有效的目标台账文件。", Theme.Warning);
                return;
            }

            SwitchToStep(targetStep, true);
        }

        private async void BtnNext_Click(object sender, EventArgs e)
        {
            if (_isBusy) return;

            if (_currentStep == 0)
            {
                if (!_step1.HasValidSources) return;
                SwitchToStep(1, true);
            }
            else if (_currentStep == 1)
            {
                if (!_step2.HasAnyValidEnabledTarget())
                {
                    SetStatus("请至少启用并选择一个存在的目标台账文件。", Theme.Warning);
                    return;
                }
                SaveCurrentSettings();
                SwitchToStep(2, true);
            }
            else if (_currentStep == 2)
            {
                SwitchToStep(3, false);
                SaveCurrentSettings();
                await _step4.ExecuteImportAsync(BuildCurrentConfig(), _step3.LastPreviewResult);
                UpdateNavigationState();
            }
            else if (_currentStep == 3)
            {
                SaveCurrentSettings();
                await _step4.ExecuteImportAsync(BuildCurrentConfig(), _step3.LastPreviewResult);
                UpdateNavigationState();
            }
        }

        private async void SwitchToStep(int stepIndex, bool triggerAutoLoad)
        {
            _currentStep = stepIndex;
            _lblHeaderTitle.Text = string.Format("步骤 {0}：{1}", stepIndex + 1, _stepTitles[stepIndex]);
            _lblHeaderDesc.Text = _stepDescriptions[stepIndex];

            for (int i = 0; i < _stepPanels.Length; i++)
            {
                _stepPanels[i].Visible = (i == stepIndex);
            }

            UpdateNavigationState();

            if (stepIndex == 1 && !_step2MetaLoaded)
            {
                _step2MetaLoaded = true;
                _step2.RefreshTargetMetaAsync();
            }
            else if (stepIndex == 2 && triggerAutoLoad && _previewDirty)
            {
                SaveCurrentSettings();
                _previewDirty = false;
                await _step3.LoadPreviewAsync(BuildCurrentConfig());
                UpdateNavigationState();
            }
        }

        private void UpdateNavigationState()
        {
            bool step1Done = _step1.HasValidSources;
            bool step2Done = _step2.HasAnyValidEnabledTarget();
            bool step3Done = (_step3.LastPreviewResult != null && !_previewDirty);

            bool[] doneFlags = new[] { step1Done, step2Done, step3Done, false };
            for (int i = 0; i < _navButtons.Count; i++)
            {
                _navButtons[i].IsActive = (i == _currentStep);
                _navButtons[i].IsCompleted = doneFlags[i] && (i != _currentStep);
                _navButtons[i].Enabled = !_isBusy;
                _navButtons[i].Invalidate();
            }

            _btnPrev.Enabled = !_isBusy && _currentStep > 0;

            if (_currentStep == 0)
            {
                _btnNext.Text = "下一步";
                _btnNext.Enabled = !_isBusy && step1Done;
            }
            else if (_currentStep == 1)
            {
                _btnNext.Text = "预览与校验";
                _btnNext.Enabled = !_isBusy && step2Done;
            }
            else if (_currentStep == 2)
            {
                _btnNext.Text = "开始导入";
                _btnNext.Enabled = !_isBusy && step1Done && step2Done;
            }
            else
            {
                _btnNext.Text = "重新导入";
                _btnNext.Enabled = !_isBusy && step1Done && step2Done;
            }
        }

        private void OnChildBusyChanged(bool busy, string message)
        {
            _isBusy = busy;
            if (busy)
            {
                _progressBar.Style = _currentStep < 2 ? ProgressBarStyle.Marquee : ProgressBarStyle.Continuous;
                SetStatus(message, Theme.Primary);
            }
            else
            {
                _progressBar.Style = ProgressBarStyle.Continuous;
                if (_currentStep < 2) _progressBar.Value = 0;
                SetStatus(message, Theme.TextSecondary);
            }
            UpdateNavigationState();
        }

        private void SetProgress(int pct)
        {
            _progressBar.Style = ProgressBarStyle.Continuous;
            _progressBar.Value = Math.Max(0, Math.Min(100, pct));
        }

        private void SetStatus(string text, Color color)
        {
            _lblStatus.Text = text ?? "";
            _lblStatus.ForeColor = color;
        }

        /// <summary>
        /// 左侧深色导航栏自定义步骤按钮（带序号圆点 / 完成勾选态 / 激活蓝条）
        /// </summary>
        private class NavStepButton : Control
        {
            private readonly int _stepNumber;
            private readonly string _title;
            private bool _hover;

            public bool IsActive { get; set; }
            public bool IsCompleted { get; set; }

            public NavStepButton(int stepNumber, string title)
            {
                _stepNumber = stepNumber;
                _title = title;
                Cursor = Cursors.Hand;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

                MouseEnter += (s, e) => { _hover = true; Invalidate(); };
                MouseLeave += (s, e) => { _hover = false; Invalidate(); };
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                Color bg = IsActive ? Color.FromArgb(22, 60, 108) : (_hover ? Theme.NavHover : Theme.NavBg);
                using (var br = new SolidBrush(bg))
                {
                    g.FillRectangle(br, ClientRectangle);
                }

                if (IsActive)
                {
                    using (var barBrush = new SolidBrush(Theme.NavActive))
                    {
                        g.FillRectangle(barBrush, 0, 6, 4, Height - 12);
                    }
                }

                // 序号圆点
                var circleRect = new Rectangle(18, (Height - 24) / 2, 24, 24);
                var sfCenter = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

                if (IsCompleted)
                {
                    using (var br = new SolidBrush(Theme.Success))
                    {
                        g.FillEllipse(br, circleRect);
                    }
                    using (var brTxt = new SolidBrush(Color.White))
                    {
                        g.DrawString("✓", Theme.FontBodyBold, brTxt, circleRect, sfCenter);
                    }
                }
                else if (IsActive)
                {
                    using (var br = new SolidBrush(Theme.NavActive))
                    {
                        g.FillEllipse(br, circleRect);
                    }
                    using (var brTxt = new SolidBrush(Color.White))
                    {
                        g.DrawString(_stepNumber.ToString(), Theme.FontBodyBold, brTxt, circleRect, sfCenter);
                    }
                }
                else
                {
                    using (var pen = new Pen(Color.FromArgb(100, 116, 139), 1.4f))
                    {
                        g.DrawEllipse(pen, circleRect);
                    }
                    using (var brTxt = new SolidBrush(Color.FromArgb(148, 163, 184)))
                    {
                        g.DrawString(_stepNumber.ToString(), Theme.FontSmall, brTxt, circleRect, sfCenter);
                    }
                }

                // 标题文字
                Color txtColor = IsActive ? Color.White : Color.FromArgb(203, 213, 225);
                var textRect = new Rectangle(52, 0, Width - 58, Height);
                var sfLeft = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center };
                using (var brTitle = new SolidBrush(txtColor))
                {
                    g.DrawString(_title, IsActive ? Theme.FontBodyBold : Theme.FontBody, brTitle, textRect, sfLeft);
                }
            }
        }
    }
}
