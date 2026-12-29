using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 步骤 1：选择“默认导出结果”源文件（支持大面积拖拽 + 后台自动扫描识别系统与日期范围）
    /// </summary>
    public class StepSourcePanel : UserControl
    {
        private DropZonePanel _dropZone;
        private ListView _listView;
        private Button _btnAdd;
        private Button _btnRemove;
        private Button _btnClear;
        private Button _btnRescan;
        private Label _lblSummary;

        private readonly Dictionary<string, SourceInfo> _sourceMap = new Dictionary<string, SourceInfo>(StringComparer.OrdinalIgnoreCase);
        private bool _isScanning;

        public event EventHandler SourcesChanged;
        public event Action<bool, string> BusyStateChanged;

        public StepSourcePanel()
        {
            Dock = DockStyle.Fill;
            BackColor = Theme.BgPage;
            Font = Theme.FontBody;
            Padding = new Padding(20, 16, 20, 12);
            InitializeUI();
        }

        public List<string> GetSourceFiles()
        {
            return _listView.Items.Cast<ListViewItem>()
                .Select(it => Convert.ToString(it.Tag))
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .ToList();
        }

        public bool HasValidSources
        {
            get { return _listView.Items.Count > 0 && !_isScanning; }
        }

        private void InitializeUI()
        {
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                BackColor = Theme.BgPage
            };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 140));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // 1. 虚线拖拽区
            _dropZone = new DropZonePanel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 10)
            };
            _dropZone.FilesDropped += OnFilesAdded;
            _dropZone.Clicked += (s, e) => OpenAddDialog();

            // 2. 操作栏
            var bar = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
            var leftBtns = new FlowLayoutPanel
            {
                Dock = DockStyle.Left,
                Width = 460,
                FlowDirection = FlowDirection.LeftToRight,
                Padding = new Padding(0, 4, 0, 0)
            };
            _btnAdd = Theme.CreatePrimaryButton("添加导出文件...", 128, 32);
            _btnRemove = Theme.CreateDefaultButton("移除选中", 88, 32);
            _btnClear = Theme.CreateDefaultButton("清空列表", 88, 32);
            _btnRescan = Theme.CreateDefaultButton("重新识别", 88, 32);

            _btnAdd.Click += (s, e) => OpenAddDialog();
            _btnRemove.Click += BtnRemove_Click;
            _btnClear.Click += (s, e) =>
            {
                _listView.Items.Clear();
                _sourceMap.Clear();
                UpdateSummaryLabel();
                NotifyChanged();
            };
            _btnRescan.Click += (s, e) => InspectFilesAsync(GetSourceFiles());

            leftBtns.Controls.Add(_btnAdd);
            leftBtns.Controls.Add(_btnRemove);
            leftBtns.Controls.Add(_btnClear);
            leftBtns.Controls.Add(_btnRescan);

            _lblSummary = new Label
            {
                Dock = DockStyle.Right,
                Width = 420,
                TextAlign = ContentAlignment.MiddleRight,
                ForeColor = Theme.TextSecondary,
                Font = Theme.FontBody,
                Text = "尚未添加源文件"
            };

            bar.Controls.Add(leftBtns);
            bar.Controls.Add(_lblSummary);

            // 3. 文件列表卡片
            var listCard = Theme.CreateCardPanel();
            listCard.Dock = DockStyle.Fill;
            listCard.Padding = new Padding(10);

            _listView = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                MultiSelect = true,
                BorderStyle = BorderStyle.None,
                Font = Theme.FontBody,
                AllowDrop = true
            };
            Theme.EnableDoubleBuffer(_listView);
            _listView.Columns.Add("文件名", 280);
            _listView.Columns.Add("识别系统", 130);
            _listView.Columns.Add("有效记录数", 95, HorizontalAlignment.Right);
            _listView.Columns.Add("日期范围", 200);
            _listView.Columns.Add("机组", 80, HorizontalAlignment.Center);
            _listView.Columns.Add("状态", 120);

            _listView.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effect = DragDropEffects.Copy;
            };
            _listView.DragDrop += (s, e) =>
            {
                var files = (string[])e.Data.GetData(DataFormats.FileDrop);
                OnFilesAdded(files);
            };

            listCard.Controls.Add(_listView);

            layout.Controls.Add(_dropZone, 0, 0);
            layout.Controls.Add(bar, 0, 1);
            layout.Controls.Add(listCard, 0, 2);
            Controls.Add(layout);
        }

        private void OpenAddDialog()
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
                    OnFilesAdded(dlg.FileNames);
                }
            }
        }

        private void OnFilesAdded(string[] files)
        {
            if (files == null || files.Length == 0) return;
            var newFiles = new List<string>();
            foreach (var f in files)
            {
                if (string.IsNullOrWhiteSpace(f) || !File.Exists(f)) continue;
                string ext = Path.GetExtension(f) ?? "";
                if (!ext.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) && !ext.Equals(".xls", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (Path.GetFileName(f).StartsWith("~$")) continue;

                bool exists = _listView.Items.Cast<ListViewItem>()
                    .Any(it => string.Equals(Convert.ToString(it.Tag), f, StringComparison.OrdinalIgnoreCase));
                if (exists) continue;

                var item = new ListViewItem(Path.GetFileName(f)) { Tag = f };
                item.SubItems.Add("识别中...");
                item.SubItems.Add("-");
                item.SubItems.Add("-");
                item.SubItems.Add("-");
                item.SubItems.Add("正在读取");
                item.UseItemStyleForSubItems = false;
                item.SubItems[5].ForeColor = Theme.Primary;
                _listView.Items.Add(item);
                newFiles.Add(f);
            }

            if (newFiles.Count > 0)
            {
                UpdateSummaryLabel();
                InspectFilesAsync(newFiles);
            }
        }

        private void BtnRemove_Click(object sender, EventArgs e)
        {
            var selected = _listView.SelectedItems.Cast<ListViewItem>().ToList();
            foreach (var it in selected)
            {
                string path = Convert.ToString(it.Tag);
                if (!string.IsNullOrEmpty(path)) _sourceMap.Remove(path);
                _listView.Items.Remove(it);
            }
            UpdateSummaryLabel();
            NotifyChanged();
        }

        private async void InspectFilesAsync(List<string> files)
        {
            if (files == null || files.Count == 0 || _isScanning) return;
            _isScanning = true;
            SetBusy(true, string.Format("正在识别 {0} 个源文件结构与日期范围...", files.Count));
            SetButtonsEnabled(false);

            try
            {
                var infos = await Task.Run(() =>
                {
                    var engine = new ImportEngine(null, null);
                    return engine.InspectSources(files);
                });

                foreach (var info in infos)
                {
                    _sourceMap[info.FilePath] = info;
                    UpdateListViewItem(info);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("识别源文件时发生错误：\r\n" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                _isScanning = false;
                SetButtonsEnabled(true);
                UpdateSummaryLabel();
                SetBusy(false, "源文件识别完成");
                NotifyChanged();
            }
        }

        private void UpdateListViewItem(SourceInfo info)
        {
            foreach (ListViewItem it in _listView.Items)
            {
                if (!string.Equals(Convert.ToString(it.Tag), info.FilePath, StringComparison.OrdinalIgnoreCase)) continue;
                it.SubItems[1].Text = info.SystemTypes ?? "-";
                it.SubItems[2].Text = info.RecordCount.ToString();
                it.SubItems[3].Text = info.DateRangeText;
                it.SubItems[4].Text = info.Units ?? "-";
                it.SubItems[5].Text = info.Status ?? "-";

                if (info.Status == "就绪")
                {
                    it.SubItems[5].ForeColor = Theme.Success;
                }
                else if (info.Status == "无有效记录")
                {
                    it.SubItems[5].ForeColor = Theme.Warning;
                }
                else
                {
                    it.SubItems[5].ForeColor = Theme.Error;
                }
                break;
            }
        }

        private void UpdateSummaryLabel()
        {
            int count = _listView.Items.Count;
            if (count == 0)
            {
                _lblSummary.Text = "尚未添加源文件";
                return;
            }
            int jaa = _sourceMap.Values.Sum(x => x.JaaCount);
            int lcq = _sourceMap.Values.Sum(x => x.LcqCount);
            _lblSummary.Text = string.Format("已添加 {0} 个文件 | JAA {1} 条，LCQ {2} 条", count, jaa, lcq);
        }

        private void SetButtonsEnabled(bool enabled)
        {
            _btnAdd.Enabled = enabled;
            _btnRemove.Enabled = enabled;
            _btnClear.Enabled = enabled;
            _btnRescan.Enabled = enabled;
        }

        private void SetBusy(bool busy, string msg)
        {
            if (BusyStateChanged != null) BusyStateChanged(busy, msg);
        }

        private void NotifyChanged()
        {
            if (SourcesChanged != null) SourcesChanged(this, EventArgs.Empty);
        }

        /// <summary>
        /// 虚线边框拖拽区控件
        /// </summary>
        private class DropZonePanel : Panel
        {
            private bool _isDragHover;
            public event Action<string[]> FilesDropped;
            public event EventHandler Clicked;

            public DropZonePanel()
            {
                AllowDrop = true;
                BackColor = Color.White;
                Cursor = Cursors.Hand;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);

                DragEnter += (s, e) =>
                {
                    if (e.Data.GetDataPresent(DataFormats.FileDrop))
                    {
                        e.Effect = DragDropEffects.Copy;
                        _isDragHover = true;
                        Invalidate();
                    }
                };
                DragLeave += (s, e) => { _isDragHover = false; Invalidate(); };
                DragDrop += (s, e) =>
                {
                    _isDragHover = false;
                    Invalidate();
                    var files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (FilesDropped != null) FilesDropped(files);
                };
                Click += (s, e) => { if (Clicked != null) Clicked(this, EventArgs.Empty); };
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                var rect = new Rectangle(1, 1, Width - 3, Height - 3);
                using (var path = Theme.CreateRoundedRectPath(rect, 8))
                {
                    using (var bgBrush = new SolidBrush(_isDragHover ? Theme.FillBlueBg : Color.White))
                    {
                        g.FillPath(bgBrush, path);
                    }
                    using (var pen = new Pen(_isDragHover ? Theme.Primary : Color.FromArgb(180, 198, 220), 1.6f))
                    {
                        pen.DashStyle = DashStyle.Dash;
                        g.DrawPath(pen, path);
                    }
                }

                string mainText = "将“默认导出结果” Excel 文件拖到此处，或点击此处选择文件";
                string subText = "支持一次选择多个 .xlsx / .xls 文件，自动识别 JAA（一回路）与 LCQ（排污水）系统";

                var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                using (var mainBrush = new SolidBrush(_isDragHover ? Theme.Primary : Theme.TextPrimary))
                using (var subBrush = new SolidBrush(Theme.TextSecondary))
                using (var titleFont = new Font("Microsoft YaHei UI", 11F, FontStyle.Bold))
                {
                    g.DrawString(mainText, titleFont, mainBrush, new RectangleF(0, Height / 2f - 26, Width, 28), sf);
                    g.DrawString(subText, Theme.FontBody, subBrush, new RectangleF(0, Height / 2f + 6, Width, 24), sf);
                }
            }
        }
    }
}
