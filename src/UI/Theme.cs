using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Reflection;
using System.Windows.Forms;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 全局视觉主题、配色、字体与 WinForms 现代化控件辅助工具
    /// </summary>
    public static class Theme
    {
        public static readonly Color BgPage = Color.FromArgb(245, 247, 250);       // #F5F7FA
        public static readonly Color BgCard = Color.White;
        public static readonly Color NavBg = Color.FromArgb(0, 21, 41);            // #001529
        public static readonly Color NavHover = Color.FromArgb(14, 42, 71);
        public static readonly Color NavActive = Color.FromArgb(22, 119, 255);     // #1677FF
        public static readonly Color Primary = Color.FromArgb(22, 119, 255);       // #1677FF
        public static readonly Color PrimaryHover = Color.FromArgb(64, 150, 255);
        public static readonly Color Success = Color.FromArgb(82, 196, 26);        // #52C41A
        public static readonly Color SuccessBg = Color.FromArgb(246, 255, 237);
        public static readonly Color Warning = Color.FromArgb(250, 173, 20);       // #FAAD14
        public static readonly Color WarningBg = Color.FromArgb(255, 251, 230);
        public static readonly Color Error = Color.FromArgb(255, 77, 79);          // #FF4D4F
        public static readonly Color ErrorBg = Color.FromArgb(255, 241, 240);
        public static readonly Color FillBlue = Color.FromArgb(22, 119, 255);
        public static readonly Color FillBlueBg = Color.FromArgb(230, 244, 255);
        public static readonly Color SkipGray = Color.FromArgb(140, 140, 140);
        public static readonly Color Border = Color.FromArgb(226, 232, 240);
        public static readonly Color TextPrimary = Color.FromArgb(31, 41, 55);
        public static readonly Color TextSecondary = Color.FromArgb(107, 114, 128);
        public static readonly Color HeaderGridBg = Color.FromArgb(248, 250, 252);

        public static readonly Font FontBody = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular);
        public static readonly Font FontBodyBold = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold);
        public static readonly Font FontSmall = new Font("Microsoft YaHei UI", 8.5F, FontStyle.Regular);
        public static readonly Font FontCardTitle = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold);
        public static readonly Font FontPageTitle = new Font("Microsoft YaHei UI", 13.5F, FontStyle.Bold);
        public static readonly Font FontMono = new Font("Consolas", 9F, FontStyle.Regular);

        public static void EnableDoubleBuffer(Control ctrl)
        {
            if (ctrl == null) return;
            try
            {
                PropertyInfo prop = typeof(Control).GetProperty("DoubleBuffered",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                if (prop != null) prop.SetValue(ctrl, true, null);
            }
            catch { }
        }

        public static Button CreatePrimaryButton(string text, int width, int height)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = Primary,
                ForeColor = Color.White,
                Font = FontBodyBold,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = PrimaryHover;
            return btn;
        }

        public static Button CreateDefaultButton(string text, int width, int height)
        {
            var btn = new Button
            {
                Text = text,
                Width = width,
                Height = height,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = TextPrimary,
                Font = FontBody,
                Cursor = Cursors.Hand,
                UseVisualStyleBackColor = false
            };
            btn.FlatAppearance.BorderColor = Border;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = Color.FromArgb(241, 245, 249);
            return btn;
        }

        public static Panel CreateCardPanel()
        {
            var panel = new BorderedPanel
            {
                BackColor = BgCard,
                BorderColor = Border,
                Padding = new Padding(12)
            };
            EnableDoubleBuffer(panel);
            return panel;
        }

        public static void StyleDataGridView(DataGridView dgv)
        {
            EnableDoubleBuffer(dgv);
            dgv.BackgroundColor = Color.White;
            dgv.BorderStyle = BorderStyle.FixedSingle;
            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgv.GridColor = Color.FromArgb(238, 242, 246);
            dgv.EnableHeadersVisualStyles = false;
            dgv.RowHeadersVisible = false;
            dgv.AllowUserToAddRows = false;
            dgv.AllowUserToDeleteRows = false;
            dgv.AllowUserToResizeRows = false;
            dgv.ReadOnly = true;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;
            dgv.AutoGenerateColumns = false;
            dgv.RowTemplate.Height = 28;
            dgv.ColumnHeadersHeight = 32;
            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;

            dgv.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = HeaderGridBg,
                ForeColor = TextPrimary,
                Font = FontBodyBold,
                Alignment = DataGridViewContentAlignment.MiddleLeft,
                Padding = new Padding(6, 0, 6, 0),
                SelectionBackColor = HeaderGridBg,
                SelectionForeColor = TextPrimary
            };

            dgv.DefaultCellStyle = new DataGridViewCellStyle
            {
                BackColor = Color.White,
                ForeColor = TextPrimary,
                Font = FontBody,
                SelectionBackColor = Color.FromArgb(230, 244, 255),
                SelectionForeColor = TextPrimary,
                Padding = new Padding(6, 0, 6, 0)
            };
        }

        public static GraphicsPath CreateRoundedRectPath(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int d = radius * 2;
            if (d <= 0)
            {
                path.AddRectangle(bounds);
                return path;
            }
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }

    /// <summary>
    /// 带柔和圆角细边框的白色卡片面板
    /// </summary>
    public class BorderedPanel : Panel
    {
        public Color BorderColor { get; set; }
        public int CornerRadius { get; set; }

        public BorderedPanel()
        {
            BorderColor = Theme.Border;
            CornerRadius = 6;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(0, 0, Width - 1, Height - 1);
            using (var pen = new Pen(BorderColor, 1f))
            using (var path = Theme.CreateRoundedRectPath(rect, CornerRadius))
            {
                e.Graphics.DrawPath(pen, path);
            }
        }
    }
}
