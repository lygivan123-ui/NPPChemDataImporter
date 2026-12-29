using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace NPPChemDataImporter
{
    /// <summary>
    /// Excel COM 封装与通用数据清洗工具
    /// </summary>
    public static class ExcelHelper
    {
        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        public static dynamic CreateExcelApp()
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                throw new InvalidOperationException("未检测到本机安装的 Microsoft Excel，请确认已安装 Office Excel。");
            }
            dynamic app = Activator.CreateInstance(excelType);
            app.Visible = false;
            app.DisplayAlerts = false;
            app.ScreenUpdating = false;
            app.AskToUpdateLinks = false;
            return app;
        }

        public static void SafeQuitExcel(dynamic app)
        {
            if (app == null) return;
            uint excelPid = 0;
            try
            {
                int hwnd = (int)app.Hwnd;
                if (hwnd != 0) GetWindowThreadProcessId(new IntPtr(hwnd), out excelPid);
            }
            catch { }

            try { app.DisplayAlerts = false; } catch { }
            try { app.Quit(); } catch { }
            try { Marshal.FinalReleaseComObject(app); } catch { }
            app = null;

            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();

            // 仅针对当前工具自行创建的隐藏 Excel 实例 PID 做退出兜底，绝不影响用户自己打开的 Excel
            if (excelPid > 0)
            {
                try
                {
                    using (Process proc = Process.GetProcessById((int)excelPid))
                    {
                        if (!proc.HasExited && !proc.WaitForExit(1500))
                        {
                            proc.Kill();
                            proc.WaitForExit(1000);
                        }
                    }
                }
                catch { }
            }
        }

        public static dynamic OpenWorkbookReadOnly(dynamic excel, string path)
        {
            return excel.Workbooks.Open(path, 0, true);
        }

        public static void SafeCloseWorkbook(dynamic wb, bool saveChanges)
        {
            if (wb == null) return;
            try { wb.Close(saveChanges); } catch { }
            try { Marshal.FinalReleaseComObject(wb); } catch { }
        }

        /// <summary>
        /// 清理表头文本（合并多行换行符为空格，去除首尾空白）
        /// </summary>
        public static string NormalizeHeader(object val)
        {
            if (val == null) return "";
            string s = Convert.ToString(val) ?? "";
            s = Regex.Replace(s, @"\r?\n", " ");
            s = Regex.Replace(s, @"\s+", " ");
            return NormalizeChemText(s).Trim();
        }

        /// <summary>
        /// 将化学式下标数字、全角括号及符号归一化为标准 ASCII，便于表头匹配
        /// </summary>
        public static string NormalizeChemText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s
                .Replace('（', '(').Replace('）', ')')
                .Replace('＋', '+').Replace('－', '-')
                .Replace('₀', '0').Replace('₁', '1').Replace('₂', '2').Replace('₃', '3').Replace('₄', '4')
                .Replace('₅', '5').Replace('₆', '6').Replace('₇', '7').Replace('₈', '8').Replace('₉', '9')
                .Replace('⁰', '0').Replace('¹', '1').Replace('²', '2').Replace('³', '3')
                .Replace('⁻', '-').Replace('⁺', '+')
                .Replace("　", " ");
        }

        /// <summary>
        /// 将 1-based 列号转换为 Excel 列字母（如 8 -> H）
        /// </summary>
        public static string ColumnIndexToLetter(int col)
        {
            if (col <= 0) return "?";
            string res = "";
            while (col > 0)
            {
                int rem = (col - 1) % 26;
                res = (char)('A' + rem) + res;
                col = (col - 1) / 26;
            }
            return res;
        }

        public static string SafeTrim(object val)
        {
            if (val == null) return "";
            return (Convert.ToString(val) ?? "").Trim();
        }

        /// <summary>
        /// 判断字符串是否为无效占位符（空、/、\、-、-- 等）
        /// </summary>
        public static bool IsEmptyOrPlaceholder(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return true;
            string t = s.Trim();
            return t == "/" || t == "\\" || t == "-" || t == "--" || t == "—" || t == "无" || t == "N/A";
        }

        /// <summary>
        /// 解析纯数值（支持去掉前导 '<' 或 '＜' 检出限符号）
        /// </summary>
        public static bool TryParseNumeric(string raw, bool stripLessThan, out double value)
        {
            value = 0;
            if (IsEmptyOrPlaceholder(raw)) return false;
            string t = raw.Trim();
            if (stripLessThan && (t.StartsWith("<") || t.StartsWith("＜")))
            {
                t = t.Substring(1).Trim();
            }
            return double.TryParse(t, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out value);
        }

        /// <summary>
        /// 解析 Excel 单元格中的日期（支持 OADate 序列号、DateTime、yyyy-MM-dd、yyyy/M/d、yyyy.M.d、yyyy年M月d日、M月d日 等）
        /// </summary>
        public static bool TryParseDate(object raw, out DateTime date, int defaultYear = 0)
        {
            date = DateTime.MinValue;
            if (raw == null) return false;

            if (raw is DateTime)
            {
                date = ((DateTime)raw).Date;
                return true;
            }
            if (raw is double || raw is float || raw is int || raw is long)
            {
                double d = Convert.ToDouble(raw);
                if (d > 20000 && d < 80000)
                {
                    try
                    {
                        date = DateTime.FromOADate(d).Date;
                        return true;
                    }
                    catch { }
                }
            }

            string s = Convert.ToString(raw);
            if (string.IsNullOrWhiteSpace(s)) return false;
            s = s.Trim();

            // 尝试先按数字 OADate 解析
            double oa;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out oa) && oa > 20000 && oa < 80000)
            {
                try
                {
                    date = DateTime.FromOADate(oa).Date;
                    return true;
                }
                catch { }
            }

            // 兼容中文日期（2026年12月1日、12月1日）
            Match mCn = Regex.Match(s, @"^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?");
            if (mCn.Success)
            {
                int y = int.Parse(mCn.Groups[1].Value);
                int mo = int.Parse(mCn.Groups[2].Value);
                int dy = int.Parse(mCn.Groups[3].Value);
                if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= DateTime.DaysInMonth(y, mo))
                {
                    date = new DateTime(y, mo, dy);
                    return true;
                }
            }
            if (defaultYear > 2000)
            {
                Match mShortCn = Regex.Match(s, @"^(\d{1,2})\s*月\s*(\d{1,2})\s*日?$");
                if (mShortCn.Success)
                {
                    int mo = int.Parse(mShortCn.Groups[1].Value);
                    int dy = int.Parse(mShortCn.Groups[2].Value);
                    if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= DateTime.DaysInMonth(defaultYear, mo))
                    {
                        date = new DateTime(defaultYear, mo, dy);
                        return true;
                    }
                }
                Match mShort = Regex.Match(s, @"^(\d{1,2})[./-](\d{1,2})$");
                if (mShort.Success)
                {
                    int mo = int.Parse(mShort.Groups[1].Value);
                    int dy = int.Parse(mShort.Groups[2].Value);
                    if (mo >= 1 && mo <= 12 && dy >= 1 && dy <= DateTime.DaysInMonth(defaultYear, mo))
                    {
                        date = new DateTime(defaultYear, mo, dy);
                        return true;
                    }
                }
            }

            // 统一分隔符
            string norm = s.Replace('.', '-').Replace('/', '-');
            string[] formats = new[]
            {
                "yyyy-MM-dd", "yyyy-M-d", "yyyy-MM-d", "yyyy-M-dd",
                "yyyy-MM-dd HH:mm:ss", "yyyy-M-d HH:mm:ss",
                "yyyy-MM-dd HH:mm", "yyyy-M-d HH:mm",
                "yyyyMMdd"
            };
            DateTime parsed;
            if (DateTime.TryParseExact(norm, formats, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed))
            {
                date = parsed.Date;
                return true;
            }
            if (DateTime.TryParse(norm, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed))
            {
                date = parsed.Date;
                return true;
            }
            return false;
        }

        /// <summary>
        /// 解析 Excel 单元格中的时间（支持小数日分数或 HH:mm / HH:mm:ss 字符串）
        /// </summary>
        public static bool TryParseTime(object raw, out TimeSpan time, out string formatted)
        {
            time = TimeSpan.Zero;
            formatted = "00:00";
            if (raw == null) return false;

            if (raw is DateTime)
            {
                time = ((DateTime)raw).TimeOfDay;
                formatted = string.Format("{0:D2}:{1:D2}", time.Hours, time.Minutes);
                return true;
            }
            if (raw is double || raw is float)
            {
                double frac = Convert.ToDouble(raw);
                frac = frac - Math.Floor(frac);
                if (frac >= 0 && frac < 1.0)
                {
                    int totalMin = (int)Math.Round(frac * 24.0 * 60.0);
                    if (totalMin >= 1440) totalMin = 0;
                    time = TimeSpan.FromMinutes(totalMin);
                    formatted = string.Format("{0:D2}:{1:D2}", time.Hours, time.Minutes);
                    return true;
                }
            }

            string s = Convert.ToString(raw);
            if (string.IsNullOrWhiteSpace(s)) return false;
            s = s.Trim();

            double dVal;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out dVal) && dVal >= 0 && dVal < 1.0)
            {
                int totalMin = (int)Math.Round(dVal * 24.0 * 60.0);
                if (totalMin >= 1440) totalMin = 0;
                time = TimeSpan.FromMinutes(totalMin);
                formatted = string.Format("{0:D2}:{1:D2}", time.Hours, time.Minutes);
                return true;
            }

            TimeSpan ts;
            if (TimeSpan.TryParse(s, out ts))
            {
                time = new TimeSpan(ts.Hours, ts.Minutes, 0);
                formatted = string.Format("{0:D2}:{1:D2}", time.Hours, time.Minutes);
                return true;
            }

            Match m = Regex.Match(s, @"(\d{1,2})\s*[:：]\s*(\d{1,2})");
            if (m.Success)
            {
                int h = int.Parse(m.Groups[1].Value);
                int min = int.Parse(m.Groups[2].Value);
                if (h >= 0 && h < 24 && min >= 0 && min < 60)
                {
                    time = new TimeSpan(h, min, 0);
                    formatted = string.Format("{0:D2}:{1:D2}", h, min);
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// 解析机组号（严格匹配独立 1/2，兼容 "1", "2", 1.0, "1#", "1号机", "1号机组", "U1"，排除 "10"/"12"/"3" 等）
        /// </summary>
        public static int ParseUnit(object raw)
        {
            if (raw == null) return 0;
            if (raw is double || raw is float || raw is int || raw is long)
            {
                double d = Convert.ToDouble(raw);
                if (Math.Abs(d - 1.0) < 0.0001) return 1;
                if (Math.Abs(d - 2.0) < 0.0001) return 2;
                return 0;
            }
            string s = SafeTrim(raw);
            if (string.IsNullOrEmpty(s)) return 0;
            double num;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
            {
                if (Math.Abs(num - 1.0) < 0.0001) return 1;
                if (Math.Abs(num - 2.0) < 0.0001) return 2;
                return 0;
            }
            // 使用负向数字前后瞻，避免将 "10"、"12"、"20" 误判为 1 或 2
            Match m = Regex.Match(s, @"(?<!\d)([12])(?!\d)");
            if (m.Success) return int.Parse(m.Groups[1].Value);
            return 0;
        }

        /// <summary>
        /// 从目标台账文件名中提取 4 位年份（如 "2026年一期..." -> 2026），未识别则返回 null
        /// </summary>
        public static int? ExtractYearFromFileName(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath)) return null;
            string name = Path.GetFileNameWithoutExtension(filePath) ?? "";
            Match m = Regex.Match(name, @"(?<!\d)(20\d{2})(?!\d)");
            if (m.Success)
            {
                int y = int.Parse(m.Groups[1].Value);
                if (y >= 2000 && y <= 2099) return y;
            }
            return null;
        }

        /// <summary>
        /// 按机组号与月份查找工作表（兼容 1#1月、1#1月 、1#01月、1# 1月、1号机1月、1号机组01月、U1-1月 等变体）
        /// </summary>
        public static dynamic FindUnitMonthWorksheet(dynamic wb, int unit, int month)
        {
            string exact = string.Format("{0}#{1}月", unit, month);
            dynamic ws = FindWorksheetByTrimmedName(wb, exact);
            if (ws != null) return ws;

            string pattern = string.Format(@"^(?:{0}#|{0}＃|{0}号机组?|U{0})[\-_]*0?{1}月?$", unit, month);
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic cand = wb.Worksheets.Item(i);
                string compact = Regex.Replace(Convert.ToString(cand.Name) ?? "", @"\s+", "");
                if (Regex.IsMatch(compact, pattern, RegexOptions.IgnoreCase))
                {
                    return cand;
                }
            }
            return null;
        }

        /// <summary>
        /// 按去除首尾空格后的名称查找工作表
        /// </summary>
        public static dynamic FindWorksheetByTrimmedName(dynamic wb, string targetName)
        {
            string target = (targetName ?? "").Trim();
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic ws = wb.Worksheets.Item(i);
                string name = Convert.ToString(ws.Name) ?? "";
                if (string.Equals(name.Trim(), target, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            return null;
        }

        /// <summary>
        /// 按正则或子串查找最后一个匹配的工作表（用于定位最新寿期，如 U1C17、U2C16）
        /// </summary>
        public static dynamic FindLastWorksheetContaining(dynamic wb, string keyword)
        {
            dynamic matched = null;
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic ws = wb.Worksheets.Item(i);
                string name = (Convert.ToString(ws.Name) ?? "").Trim();
                if (name.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    matched = ws;
                }
            }
            return matched;
        }

        /// <summary>
        /// 准备输出目标文件路径：若不覆盖原文件，则先将模板复制到 OutputDirectory；若覆盖，则先生成 .bak 备份
        /// </summary>
        public static string PrepareWorkingCopy(string templatePath, bool overwriteOriginal, string outputDirectory, Action<string> log)
        {
            if (overwriteOriginal)
            {
                string bakPath = templatePath + ".bak_" + DateTime.Now.ToString("yyyyMMdd_HHmmss");
                File.Copy(templatePath, bakPath, true);
                if (log != null) log("  已创建原文件备份: " + Path.GetFileName(bakPath));
                return templatePath;
            }
            else
            {
                if (string.IsNullOrWhiteSpace(outputDirectory))
                {
                    outputDirectory = Path.Combine(Path.GetDirectoryName(templatePath), "导入输出结果");
                }
                Directory.CreateDirectory(outputDirectory);
                string destPath = Path.Combine(outputDirectory, Path.GetFileName(templatePath));
                File.Copy(templatePath, destPath, true);
                return destPath;
            }
        }

        /// <summary>
        /// 将工作表名称中的单引号转义并按需加引号，用于公式/图表 Series
        /// </summary>
        public static string QuoteSheetName(string sheetName)
        {
            return "'" + sheetName.Replace("'", "''") + "'";
        }

        /// <summary>
        /// 将图表 Series 公式中指向当前 Sheet 的旧终止行号扩展为新的终止行号
        /// </summary>
        public static void ExtendChartSeriesEndRow(dynamic ws, int oldEndRow, int newEndRow, Action<string> log)
        {
            if (newEndRow <= oldEndRow) return;
            try
            {
                int chartCount = (int)ws.ChartObjects().Count;
                string sheetName = Convert.ToString(ws.Name) ?? "";
                string oldToken = "$" + oldEndRow.ToString();
                string newToken = "$" + newEndRow.ToString();

                for (int i = 1; i <= chartCount; i++)
                {
                    dynamic co = ws.ChartObjects(i);
                    dynamic chart = co.Chart;
                    int sCount = (int)chart.SeriesCollection().Count;
                    for (int s = 1; s <= sCount; s++)
                    {
                        try
                        {
                            dynamic ser = chart.SeriesCollection(s);
                            string formula = Convert.ToString(ser.Formula) ?? "";
                            if (string.IsNullOrEmpty(formula)) continue;
                            if (formula.IndexOf(sheetName, StringComparison.OrdinalIgnoreCase) < 0) continue;

                            // 将形如 :$X$oldEndRow 的结尾替换为 :$X$newEndRow
                            string updated = Regex.Replace(
                                formula,
                                @"(:\$[A-Z]{1,3})\$" + oldEndRow.ToString() + @"\b",
                                "$1" + newToken
                            );
                            if (updated != formula)
                            {
                                ser.Formula = updated;
                            }
                        }
                        catch
                        {
                            // 忽略个别静态常量系列（如边界线）
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                if (log != null) log("  [提示] 更新图表数据区域时出现轻微异常（不影响数据写入）: " + ex.Message);
            }
        }
    }
}
