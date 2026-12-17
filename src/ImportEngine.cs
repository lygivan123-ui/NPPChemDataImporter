using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace NPPChemDataImporter
{
    /// <summary>
    /// 核心数据解析与四台账自动导入引擎
    /// </summary>
    public class ImportEngine
    {
        private readonly Action<string> _log;
        private readonly Action<int> _progress;

        public ImportEngine(Action<string> log, Action<int> progress)
        {
            _log = log ?? (s => { });
            _progress = progress ?? (p => { });
        }

        public List<TargetImportSummary> Execute(ImportConfig config)
        {
            var results = new List<TargetImportSummary>();
            if (config.SourceFiles == null || config.SourceFiles.Count == 0)
            {
                throw new InvalidOperationException("请至少选择一个“默认导出结果”源文件。");
            }

            dynamic excel = null;
            try
            {
                _log("正在启动后台 Microsoft Excel 引擎...");
                _progress(5);
                excel = ExcelHelper.CreateExcelApp();

                var jaaRecords = new List<JaaRecord>();
                var lcqRecords = new List<LcqRecord>();

                // 1. 读取所有源文件
                int srcCount = config.SourceFiles.Count;
                for (int i = 0; i < srcCount; i++)
                {
                    string src = config.SourceFiles[i];
                    if (!File.Exists(src))
                    {
                        _log("[警告] 源文件不存在，已跳过: " + src);
                        continue;
                    }
                    _log(string.Format("正在读取源文件 ({0}/{1}): {2}", i + 1, srcCount, Path.GetFileName(src)));
                    LoadSourceWorkbook(excel, src, config, jaaRecords, lcqRecords);
                    _progress(5 + (int)(25.0 * (i + 1) / srcCount));
                }

                _log(string.Format("源文件解析完成：共提取 JAA(一回路) 记录 {0} 条，LCQ(排污水) 记录 {1} 条。",
                    jaaRecords.Count, lcqRecords.Count));

                // 2. 依次处理四个目标附件
                if (config.EnableTotalIodine && !string.IsNullOrWhiteSpace(config.TargetTotalIodinePath))
                {
                    _progress(35);
                    results.Add(ProcessTotalIodine(excel, config, jaaRecords));
                }

                if (config.EnableRadiochem && !string.IsNullOrWhiteSpace(config.TargetRadiochemPath))
                {
                    _progress(52);
                    results.Add(ProcessRadiochem(excel, config, jaaRecords));
                }

                if (config.EnableBlowdown && !string.IsNullOrWhiteSpace(config.TargetBlowdownPath))
                {
                    _progress(70);
                    results.Add(ProcessBlowdown(excel, config, lcqRecords));
                }

                if (config.EnablePrimaryChem && !string.IsNullOrWhiteSpace(config.TargetPrimaryChemPath))
                {
                    _progress(86);
                    results.Add(ProcessPrimaryChem(excel, config, jaaRecords));
                }

                _progress(100);
                _log("全部导入任务执行完毕！");
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return results;
        }

        #region 1. 源文件解析

        private void LoadSourceWorkbook(dynamic excel, string path, ImportConfig config,
            List<JaaRecord> jaaList, List<LcqRecord> lcqList)
        {
            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(path, 0, true);
                dynamic ws = wb.Worksheets.Item(1);
                dynamic used = ws.UsedRange;
                int rows = (int)used.Rows.Count;
                int cols = (int)used.Columns.Count;
                if (rows < 3 || cols < 10)
                {
                    _log("  [警告] 表格行列数过少，跳过此文件。");
                    return;
                }

                object[,] data = (object[,])ws.Range[ws.Cells[1, 1], ws.Cells[rows, cols]].Value2;

                // 自动定位表头行（含“机组号”和“采样完成日期”）
                int headerRow = 2;
                for (int r = 1; r <= Math.Min(5, rows); r++)
                {
                    bool hasUnit = false, hasDate = false;
                    for (int c = 1; c <= Math.Min(15, cols); c++)
                    {
                        string h = ExcelHelper.NormalizeHeader(data[r, c]);
                        if (h.Contains("机组号")) hasUnit = true;
                        if (h.Contains("采样完成日期")) hasDate = true;
                    }
                    if (hasUnit && hasDate) { headerRow = r; break; }
                }

                var headers = new string[cols + 1];
                for (int c = 1; c <= cols; c++)
                {
                    headers[c] = ExcelHelper.NormalizeHeader(data[headerRow, c]);
                }

                // 公共基础列
                int colUnit = FindCol(headers, h => h == "机组号" || h.Contains("机组号"));
                int colSys = FindCol(headers, h => h == "系统号" || h.Contains("系统号"));
                int colDevCode = FindCol(headers, h => h == "设备位号" || h.Contains("设备位号"));
                int colDevName = FindCol(headers, h => h == "设备位名称" || h.Contains("设备位名称"));
                int colTaskCode = FindCol(headers, h => h.Contains("任务编号"));
                int colTaskName = FindCol(headers, h => h.Contains("任务名称"));
                int colPower = FindCol(headers, h => h.Contains("当前功率"));
                int colMode = FindCol(headers, h => h.Contains("机组模式"));
                int colDate = FindCol(headers, h => h.Contains("采样完成日期"));
                int colTime = FindCol(headers, h => h.Contains("采样完成时间"));

                // 判断文件中包含的系统类型（也支持单文件同时含 JAA 和 LCQ）
                // JAA 特征列（使用多列匹配，自动兼容新旧重复列、独立 NH3/总碱金属/阴离子列、NH3 下标及全角括号）
                var colsJaaNh3 = DistinctAppendCols(
                    FindAllCols(headers, h => h.Contains("阳离子") && ContainsIgnoreCase(h, "NH3")),
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "NH3") && !h.Contains("加氨"))
                );
                var colsJaaAlkali = DistinctAppendCols(
                    FindAllCols(headers, h => h.Contains("阳离子") && h.Contains("总碱金属")),
                    FindAllCols(headers, h => h.Contains("总碱金属") && !h.Contains("区域"))
                );
                var colsJaaH2Manual = FindAllCols(headers, h => ContainsIgnoreCase(h, "H2") && !h.Contains("在线表") && !ContainsIgnoreCase(h, "H3BO3") && !ContainsIgnoreCase(h, "N2H4") && !ContainsIgnoreCase(h, "H2O"));
                var colsJaaH2Online = FindAllCols(headers, h => ContainsIgnoreCase(h, "H2") && h.Contains("在线表") && !ContainsIgnoreCase(h, "H3BO3") && !ContainsIgnoreCase(h, "N2H4"));
                var colsJaaH3bo3Manual = FindAllCols(headers, h => ContainsIgnoreCase(h, "H3BO3") && !h.Contains("在线表"));
                var colsJaaH3bo3Online = FindAllCols(headers, h => ContainsIgnoreCase(h, "H3BO3") && h.Contains("在线表"));
                var colsJaaSo4 = DistinctAppendCols(
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "SO42-") && !h.Contains("阴离子")),
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "SO42-"))
                );
                var colsJaaCl = DistinctAppendCols(
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "Cl-") && !h.Contains("在线表") && !h.Contains("阴离子")),
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "Cl-") && !h.Contains("在线表"))
                );
                var colsJaaF = DistinctAppendCols(
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "F-") && !h.Contains("阴离子")),
                    FindAllCols(headers, h => ContainsIgnoreCase(h, "F-"))
                );

                // JAA 放化核素列映射（源列 -> 目标放化表列 6..39）
                var nuclideT0Map = BuildNuclideT0Map(headers);
                int colI131T0Plus1 = FindCol(headers, h => (h.Contains("T0+1") || h.Contains("T0＋1")) && h.Contains("I-131"));
                var nuclideT0Plus3Map = BuildNuclideT0Plus3Map(headers);

                // LCQ 特征列
                int colLcqCondOnline = FindCol(headers, h => h.Contains("λH+") && h.Contains("在线表"));
                int colLcqCondManual = FindCol(headers, h => h.Contains("λH+") && !h.Contains("在线表"));
                int colLcqCl = FindCol(headers, h => h.Contains("Cl-") && !h.Contains("在线表"));

                int jaaAdded = 0, lcqAdded = 0;

                for (int r = headerRow + 1; r <= rows; r++)
                {
                    int unit = colUnit > 0 ? ExcelHelper.ParseUnit(data[r, colUnit]) : 0;
                    if (unit != 1 && unit != 2) continue;

                    string sys = colSys > 0 ? ExcelHelper.SafeTrim(data[r, colSys]).ToUpperInvariant() : "";
                    DateTime sampleDate;
                    if (colDate <= 0 || !ExcelHelper.TryParseDate(data[r, colDate], out sampleDate)) continue;

                    if (config.StartDate.HasValue && sampleDate < config.StartDate.Value.Date) continue;
                    if (config.EndDate.HasValue && sampleDate > config.EndDate.Value.Date) continue;

                    TimeSpan sampleTime;
                    string sampleTimeStr;
                    if (colTime <= 0 || !ExcelHelper.TryParseTime(data[r, colTime], out sampleTime, out sampleTimeStr))
                    {
                        sampleTime = TimeSpan.Zero;
                        sampleTimeStr = "00:00";
                    }

                    string devCode = colDevCode > 0 ? ExcelHelper.SafeTrim(data[r, colDevCode]) : "";
                    string devName = colDevName > 0 ? ExcelHelper.SafeTrim(data[r, colDevName]) : "";
                    string taskCode = colTaskCode > 0 ? ExcelHelper.SafeTrim(data[r, colTaskCode]) : "";
                    string taskName = colTaskName > 0 ? ExcelHelper.SafeTrim(data[r, colTaskName]) : "";

                    if (sys == "JAA")
                    {
                        var rec = new JaaRecord
                        {
                            Unit = unit,
                            SystemCode = sys,
                            DeviceCode = devCode,
                            DeviceName = devName,
                            TaskCode = taskCode,
                            TaskName = taskName,
                            PowerRaw = colPower > 0 ? ExcelHelper.SafeTrim(data[r, colPower]) : "",
                            UnitMode = colMode > 0 ? ExcelHelper.SafeTrim(data[r, colMode]) : "",
                            SampleDate = sampleDate,
                            SampleTime = sampleTime,
                            SampleTimeStr = sampleTimeStr,
                            NH3 = GetFirstValidCellStr(data, r, colsJaaNh3),
                            TotalAlkali = GetFirstValidCellStr(data, r, colsJaaAlkali),
                            H2Manual = GetFirstValidCellStr(data, r, colsJaaH2Manual),
                            H2Online = GetFirstValidCellStr(data, r, colsJaaH2Online),
                            H3BO3Manual = GetFirstValidCellStr(data, r, colsJaaH3bo3Manual),
                            H3BO3Online = GetFirstValidCellStr(data, r, colsJaaH3bo3Online),
                            SO4 = GetFirstValidCellStr(data, r, colsJaaSo4),
                            Cl = GetFirstValidCellStr(data, r, colsJaaCl),
                            F = GetFirstValidCellStr(data, r, colsJaaF)
                        };

                        double pVal;
                        if (ExcelHelper.TryParseNumeric(rec.PowerRaw.Replace("%", ""), false, out pVal))
                        {
                            if (pVal <= 1.5 && rec.PowerRaw.Contains("%")) pVal *= 100.0;
                            rec.PowerPercent = pVal;
                        }

                        // 提取核素列
                        if (rec.Is24hRetain)
                        {
                            string v = GetCellStr(data, r, colI131T0Plus1);
                            if (!ExcelHelper.IsEmptyOrPlaceholder(v)) rec.Nuclides[6] = v;
                        }
                        else if (rec.Is3dRetain)
                        {
                            foreach (var kv in nuclideT0Plus3Map)
                            {
                                string v = GetCellStr(data, r, kv.Key);
                                if (!ExcelHelper.IsEmptyOrPlaceholder(v)) rec.Nuclides[kv.Value] = v;
                            }
                        }
                        else
                        {
                            foreach (var kv in nuclideT0Map)
                            {
                                string v = GetCellStr(data, r, kv.Key);
                                if (!ExcelHelper.IsEmptyOrPlaceholder(v)) rec.Nuclides[kv.Value] = v;
                            }
                            // 兼容部分记录同时含 T0+3 或 T0+1 的情况
                            foreach (var kv in nuclideT0Plus3Map)
                            {
                                string v = GetCellStr(data, r, kv.Key);
                                if (!ExcelHelper.IsEmptyOrPlaceholder(v) && !rec.Nuclides.ContainsKey(kv.Value))
                                    rec.Nuclides[kv.Value] = v;
                            }
                        }

                        jaaList.Add(rec);
                        jaaAdded++;
                    }
                    else if (sys == "LCQ")
                    {
                        int ch = ParseBlowdownChannel(devCode, devName);
                        if (ch == 0) continue; // 忽略 KUA50 / KUA51 等非排污水主取样点

                        var rec = new LcqRecord
                        {
                            Unit = unit,
                            SystemCode = sys,
                            DeviceCode = devCode,
                            DeviceName = devName,
                            TaskCode = taskCode,
                            TaskName = taskName,
                            SampleDate = sampleDate,
                            SampleTime = sampleTime,
                            SampleTimeStr = sampleTimeStr,
                            ChannelIndex = ch,
                            CationCondOnline = GetCellStr(data, r, colLcqCondOnline),
                            CationCondManual = GetCellStr(data, r, colLcqCondManual),
                            Cl = GetCellStr(data, r, colLcqCl)
                        };
                        lcqList.Add(rec);
                        lcqAdded++;
                    }
                }

                _log(string.Format("  提取成功：JAA {0} 条，LCQ {1} 条。", jaaAdded, lcqAdded));
                if (jaaAdded > 0)
                {
                    _log(string.Format("  [列映射] NH3={0} | H2(在线表)={1} | H2(手工)={2}",
                        FormatColList(colsJaaNh3), FormatColList(colsJaaH2Online), FormatColList(colsJaaH2Manual)));
                }
            }
            finally
            {
                ExcelHelper.SafeCloseWorkbook(wb, false);
            }
        }

        private static int FindCol(string[] headers, Func<string, bool> predicate)
        {
            for (int c = 1; c < headers.Length; c++)
            {
                if (!string.IsNullOrEmpty(headers[c]) && predicate(headers[c])) return c;
            }
            return -1;
        }

        private static List<int> FindAllCols(string[] headers, Func<string, bool> predicate)
        {
            var list = new List<int>();
            for (int c = 1; c < headers.Length; c++)
            {
                if (!string.IsNullOrEmpty(headers[c]) && predicate(headers[c])) list.Add(c);
            }
            return list;
        }

        private static List<int> DistinctAppendCols(List<int> primary, List<int> secondary)
        {
            var res = new List<int>();
            foreach (int c in primary) if (c > 0 && !res.Contains(c)) res.Add(c);
            foreach (int c in secondary) if (c > 0 && !res.Contains(c)) res.Add(c);
            return res;
        }

        private static bool ContainsIgnoreCase(string text, string value)
        {
            return !string.IsNullOrEmpty(text) && text.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string GetCellStr(object[,] data, int r, int col)
        {
            if (col <= 0) return "";
            return ExcelHelper.SafeTrim(data[r, col]);
        }

        private static string GetFirstValidCellStr(object[,] data, int r, List<int> cols)
        {
            if (cols == null) return "";
            string firstNonEmpty = "";
            foreach (int c in cols)
            {
                string v = GetCellStr(data, r, c);
                if (!string.IsNullOrEmpty(v) && string.IsNullOrEmpty(firstNonEmpty)) firstNonEmpty = v;
                if (!ExcelHelper.IsEmptyOrPlaceholder(v)) return v;
            }
            return firstNonEmpty;
        }

        private static string FormatColList(List<int> cols)
        {
            if (cols == null || cols.Count == 0) return "未匹配!";
            return string.Join(",", cols.Select(c => "C" + c + "(" + ExcelHelper.ColumnIndexToLetter(c) + ")").ToArray());
        }

        private static int ParseBlowdownChannel(string devCode, string devName)
        {
            string s = ((devCode ?? "") + " " + (devName ?? "")).ToUpperInvariant();
            if (s.Contains("QUA11AA201")) return 1;
            if (s.Contains("QUA11AA202")) return 2;
            if (s.Contains("QUA11AA203")) return 3;
            if (s.Contains("QUA11AA204")) return 4;
            return 0;
        }

        private static Dictionary<int, int> BuildNuclideT0Map(string[] headers)
        {
            // 目标列 6..26 依次对应 I-131..Cs-138
            var patterns = new List<Tuple<int, Func<string, bool>>>
            {
                Tuple.Create<int, Func<string, bool>>(6,  h => h.Contains("T0") && !h.Contains("T0+") && h.Contains("I-131") && !h.Contains("SUM") && !h.Contains("当量")),
                Tuple.Create<int, Func<string, bool>>(7,  h => h.Contains("T0") && h.Contains("I-132")),
                Tuple.Create<int, Func<string, bool>>(8,  h => h.Contains("T0") && h.Contains("I-133")),
                Tuple.Create<int, Func<string, bool>>(9,  h => h.Contains("T0") && h.Contains("I-134")),
                Tuple.Create<int, Func<string, bool>>(10, h => h.Contains("T0") && h.Contains("I-135") && !h.Contains("SUM")),
                Tuple.Create<int, Func<string, bool>>(11, h => h.Contains("T0") && h.Contains("SUM")),
                Tuple.Create<int, Func<string, bool>>(12, h => h.Contains("T0") && h.Contains("当量")),
                Tuple.Create<int, Func<string, bool>>(13, h => h.Contains("T0") && h.Contains("总GAMMA")),
                Tuple.Create<int, Func<string, bool>>(14, h => h.Contains("T0") && h.Contains("Na-24")),
                Tuple.Create<int, Func<string, bool>>(15, h => h.Contains("T0") && h.Contains("K-42")),
                Tuple.Create<int, Func<string, bool>>(16, h => h.Contains("T0") && h.Contains("Ar-41")),
                Tuple.Create<int, Func<string, bool>>(17, h => h.Contains("T0") && h.IndexOf("Kr-85m", StringComparison.OrdinalIgnoreCase) >= 0),
                Tuple.Create<int, Func<string, bool>>(18, h => h.Contains("T0") && h.Contains("Kr-87")),
                Tuple.Create<int, Func<string, bool>>(19, h => h.Contains("T0") && h.Contains("Kr-88")),
                Tuple.Create<int, Func<string, bool>>(20, h => h.Contains("T0") && h.Contains("Xe-133")),
                Tuple.Create<int, Func<string, bool>>(21, h => h.Contains("T0") && h.Contains("Xe-135") && h.IndexOf("Xe-135m", StringComparison.OrdinalIgnoreCase) < 0),
                Tuple.Create<int, Func<string, bool>>(22, h => h.Contains("T0") && h.IndexOf("Xe-135m", StringComparison.OrdinalIgnoreCase) >= 0),
                Tuple.Create<int, Func<string, bool>>(23, h => h.Contains("T0") && h.Contains("Xe-138")),
                Tuple.Create<int, Func<string, bool>>(24, h => h.Contains("T0") && !h.Contains("T0+3") && h.Contains("Cs-134")),
                Tuple.Create<int, Func<string, bool>>(25, h => h.Contains("T0") && !h.Contains("T0+3") && h.Contains("Cs-137")),
                Tuple.Create<int, Func<string, bool>>(26, h => h.Contains("T0") && h.Contains("Cs-138"))
            };

            var map = new Dictionary<int, int>();
            foreach (var p in patterns)
            {
                int srcCol = FindCol(headers, p.Item2);
                if (srcCol > 0 && !map.ContainsKey(srcCol)) map[srcCol] = p.Item1;
            }
            return map;
        }

        private static Dictionary<int, int> BuildNuclideT0Plus3Map(string[] headers)
        {
            var patterns = new List<Tuple<int, Func<string, bool>>>
            {
                Tuple.Create<int, Func<string, bool>>(27, h => h.Contains("T0+3") && h.Contains("Cr-51")),
                Tuple.Create<int, Func<string, bool>>(28, h => h.Contains("T0+3") && h.Contains("Mn-54")),
                Tuple.Create<int, Func<string, bool>>(29, h => h.Contains("T0+3") && h.Contains("Fe-59")),
                Tuple.Create<int, Func<string, bool>>(30, h => h.Contains("T0+3") && h.Contains("Co-58")),
                Tuple.Create<int, Func<string, bool>>(31, h => h.Contains("T0+3") && h.Contains("Co-60")),
                Tuple.Create<int, Func<string, bool>>(32, h => h.Contains("T0+3") && h.Contains("Sb-122")),
                Tuple.Create<int, Func<string, bool>>(33, h => h.Contains("T0+3") && h.Contains("Sb-124")),
                Tuple.Create<int, Func<string, bool>>(34, h => h.Contains("T0+3") && h.IndexOf("Ag-110m", StringComparison.OrdinalIgnoreCase) >= 0),
                Tuple.Create<int, Func<string, bool>>(35, h => h.Contains("T0+3") && h.Contains("Zn-65")),
                Tuple.Create<int, Func<string, bool>>(36, h => h.Contains("T0+3") && h.Contains("Ru-106")),
                Tuple.Create<int, Func<string, bool>>(37, h => h.Contains("T0+3") && h.Contains("Sb-125")),
                Tuple.Create<int, Func<string, bool>>(38, h => h.Contains("T0+3") && h.Contains("Cs-134")),
                Tuple.Create<int, Func<string, bool>>(39, h => h.Contains("T0+3") && h.Contains("Cs-137"))
            };

            var map = new Dictionary<int, int>();
            foreach (var p in patterns)
            {
                int srcCol = FindCol(headers, p.Item2);
                if (srcCol > 0 && !map.ContainsKey(srcCol)) map[srcCol] = p.Item1;
            }
            return map;
        }

        #endregion

        #region 2. 目标附件1：1、2JAA放射性总碘趋势跟踪图.xlsx

        private TargetImportSummary ProcessTotalIodine(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords)
        {
            var summary = new TargetImportSummary { TargetName = "1、2JAA放射性总碘趋势跟踪图" };
            _log("--------------------------------------------------");
            _log("正在处理目标1：" + Path.GetFileName(config.TargetTotalIodinePath));

            if (!File.Exists(config.TargetTotalIodinePath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetTotalIodinePath);
                return summary;
            }

            string workPath = ExcelHelper.PrepareWorkingCopy(
                config.TargetTotalIodinePath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, false);

                for (int unit = 1; unit <= 2; unit++)
                {
                    dynamic ws = ExcelHelper.FindLastWorksheetContaining(wb, unit + "JAA");
                    if (ws == null)
                    {
                        _log("  [警告] 未找到 " + unit + "号机 对应工作表。");
                        continue;
                    }
                    string sheetName = Convert.ToString(ws.Name);

                    // 查找“平均值”所在行
                    int avgRow = -1;
                    int maxScan = Math.Max(60, (int)ws.UsedRange.Rows.Count + 5);
                    for (int r = 2; r <= maxScan; r++)
                    {
                        string c1 = ExcelHelper.SafeTrim(ws.Cells[r, 1].Value2);
                        if (c1 == "平均值") { avgRow = r; break; }
                    }
                    if (avgRow < 3)
                    {
                        _log("  [警告] 工作表 " + sheetName + " 中未找到“平均值”汇总行，跳过。");
                        continue;
                    }

                    int oldLastDataRow = avgRow - 1;
                    DateTime lastDate = DateTime.MinValue;
                    var existingKeys = new HashSet<string>();

                    for (int r = 2; r <= oldLastDataRow; r++)
                    {
                        DateTime dt;
                        if (ExcelHelper.TryParseDate(ws.Cells[r, 1].Value2, out dt))
                        {
                            if (dt > lastDate) lastDate = dt;
                            double v;
                            if (ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(ws.Cells[r, 2].Value2), true, out v))
                            {
                                existingKeys.Add(dt.ToString("yyyy-MM-dd") + "|" + Math.Round(v, 0));
                            }
                        }
                    }

                    // 筛选新增的 SUM(I-131~135) 记录
                    var candidates = jaaRecords
                        .Where(x => x.Unit == unit && !x.IsRetainSample && x.Nuclides.ContainsKey(11))
                        .Where(x => x.SampleDate > lastDate)
                        .OrderBy(x => x.SampleDateTime)
                        .ToList();

                    var toInsert = new List<JaaRecord>();
                    if (config.PreferFullPowerForTotalIodine)
                    {
                        foreach (var grp in candidates.GroupBy(x => x.SampleDate))
                        {
                            var fullPower = grp.Where(x => x.PowerPercent.HasValue && x.PowerPercent.Value >= 99.0).ToList();
                            if (fullPower.Count > 0)
                            {
                                toInsert.Add(fullPower.Last());
                            }
                            else
                            {
                                toInsert.Add(grp.Last());
                            }
                        }
                    }
                    else
                    {
                        toInsert.AddRange(candidates);
                    }

                    // 过滤有效数值并去重
                    var finalRows = new List<Tuple<JaaRecord, double>>();
                    foreach (var rec in toInsert)
                    {
                        double val;
                        if (!ExcelHelper.TryParseNumeric(rec.Nuclides[11], true, out val)) continue;
                        string key = rec.SampleDate.ToString("yyyy-MM-dd") + "|" + Math.Round(val, 0);
                        if (existingKeys.Contains(key))
                        {
                            summary.SkippedCount++;
                            continue;
                        }
                        existingKeys.Add(key);
                        finalRows.Add(Tuple.Create(rec, val));
                    }

                    if (finalRows.Count == 0)
                    {
                        _log(string.Format("  [{0}] 无晚于 {1:yyyy-MM-dd} 的新总碘数据。", sheetName, lastDate));
                        continue;
                    }

                    // 在 avgRow 之前插入行（Excel 自动下移平均值行与相对误差行）
                    int insertCount = finalRows.Count;
                    for (int k = 0; k < insertCount; k++)
                    {
                        ws.Rows[avgRow].Insert();
                    }

                    int newLastDataRow = oldLastDataRow + insertCount;
                    int newAvgRow = avgRow + insertCount;

                    // 复制样式并写入数据
                    string dateFormat = Convert.ToString(ws.Cells[oldLastDataRow, 1].NumberFormat);
                    for (int idx = 0; idx < insertCount; idx++)
                    {
                        int targetRow = oldLastDataRow + 1 + idx;
                        var rec = finalRows[idx].Item1;
                        double val = finalRows[idx].Item2;

                        ws.Range[ws.Cells[oldLastDataRow, 1], ws.Cells[oldLastDataRow, 8]].Copy();
                        ws.Range[ws.Cells[targetRow, 1], ws.Cells[targetRow, 8]].PasteSpecial(-4122); // xlPasteFormats

                        ws.Cells[targetRow, 1].Value2 = rec.SampleDate.ToOADate();
                        if (!string.IsNullOrEmpty(dateFormat)) ws.Cells[targetRow, 1].NumberFormat = dateFormat;

                        ws.Cells[targetRow, 2].Value2 = val;
                        ws.Cells[targetRow, 2].NumberFormat = "0.00E+00";

                        ws.Cells[targetRow, 3].Formula = "=$B$" + newAvgRow;
                        ws.Cells[targetRow, 4].Formula = "=C" + targetRow + "*1.1";
                        ws.Cells[targetRow, 5].Formula = "=C" + targetRow + "*0.9";
                        ws.Cells[targetRow, 6].Formula = "=C" + targetRow + "*1.2";
                        ws.Cells[targetRow, 7].Formula = "=C" + targetRow + "*0.8";

                        if (rec.PowerPercent.HasValue && rec.PowerPercent.Value < 99.0)
                        {
                            ws.Cells[targetRow, 8].Value2 = Math.Round(rec.PowerPercent.Value, 0) + "%功率";
                        }
                        else
                        {
                            ws.Cells[targetRow, 8].Value2 = "";
                        }

                        summary.AddedCount++;
                        _log(string.Format("  [{0}] 新增行 R{1}: {2:yyyy-MM-dd} | SUM={3:0.00E+00} | 功率={4}",
                            sheetName, targetRow, rec.SampleDate, val, rec.PowerRaw));
                    }

                    // 更新平均值公式与已有行 C 列引用
                    ws.Cells[newAvgRow, 2].Formula = string.Format("=AVERAGE(B2:B{0})", newLastDataRow);
                    for (int r = 2; r <= oldLastDataRow; r++)
                    {
                        ws.Cells[r, 3].Formula = "=$B$" + newAvgRow;
                    }

                    if (config.UpdateChartRanges)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, oldLastDataRow, newLastDataRow, _log);
                    }
                }

                excel.CutCopyMode = false;
                wb.Save();
                summary.Success = true;
                summary.Message = string.Format("新增 {0} 条，跳过 {1} 条", summary.AddedCount, summary.SkippedCount);
            }
            catch (Exception ex)
            {
                summary.Success = false;
                summary.Message = ex.Message;
                _log("  [错误] 处理总碘趋势图失败: " + ex.Message);
            }
            finally
            {
                ExcelHelper.SafeCloseWorkbook(wb, false);
            }
            return summary;
        }

        #endregion

        #region 3. 目标附件2：1、2号机一回路放化趋势跟踪.xls

        private TargetImportSummary ProcessRadiochem(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords)
        {
            var summary = new TargetImportSummary { TargetName = "1、2号机一回路放化趋势跟踪" };
            _log("--------------------------------------------------");
            _log("正在处理目标2：" + Path.GetFileName(config.TargetRadiochemPath));

            if (!File.Exists(config.TargetRadiochemPath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetRadiochemPath);
                return summary;
            }

            string workPath = ExcelHelper.PrepareWorkingCopy(
                config.TargetRadiochemPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, false);

                for (int unit = 1; unit <= 2; unit++)
                {
                    dynamic ws = ExcelHelper.FindLastWorksheetContaining(wb, unit + "JAA放化趋势");
                    if (ws == null)
                    {
                        _log("  [警告] 未找到 " + unit + "号机 放化趋势工作表。");
                        continue;
                    }
                    string sheetName = Convert.ToString(ws.Name);

                    int usedRows = (int)ws.UsedRange.Rows.Count;
                    int dataStartRow = 2;
                    if (ExcelHelper.SafeTrim(ws.Cells[2, 1].Value2) == "单位") dataStartRow = 3;

                    // 查找已有最后有效数据行，并构建去重键集合
                    int lastDataRow = dataStartRow - 1;
                    DateTime maxExistingDate = DateTime.MinValue;
                    var existingKeys = new HashSet<string>();

                    object[,] existingCols = (object[,])ws.Range[ws.Cells[1, 1], ws.Cells[Math.Max(usedRows, dataStartRow), 5]].Value2;
                    for (int r = dataStartRow; r <= usedRows; r++)
                    {
                        DateTime dt;
                        if (ExcelHelper.TryParseDate(existingCols[r, 1], out dt))
                        {
                            lastDataRow = r;
                            if (dt > maxExistingDate) maxExistingDate = dt;
                            TimeSpan ts;
                            string tsStr;
                            if (!ExcelHelper.TryParseTime(existingCols[r, 2], out ts, out tsStr)) tsStr = "00:00";
                            string pt = NormalizeSamplePoint(ExcelHelper.SafeTrim(existingCols[r, 3]));
                            existingKeys.Add(dt.ToString("yyyy-MM-dd") + "|" + tsStr + "|" + pt);
                        }
                    }

                    // 筛选该机组有放化核素数据的记录，且日期 >= maxExistingDate（支持补录同日后续保留样）
                    var candidates = jaaRecords
                        .Where(x => x.Unit == unit && x.Nuclides.Count > 0)
                        .Where(x => x.SampleDate >= maxExistingDate)
                        .OrderBy(x => x.SampleDate)
                        .ThenBy(x => x.SampleTime)
                        .ThenBy(x => x.Is3dRetain ? 0 : (x.Is24hRetain ? 1 : 2))
                        .ToList();

                    int writeRow = lastDataRow;
                    int addedForUnit = 0;

                    foreach (var rec in candidates)
                    {
                        string ptNorm = NormalizeSamplePoint(rec.DeviceName);
                        string key = rec.SampleDate.ToString("yyyy-MM-dd") + "|" + rec.SampleTimeStr + "|" + ptNorm;
                        if (existingKeys.Contains(key))
                        {
                            summary.SkippedCount++;
                            continue;
                        }
                        existingKeys.Add(key);
                        writeRow++;

                        // 复制上一行格式
                        if (lastDataRow >= dataStartRow)
                        {
                            ws.Range[ws.Cells[lastDataRow, 1], ws.Cells[lastDataRow, 39]].Copy();
                            ws.Range[ws.Cells[writeRow, 1], ws.Cells[writeRow, 39]].PasteSpecial(-4122);
                        }

                        ws.Cells[writeRow, 1].Value2 = rec.SampleDate.ToString("yyyy-MM-dd");
                        ws.Cells[writeRow, 2].Value2 = rec.SampleTimeStr;
                        ws.Cells[writeRow, 3].Value2 = rec.DeviceName;
                        ws.Cells[writeRow, 4].Value2 = rec.UnitMode;
                        if (rec.PowerPercent.HasValue)
                        {
                            ws.Cells[writeRow, 5].Value2 = rec.PowerPercent.Value / 100.0;
                            ws.Cells[writeRow, 5].NumberFormat = "0%";
                        }
                        else
                        {
                            ws.Cells[writeRow, 5].Value2 = rec.PowerRaw;
                        }

                        foreach (var kv in rec.Nuclides)
                        {
                            int targetCol = kv.Key;
                            string rawVal = kv.Value;
                            if (rawVal.StartsWith("<") || rawVal.StartsWith("＜"))
                            {
                                ws.Cells[writeRow, targetCol].Value2 = rawVal;
                            }
                            else
                            {
                                double numVal;
                                if (ExcelHelper.TryParseNumeric(rawVal, false, out numVal))
                                {
                                    ws.Cells[writeRow, targetCol].Value2 = numVal;
                                    ws.Cells[writeRow, targetCol].NumberFormat = "0.00E+00";
                                }
                                else
                                {
                                    ws.Cells[writeRow, targetCol].Value2 = rawVal;
                                }
                            }
                        }

                        addedForUnit++;
                        summary.AddedCount++;
                        _log(string.Format("  [{0}] 新增行 R{1}: {2:yyyy-MM-dd} {3} | {4} | 核素项={5}",
                            sheetName.Trim(), writeRow, rec.SampleDate, rec.SampleTimeStr, rec.DeviceName, rec.Nuclides.Count));
                    }

                    if (addedForUnit > 0 && config.UpdateChartRanges)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, lastDataRow, writeRow, _log);
                    }
                    else if (addedForUnit == 0)
                    {
                        _log(string.Format("  [{0}] 无新增放化记录（最新日期 {1:yyyy-MM-dd}）。", sheetName.Trim(), maxExistingDate));
                    }
                }

                excel.CutCopyMode = false;
                wb.Save();
                summary.Success = true;
                summary.Message = string.Format("新增 {0} 条，跳过 {1} 条", summary.AddedCount, summary.SkippedCount);
            }
            catch (Exception ex)
            {
                summary.Success = false;
                summary.Message = ex.Message;
                _log("  [错误] 处理一回路放化趋势跟踪失败: " + ex.Message);
            }
            finally
            {
                ExcelHelper.SafeCloseWorkbook(wb, false);
            }
            return summary;
        }

        private static string NormalizeSamplePoint(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("（", "(").Replace("）", ")").Replace(" ", "").Trim().ToUpperInvariant();
        }

        #endregion

        #region 4. 目标附件3：2026年一期排污水阳电导率和氯离子跟踪.xlsx

        private TargetImportSummary ProcessBlowdown(dynamic excel, ImportConfig config, List<LcqRecord> lcqRecords)
        {
            var summary = new TargetImportSummary { TargetName = "排污水阳电导率和氯离子跟踪" };
            _log("--------------------------------------------------");
            _log("正在处理目标3：" + Path.GetFileName(config.TargetBlowdownPath));

            if (!File.Exists(config.TargetBlowdownPath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetBlowdownPath);
                return summary;
            }
            if (lcqRecords.Count == 0)
            {
                summary.Success = true;
                summary.Message = "源文件中无 LCQ 排污水数据，已跳过";
                _log("  [提示] 源文件中未包含 LCQ 排污水数据，未修改此文件。");
                return summary;
            }

            string workPath = ExcelHelper.PrepareWorkingCopy(
                config.TargetBlowdownPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, false);

                // 若目标文件名包含年份（如 2026年 / 2027年），自动按年份过滤防止跨年混入
                int? fileYear = ExcelHelper.ExtractYearFromFileName(config.TargetBlowdownPath);
                var scopedLcq = lcqRecords;
                if (fileYear.HasValue)
                {
                    scopedLcq = lcqRecords.Where(x => x.SampleDate.Year == fileYear.Value).ToList();
                    int filteredOut = lcqRecords.Count - scopedLcq.Count;
                    if (filteredOut > 0)
                    {
                        _log(string.Format("  [年份过滤] 目标文件为 {0} 年台账：保留 {1} 条，跳过非 {0} 年记录 {2} 条。",
                            fileYear.Value, scopedLcq.Count, filteredOut));
                    }
                }

                // 按 (机组, 月份) 分组处理
                var monthGroups = scopedLcq.GroupBy(x => new { x.Unit, x.SampleDate.Month })
                                           .OrderBy(g => g.Key.Unit).ThenBy(g => g.Key.Month);

                foreach (var mg in monthGroups)
                {
                    string expectedSheet = string.Format("{0}#{1}月", mg.Key.Unit, mg.Key.Month);
                    dynamic ws = ExcelHelper.FindUnitMonthWorksheet(wb, mg.Key.Unit, mg.Key.Month);
                    if (ws == null)
                    {
                        _log("  [警告] 未找到工作表: " + expectedSheet);
                        continue;
                    }

                    // 建立 日(Day) -> 行号 映射（优先从 C12 解析，兜底 2 + Day）
                    var dayRowMap = new Dictionary<int, int>();
                    for (int r = 3; r <= 33; r++)
                    {
                        DateTime dt;
                        if (ExcelHelper.TryParseDate(ws.Cells[r, 12].Value2, out dt))
                        {
                            if (dt.Month == mg.Key.Month && !dayRowMap.ContainsKey(dt.Day))
                            {
                                dayRowMap[dt.Day] = r;
                            }
                        }
                    }

                    int sheetUpdatedDays = 0;
                    foreach (var dayGrp in mg.GroupBy(x => x.SampleDate.Day).OrderBy(g => g.Key))
                    {
                        int day = dayGrp.Key;
                        int row = dayRowMap.ContainsKey(day) ? dayRowMap[day] : (2 + day);
                        bool anyWrittenThisDay = false;

                        for (int ch = 1; ch <= 4; ch++)
                        {
                            var chRecs = dayGrp.Where(x => x.ChannelIndex == ch).OrderBy(x => x.SampleTime).ToList();
                            if (chRecs.Count == 0) continue;

                            int colCond = (ch - 1) * 3 + 1; // 1, 4, 7, 10
                            int colCl = colCond + 1;        // 2, 5, 8, 11

                            // 合并在线表与手工表 λH+
                            double condVal = 0;
                            bool hasCond = false;
                            foreach (var r in chRecs)
                            {
                                if (ExcelHelper.TryParseNumeric(r.CationCondOnline, true, out condVal))
                                {
                                    hasCond = true; break;
                                }
                            }
                            if (!hasCond)
                            {
                                foreach (var r in chRecs)
                                {
                                    if (ExcelHelper.TryParseNumeric(r.CationCondManual, true, out condVal))
                                    {
                                        hasCond = true; break;
                                    }
                                }
                            }

                            // 提取 Cl-（去掉 '<' 号写入数值）
                            double clVal = 0;
                            bool hasCl = false;
                            foreach (var r in chRecs)
                            {
                                if (ExcelHelper.TryParseNumeric(r.Cl, true, out clVal))
                                {
                                    hasCl = true; break;
                                }
                            }

                            // 仅在原单元格为空时写入（增量填充，不覆盖已有历史数据）
                            if (hasCond && ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, colCond].Value2)))
                            {
                                ws.Cells[row, colCond].Value2 = Math.Round(condVal, 2);
                                anyWrittenThisDay = true;
                            }
                            if (hasCl && ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, colCl].Value2)))
                            {
                                ws.Cells[row, colCl].Value2 = clVal;
                                anyWrittenThisDay = true;
                            }
                        }

                        if (anyWrittenThisDay)
                        {
                            sheetUpdatedDays++;
                            summary.AddedCount++;
                        }
                        else
                        {
                            summary.SkippedCount++;
                        }
                    }

                    if (sheetUpdatedDays > 0)
                    {
                        _log(string.Format("  [{0}] 新增/填充 {1} 天排污水数据。", expectedSheet, sheetUpdatedDays));
                    }
                }

                wb.Save();
                summary.Success = true;
                summary.Message = string.Format("填充 {0} 天，跳过已有 {1} 天", summary.AddedCount, summary.SkippedCount);
            }
            catch (Exception ex)
            {
                summary.Success = false;
                summary.Message = ex.Message;
                _log("  [错误] 处理排污水跟踪表失败: " + ex.Message);
            }
            finally
            {
                ExcelHelper.SafeCloseWorkbook(wb, false);
            }
            return summary;
        }

        #endregion

        #region 5. 目标附件4：2026年一期一回路控制指标及重要指标跟踪_.xlsx

        private TargetImportSummary ProcessPrimaryChem(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords)
        {
            var summary = new TargetImportSummary { TargetName = "一回路控制指标及重要指标跟踪" };
            _log("--------------------------------------------------");
            _log("正在处理目标4：" + Path.GetFileName(config.TargetPrimaryChemPath));

            if (!File.Exists(config.TargetPrimaryChemPath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetPrimaryChemPath);
                return summary;
            }
            if (jaaRecords.Count == 0)
            {
                summary.Success = true;
                summary.Message = "源文件中无 JAA 一回路数据，已跳过";
                _log("  [提示] 源文件中未包含 JAA 数据，未修改此文件。");
                return summary;
            }

            string workPath = ExcelHelper.PrepareWorkingCopy(
                config.TargetPrimaryChemPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, false);

                var allNormalRecs = jaaRecords.Where(x => !x.IsRetainSample).ToList();

                // 若目标文件名包含年份（如 2026年 / 2027年），自动按年份过滤防止跨年混入
                int? fileYear = ExcelHelper.ExtractYearFromFileName(config.TargetPrimaryChemPath);
                var normalRecs = allNormalRecs;
                if (fileYear.HasValue)
                {
                    normalRecs = allNormalRecs.Where(x => x.SampleDate.Year == fileYear.Value).ToList();
                    int filteredOut = allNormalRecs.Count - normalRecs.Count;
                    if (filteredOut > 0)
                    {
                        _log(string.Format("  [年份过滤] 目标文件为 {0} 年台账：保留 {1} 条，跳过非 {0} 年记录 {2} 条。",
                            fileYear.Value, normalRecs.Count, filteredOut));
                    }
                }
                if (normalRecs.Count == 0)
                {
                    summary.Success = true;
                    summary.Message = fileYear.HasValue ? string.Format("源文件中无 {0} 年 JAA 数据，已跳过", fileYear.Value) : "源文件中无 JAA 一回路数据，已跳过";
                    _log("  [提示] " + summary.Message);
                    return summary;
                }

                int latestScopedMonth = normalRecs.Max(x => x.SampleDate).Month;
                var monthGroups = normalRecs.GroupBy(x => new { x.Unit, x.SampleDate.Month })
                                            .OrderBy(g => g.Key.Unit).ThenBy(g => g.Key.Month);

                foreach (var mg in monthGroups)
                {
                    string expectedSheet = string.Format("{0}#{1}月", mg.Key.Unit, mg.Key.Month);
                    dynamic ws = ExcelHelper.FindUnitMonthWorksheet(wb, mg.Key.Unit, mg.Key.Month);
                    if (ws == null)
                    {
                        _log("  [警告] 未找到工作表: " + expectedSheet);
                        continue;
                    }

                    int leftAdded = 0, rightAdded = 0, rightUpdated = 0;

                    // --- A. 左侧区（A~F 列，每日 1 行：Cl-, F-, SO42-, 总碱金属, H3BO3） ---
                    foreach (var dayGrp in mg.GroupBy(x => x.SampleDate.Day).OrderBy(g => g.Key))
                    {
                        int day = dayGrp.Key;
                        int row = 2 + day; // R3 = 1日 .. R33 = 31日

                        // 优先选同时有总碱金属或阴离子的定时计划行
                        var dailyRec = dayGrp
                            .Where(x => !ExcelHelper.IsEmptyOrPlaceholder(x.TotalAlkali)
                                     || !ExcelHelper.IsEmptyOrPlaceholder(x.Cl)
                                     || !ExcelHelper.IsEmptyOrPlaceholder(x.F)
                                     || !ExcelHelper.IsEmptyOrPlaceholder(x.SO4))
                            .OrderByDescending(x => (x.TaskName ?? "").Contains("早班") ? 1 : 0)
                            .ThenBy(x => x.SampleTime)
                            .FirstOrDefault();

                        if (dailyRec == null) continue;

                        bool anyWritten = false;
                        anyWritten |= WriteNumericIfEmpty(ws, row, 2, dailyRec.Cl, true);
                        anyWritten |= WriteNumericIfEmpty(ws, row, 3, dailyRec.F, true);
                        anyWritten |= WriteNumericIfEmpty(ws, row, 4, dailyRec.SO4, true);
                        anyWritten |= WriteNumericIfEmpty(ws, row, 5, dailyRec.TotalAlkali, false);

                        // H3BO3 优先手工 C24，若空则兜底同日手工单
                        string h3bo3 = dailyRec.H3BO3Manual;
                        if (ExcelHelper.IsEmptyOrPlaceholder(h3bo3))
                        {
                            var alt = dayGrp.FirstOrDefault(x => !ExcelHelper.IsEmptyOrPlaceholder(x.H3BO3Manual));
                            if (alt != null) h3bo3 = alt.H3BO3Manual;
                        }
                        anyWritten |= WriteNumericIfEmpty(ws, row, 6, h3bo3, false);

                        if (anyWritten)
                        {
                            leftAdded++;
                            summary.AddedCount++;
                        }
                        else
                        {
                            summary.SkippedCount++;
                        }
                    }

                    // --- B. 右侧区（默认 H~J 列，自动按表头动态定位：取样日期, H2(在线表), NH3） ---
                    int colRightDate = 8, colRightH2 = 9, colRightNh3 = 10, rightDataStartRow = 3;
                    DetectPrimaryRightColumns(ws, out colRightDate, out colRightH2, out colRightNh3, out rightDataStartRow);

                    int targetYear = mg.Select(x => x.SampleDate.Year).OrderByDescending(y => y).FirstOrDefault();
                    int lastRightRow = rightDataStartRow - 1;
                    DateTime maxRightDate = DateTime.MinValue;
                    DateTime minRightDate = DateTime.MaxValue;
                    var existingEntries = new List<ExistingRightEntry>();
                    var existingCountByDate = new Dictionary<DateTime, int>();
                    var emptyRowsByDate = new Dictionary<DateTime, Queue<int>>();

                    int maxScanR = Math.Max(120, (int)ws.UsedRange.Rows.Count + 10);
                    object[,] rightBlock = (object[,])ws.Range[ws.Cells[1, colRightDate], ws.Cells[maxScanR, colRightNh3]].Value2;
                    int h2Offset = colRightH2 - colRightDate + 1;
                    int nh3Offset = colRightNh3 - colRightDate + 1;

                    for (int r = rightDataStartRow; r <= maxScanR; r++)
                    {
                        DateTime dt;
                        bool hasDate = ExcelHelper.TryParseDate(rightBlock[r, 1], out dt, targetYear);
                        double h2v = -1, nh3v = -1;
                        bool hasH2Cell = ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(rightBlock[r, h2Offset]), true, out h2v);
                        bool hasNh3Cell = ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(rightBlock[r, nh3Offset]), true, out nh3v);

                        if (!hasDate)
                        {
                            // 若日期缺失但已有数值，避免后续写入覆盖
                            if (hasH2Cell || hasNh3Cell) lastRightRow = Math.Max(lastRightRow, r);
                            continue;
                        }

                        // 若日期属于当年当月（或跨年误填但月份一致），标准化年份以便匹配
                        if (dt.Month == mg.Key.Month && dt.Year != targetYear && targetYear > 2000)
                        {
                            int safeDay = Math.Min(dt.Day, DateTime.DaysInMonth(targetYear, dt.Month));
                            dt = new DateTime(targetYear, dt.Month, safeDay);
                        }

                        if (!hasH2Cell && !hasNh3Cell)
                        {
                            // 记录所有带日期但尚未填数据的空槽行（支持预填多天/整月日期的模板）
                            if (dt.Month == mg.Key.Month)
                            {
                                if (!emptyRowsByDate.ContainsKey(dt)) emptyRowsByDate[dt] = new Queue<int>();
                                emptyRowsByDate[dt].Enqueue(r);
                            }
                            continue;
                        }

                        lastRightRow = Math.Max(lastRightRow, r);
                        if (dt.Month == mg.Key.Month)
                        {
                            if (dt > maxRightDate) maxRightDate = dt;
                            if (dt < minRightDate) minRightDate = dt;
                        }

                        var entry = new ExistingRightEntry
                        {
                            Row = r,
                            Date = dt,
                            HasH2 = hasH2Cell,
                            H2 = hasH2Cell ? Math.Round(h2v, 3) : -1,
                            HasNh3 = hasNh3Cell,
                            Nh3 = hasNh3Cell ? Math.Round(nh3v, 3) : -1
                        };
                        existingEntries.Add(entry);
                        if (!existingCountByDate.ContainsKey(dt)) existingCountByDate[dt] = 0;
                        existingCountByDate[dt]++;
                    }

                    // 筛选有 NH3 或有 H2(在线表) 的常规记录（不再丢弃仅含 H2(在线表) 的班次）
                    var rightCandidates = mg
                        .Where(x => !ExcelHelper.IsEmptyOrPlaceholder(x.NH3) || !ExcelHelper.IsEmptyOrPlaceholder(x.H2Online))
                        .OrderBy(x => x.SampleDateTime)
                        .ToList();

                    var manualH2Pool = normalRecs
                        .Where(x => x.Unit == mg.Key.Unit && !ExcelHelper.IsEmptyOrPlaceholder(x.H2Manual))
                        .ToList();

                    int writeRightRow = lastRightRow;
                    int skipOld = 0, skipDup = 0;

                    foreach (var rec in rightCandidates)
                    {
                        double nh3Val = 0;
                        bool hasNh3 = ExcelHelper.TryParseNumeric(rec.NH3, true, out nh3Val);

                        double h2Val = 0;
                        bool hasH2 = ExcelHelper.TryParseNumeric(rec.H2Online, true, out h2Val);
                        if (!hasH2)
                        {
                            hasH2 = ExcelHelper.TryParseNumeric(rec.H2Manual, true, out h2Val);
                        }
                        if (!hasH2)
                        {
                            // 在同机组 90 分钟内查找手工 H2 临时任务
                            var nearManual = manualH2Pool
                                .Where(m => Math.Abs((m.SampleDateTime - rec.SampleDateTime).TotalMinutes) <= 90)
                                .OrderBy(m => Math.Abs((m.SampleDateTime - rec.SampleDateTime).TotalMinutes))
                                .FirstOrDefault();
                            if (nearManual != null)
                            {
                                hasH2 = ExcelHelper.TryParseNumeric(nearManual.H2Manual, true, out h2Val);
                            }
                        }

                        if (!hasNh3 && !hasH2) continue;

                        double rH2 = hasH2 ? Math.Round(h2Val, 3) : -1;
                        double rNh3 = hasNh3 ? Math.Round(nh3Val, 3) : -1;

                        // 1) 精确匹配已有记录（日期差 <= 1 天以兼容 00:00 跨零点夜班归属前一天）
                        var exactDup = existingEntries.FirstOrDefault(e =>
                            Math.Abs((e.Date - rec.SampleDate).TotalDays) <= 1.0 &&
                            (!hasNh3 || (e.HasNh3 && Math.Abs(e.Nh3 - rNh3) < 0.005)) &&
                            (!hasH2 || (e.HasH2 && Math.Abs(e.H2 - rH2) < 0.005)) &&
                            ((hasNh3 && e.HasNh3) || (hasH2 && e.HasH2)));

                        if (exactDup != null)
                        {
                            // 若目标行只缺其中一列，就地补全！
                            bool patched = false;
                            if (hasH2 && !exactDup.HasH2)
                            {
                                ws.Cells[exactDup.Row, colRightH2].Value2 = h2Val;
                                exactDup.HasH2 = true; exactDup.H2 = rH2;
                                patched = true;
                            }
                            if (hasNh3 && !exactDup.HasNh3)
                            {
                                ws.Cells[exactDup.Row, colRightNh3].Value2 = nh3Val;
                                exactDup.HasNh3 = true; exactDup.Nh3 = rNh3;
                                patched = true;
                            }
                            exactDup.Matched = true;
                            if (patched) { rightUpdated++; summary.UpdatedCount++; }
                            else { skipDup++; summary.SkippedCount++; }
                            continue;
                        }

                        // 2) 检查同日（或跨零点前一日）是否存在“一列相同、另一列缺失”的可补全行
                        var partialMatch = existingEntries.FirstOrDefault(e =>
                            Math.Abs((e.Date - rec.SampleDate).TotalDays) <= 1.0 &&
                            ((hasNh3 && e.HasNh3 && Math.Abs(e.Nh3 - rNh3) < 0.005 && !e.HasH2 && hasH2) ||
                             (hasH2 && e.HasH2 && Math.Abs(e.H2 - rH2) < 0.005 && !e.HasNh3 && hasNh3)));

                        if (partialMatch != null)
                        {
                            if (hasH2 && !partialMatch.HasH2)
                            {
                                ws.Cells[partialMatch.Row, colRightH2].Value2 = h2Val;
                                partialMatch.HasH2 = true; partialMatch.H2 = rH2;
                            }
                            if (hasNh3 && !partialMatch.HasNh3)
                            {
                                ws.Cells[partialMatch.Row, colRightNh3].Value2 = nh3Val;
                                partialMatch.HasNh3 = true; partialMatch.Nh3 = rNh3;
                            }
                            partialMatch.Matched = true;
                            rightUpdated++; summary.UpdatedCount++;
                            continue;
                        }

                        // 3) 检查同日是否存在“另一列相同、但其中一列数值不同”的行（如手工抄错 8.99 vs 7.99）
                        int sameDayCount = existingCountByDate.ContainsKey(rec.SampleDate) ? existingCountByDate[rec.SampleDate] : 0;
                        if (sameDayCount > 0)
                        {
                            var conflictRow = existingEntries.FirstOrDefault(e =>
                                !e.Matched && e.Date == rec.SampleDate &&
                                ((hasH2 && e.HasH2 && Math.Abs(e.H2 - rH2) < 0.005 && hasNh3 && e.HasNh3 && Math.Abs(e.Nh3 - rNh3) >= 0.005) ||
                                 (hasNh3 && e.HasNh3 && Math.Abs(e.Nh3 - rNh3) < 0.005 && hasH2 && e.HasH2 && Math.Abs(e.H2 - rH2) >= 0.005)));

                            if (conflictRow != null && sameDayCount >= 3)
                            {
                                conflictRow.Matched = true;
                                if (config.OverwriteExistingPrimaryRightValues)
                                {
                                    if (hasH2) { ws.Cells[conflictRow.Row, colRightH2].Value2 = h2Val; conflictRow.H2 = rH2; }
                                    if (hasNh3) { ws.Cells[conflictRow.Row, colRightNh3].Value2 = nh3Val; conflictRow.Nh3 = rNh3; }
                                    rightUpdated++; summary.UpdatedCount++;
                                    _log(string.Format("  [{0}] 覆盖更新 R{1} ({2:yyyy.MM.dd}): H2={3}, NH3={4}",
                                        expectedSheet, conflictRow.Row, rec.SampleDate, hasH2 ? h2Val.ToString() : "-", hasNh3 ? nh3Val.ToString() : "-"));
                                }
                                else
                                {
                                    skipDup++; summary.SkippedCount++;
                                }
                                continue;
                            }
                        }

                        // 4) 若该日期存在预填日期但数值为空的槽位行，优先直接填入（无论是否早于 maxRightDate）
                        bool hasEmptySlot = emptyRowsByDate.ContainsKey(rec.SampleDate) && emptyRowsByDate[rec.SampleDate].Count > 0;
                        if (!hasEmptySlot && maxRightDate != DateTime.MinValue && rec.SampleDate < maxRightDate)
                        {
                            // 若该日已有记录，说明属于已录完的历史日期，跳过避免重复追加
                            if (sameDayCount > 0)
                            {
                                skipOld++; summary.SkippedCount++;
                                continue;
                            }
                            // 若该日完全没有记录，且属于已开始录入区间的漏录日（或跨零点 00:00 班次除外），允许补录
                            if (rec.SampleDate < minRightDate && rec.SampleDate.Day < minRightDate.Day)
                            {
                                // 可能是月初停机/大修无数据，但源表有就补录；如果是 00:00 跨零点且后一日无数据则照常补录
                            }
                        }

                        int targetRow;
                        if (hasEmptySlot)
                        {
                            targetRow = emptyRowsByDate[rec.SampleDate].Dequeue();
                            if (targetRow > writeRightRow) writeRightRow = targetRow;
                        }
                        else
                        {
                            writeRightRow = Math.Max(writeRightRow, lastRightRow) + 1;
                            targetRow = writeRightRow;
                        }

                        ws.Cells[targetRow, colRightDate].Value2 = rec.SampleDate.ToString("yyyy.MM.dd");
                        if (hasH2) ws.Cells[targetRow, colRightH2].Value2 = h2Val;
                        if (hasNh3) ws.Cells[targetRow, colRightNh3].Value2 = nh3Val;

                        existingEntries.Add(new ExistingRightEntry
                        {
                            Row = targetRow,
                            Date = rec.SampleDate,
                            HasH2 = hasH2,
                            H2 = rH2,
                            HasNh3 = hasNh3,
                            Nh3 = rNh3,
                            Matched = true
                        });
                        if (!existingCountByDate.ContainsKey(rec.SampleDate)) existingCountByDate[rec.SampleDate] = 0;
                        existingCountByDate[rec.SampleDate]++;
                        rightAdded++;
                        summary.AddedCount++;
                    }

                    if ((rightAdded > 0 || rightUpdated > 0) && config.UpdateChartRanges && lastRightRow >= rightDataStartRow && writeRightRow > lastRightRow)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, lastRightRow, writeRightRow, _log);
                    }

                    if (leftAdded > 0 || rightAdded > 0 || rightUpdated > 0)
                    {
                        _log(string.Format("  [{0}] 左侧常规指标新增 {1} 天，右侧({2}/{3}/{4}) H2/NH3 新增 {5} 条、补全/更新 {6} 条。",
                            expectedSheet, leftAdded,
                            ExcelHelper.ColumnIndexToLetter(colRightDate),
                            ExcelHelper.ColumnIndexToLetter(colRightH2),
                            ExcelHelper.ColumnIndexToLetter(colRightNh3),
                            rightAdded, rightUpdated));
                    }
                    else if (rightCandidates.Count > 0 && mg.Key.Month == latestScopedMonth)
                    {
                        _log(string.Format("  [{0}] 右侧({1}/{2}/{3}) 无新增/更新（源候选 {4} 条：重复跳过 {5}，已有历史日跳过 {6}，最新已有日期 {7}）。",
                            expectedSheet,
                            ExcelHelper.ColumnIndexToLetter(colRightDate),
                            ExcelHelper.ColumnIndexToLetter(colRightH2),
                            ExcelHelper.ColumnIndexToLetter(colRightNh3),
                            rightCandidates.Count, skipDup, skipOld,
                            maxRightDate == DateTime.MinValue ? "无" : maxRightDate.ToString("yyyy-MM-dd")));
                    }
                }

                wb.Save();
                summary.Success = true;
                summary.Message = string.Format("新增 {0} 项，更新/补全 {1} 项，跳过 {2} 项",
                    summary.AddedCount, summary.UpdatedCount, summary.SkippedCount);
            }
            catch (Exception ex)
            {
                summary.Success = false;
                summary.Message = ex.Message;
                _log("  [错误] 处理一回路控制指标表失败: " + ex.Message);
            }
            finally
            {
                ExcelHelper.SafeCloseWorkbook(wb, false);
            }
            return summary;
        }

        private static bool WriteNumericIfEmpty(dynamic ws, int row, int col, string rawValue, bool stripLessThan)
        {
            double val;
            if (!ExcelHelper.TryParseNumeric(rawValue, stripLessThan, out val)) return false;
            if (!ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, col].Value2))) return false;
            ws.Cells[row, col].Value2 = val;
            return true;
        }

        private class ExistingRightEntry
        {
            public int Row;
            public DateTime Date;
            public bool HasH2;
            public double H2;
            public bool HasNh3;
            public double Nh3;
            public bool Matched;
        }

        /// <summary>
        /// 在工作表前 3 行动态定位右侧“取样日期 | H2(在线表) | NH3”三列位置（默认兜底 8, 9, 10）
        /// </summary>
        private static void DetectPrimaryRightColumns(dynamic ws, out int colDate, out int colH2, out int colNh3, out int dataStartRow)
        {
            colDate = 8;
            colH2 = 9;
            colNh3 = 10;
            dataStartRow = 3;

            int maxCol = Math.Min(25, Math.Max(12, (int)ws.UsedRange.Columns.Count));
            for (int r = 1; r <= 3; r++)
            {
                int foundH2 = -1, foundNh3 = -1, foundDate = -1;
                for (int c = 1; c <= maxCol; c++)
                {
                    string h = ExcelHelper.NormalizeHeader(ws.Cells[r, c].Value2);
                    if (string.IsNullOrEmpty(h)) continue;
                    if (foundH2 < 0 && c >= 6 && ContainsIgnoreCase(h, "H2") && !ContainsIgnoreCase(h, "H3BO3"))
                    {
                        foundH2 = c;
                    }
                    else if (c >= 6 && ContainsIgnoreCase(h, "NH3"))
                    {
                        foundNh3 = c;
                    }
                }
                if (foundH2 > 1)
                {
                    // 在 foundH2 左侧寻找“取样日期”或“日期”
                    for (int c = foundH2 - 1; c >= Math.Max(1, foundH2 - 3); c--)
                    {
                        string h = ExcelHelper.NormalizeHeader(ws.Cells[r, c].Value2);
                        if (h.Contains("日期")) { foundDate = c; break; }
                    }
                    if (foundDate < 0) foundDate = foundH2 - 1;
                    if (foundNh3 < 0) foundNh3 = foundH2 + 1;

                    colDate = foundDate;
                    colH2 = foundH2;
                    colNh3 = foundNh3;
                    dataStartRow = r + 1;
                    // 若下一行为单位行（含 mg/L）或为空，再下移一行
                    string nextH2 = ExcelHelper.NormalizeHeader(ws.Cells[dataStartRow, colH2].Value2);
                    if (ContainsIgnoreCase(nextH2, "mg/L") || nextH2.Contains("单位"))
                    {
                        dataStartRow++;
                    }
                    return;
                }
            }
        }

        #endregion
    }
}
