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
                // JAA 特征列
                int colJaaNh3 = FindCol(headers, h => h.Contains("阳离子") && h.Contains("NH3"));
                if (colJaaNh3 < 0) colJaaNh3 = FindCol(headers, h => h.Contains("NH3") && h.Contains("mg/L"));
                int colJaaAlkali = FindCol(headers, h => h.Contains("阳离子") && h.Contains("总碱金属"));
                if (colJaaAlkali < 0) colJaaAlkali = FindCol(headers, h => h.Contains("总碱金属") && !h.Contains("区域"));
                int colJaaH2Manual = FindCol(headers, h => h.Contains("H2") && !h.Contains("在线表") && !h.Contains("H3BO3"));
                int colJaaH2Online = FindCol(headers, h => h.Contains("H2") && h.Contains("在线表"));
                int colJaaH3bo3Manual = FindCol(headers, h => h.Contains("H3BO3") && !h.Contains("在线表"));
                int colJaaH3bo3Online = FindCol(headers, h => h.Contains("H3BO3") && h.Contains("在线表"));
                int colJaaSo4 = FindCol(headers, h => h.Contains("SO42-") && !h.Contains("阴离子"));
                if (colJaaSo4 < 0) colJaaSo4 = FindCol(headers, h => h.Contains("SO42-"));
                int colJaaCl = FindCol(headers, h => h.Contains("Cl-") && !h.Contains("在线表") && !h.Contains("阴离子"));
                if (colJaaCl < 0) colJaaCl = FindCol(headers, h => h.Contains("Cl-") && !h.Contains("在线表"));
                int colJaaF = FindCol(headers, h => h.Contains("F-") && !h.Contains("阴离子"));
                if (colJaaF < 0) colJaaF = FindCol(headers, h => h.Contains("F-"));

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
                            NH3 = GetCellStr(data, r, colJaaNh3),
                            TotalAlkali = GetCellStr(data, r, colJaaAlkali),
                            H2Manual = GetCellStr(data, r, colJaaH2Manual),
                            H2Online = GetCellStr(data, r, colJaaH2Online),
                            H3BO3Manual = GetCellStr(data, r, colJaaH3bo3Manual),
                            H3BO3Online = GetCellStr(data, r, colJaaH3bo3Online),
                            SO4 = GetCellStr(data, r, colJaaSo4),
                            Cl = GetCellStr(data, r, colJaaCl),
                            F = GetCellStr(data, r, colJaaF)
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

        private static string GetCellStr(object[,] data, int r, int col)
        {
            if (col <= 0) return "";
            return ExcelHelper.SafeTrim(data[r, col]);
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

                // 按 (机组, 月份) 分组处理
                var monthGroups = lcqRecords.GroupBy(x => new { x.Unit, x.SampleDate.Month })
                                            .OrderBy(g => g.Key.Unit).ThenBy(g => g.Key.Month);

                foreach (var mg in monthGroups)
                {
                    string expectedSheet = string.Format("{0}#{1}月", mg.Key.Unit, mg.Key.Month);
                    dynamic ws = ExcelHelper.FindWorksheetByTrimmedName(wb, expectedSheet);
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

                var normalRecs = jaaRecords.Where(x => !x.IsRetainSample).ToList();
                var monthGroups = normalRecs.GroupBy(x => new { x.Unit, x.SampleDate.Month })
                                            .OrderBy(g => g.Key.Unit).ThenBy(g => g.Key.Month);

                foreach (var mg in monthGroups)
                {
                    string expectedSheet = string.Format("{0}#{1}月", mg.Key.Unit, mg.Key.Month);
                    dynamic ws = ExcelHelper.FindWorksheetByTrimmedName(wb, expectedSheet);
                    if (ws == null)
                    {
                        _log("  [警告] 未找到工作表: " + expectedSheet);
                        continue;
                    }

                    int leftAdded = 0, rightAdded = 0;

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

                    // --- B. 右侧区（H~J 列，每日约 3 次：日期, H2(在线表), NH3） ---
                    // 先读取已有右侧数据行
                    int lastRightRow = 2;
                    int lastEmptyDateRow = -1;
                    DateTime lastEmptyDate = DateTime.MinValue;
                    DateTime maxRightDate = DateTime.MinValue;
                    var existingRightList = new List<Tuple<DateTime, double, double>>();
                    var existingCountByDate = new Dictionary<DateTime, int>();

                    int maxScanR = Math.Max(110, (int)ws.UsedRange.Rows.Count + 5);
                    for (int r = 3; r <= maxScanR; r++)
                    {
                        DateTime dt;
                        if (ExcelHelper.TryParseDate(ws.Cells[r, 8].Value2, out dt))
                        {
                            double h2v = -1, nh3v = -1;
                            bool hasH2Cell = ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(ws.Cells[r, 9].Value2), true, out h2v);
                            bool hasNh3Cell = ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(ws.Cells[r, 10].Value2), true, out nh3v);

                            if (!hasH2Cell && !hasNh3Cell)
                            {
                                // 记录带日期但尚未填数据的空槽行（如 2#11月 R89）
                                lastEmptyDateRow = r;
                                lastEmptyDate = dt;
                                continue;
                            }

                            lastRightRow = r;
                            if (dt > maxRightDate) maxRightDate = dt;
                            existingRightList.Add(Tuple.Create(dt, hasH2Cell ? Math.Round(h2v, 3) : -1, hasNh3Cell ? Math.Round(nh3v, 3) : -1));
                            if (!existingCountByDate.ContainsKey(dt)) existingCountByDate[dt] = 0;
                            existingCountByDate[dt]++;
                        }
                    }

                    // 筛选有 NH3 的固定班次记录（同时处理 H2 在线表为 '/' 时匹配同班次手工 H2）
                    var nh3Recs = mg
                        .Where(x => !ExcelHelper.IsEmptyOrPlaceholder(x.NH3))
                        .OrderBy(x => x.SampleDateTime)
                        .ToList();

                    var manualH2Pool = normalRecs
                        .Where(x => x.Unit == mg.Key.Unit && !ExcelHelper.IsEmptyOrPlaceholder(x.H2Manual))
                        .ToList();

                    int writeRightRow = lastRightRow;
                    foreach (var rec in nh3Recs)
                    {
                        double nh3Val;
                        if (!ExcelHelper.TryParseNumeric(rec.NH3, true, out nh3Val)) continue;

                        double h2Val = 0;
                        bool hasH2 = ExcelHelper.TryParseNumeric(rec.H2Online, true, out h2Val);
                        if (!hasH2)
                        {
                            hasH2 = ExcelHelper.TryParseNumeric(rec.H2Manual, true, out h2Val);
                        }
                        if (!hasH2)
                        {
                            // 在同机组 60 分钟内查找手工 H2 临时任务
                            var nearManual = manualH2Pool
                                .Where(m => Math.Abs((m.SampleDateTime - rec.SampleDateTime).TotalMinutes) <= 60)
                                .OrderBy(m => Math.Abs((m.SampleDateTime - rec.SampleDateTime).TotalMinutes))
                                .FirstOrDefault();
                            if (nearManual != null)
                            {
                                hasH2 = ExcelHelper.TryParseNumeric(nearManual.H2Manual, true, out h2Val);
                            }
                        }

                        // 如果日期早于已有最大日期，跳过（不回插历史月份中间）
                        if (rec.SampleDate < maxRightDate)
                        {
                            summary.SkippedCount++;
                            continue;
                        }

                        // 若该日已录满 3 班（早/中/夜），跳过（避免因历史手工抄错小数位造成重复追加）
                        if (rec.SampleDate == maxRightDate && existingCountByDate.ContainsKey(rec.SampleDate) && existingCountByDate[rec.SampleDate] >= 3)
                        {
                            summary.SkippedCount++;
                            continue;
                        }

                        // 去重检查：若已有记录中存在日期差 <= 1 天且 (H2, NH3) 相同的记录（兼容 00:00 跨零点夜班归属前一天）
                        double rH2 = hasH2 ? Math.Round(h2Val, 3) : -1;
                        double rNh3 = Math.Round(nh3Val, 3);
                        bool isDup = existingRightList.Any(e =>
                            Math.Abs((e.Item1 - rec.SampleDate).TotalDays) <= 1.0 &&
                            Math.Abs(e.Item3 - rNh3) < 0.005 &&
                            (!hasH2 || Math.Abs(e.Item2 - rH2) < 0.005));

                        if (isDup)
                        {
                            summary.SkippedCount++;
                            continue;
                        }

                        // 若存在同日期的空槽行，优先复用该行
                        if (lastEmptyDateRow > 0 && lastEmptyDate == rec.SampleDate)
                        {
                            writeRightRow = lastEmptyDateRow;
                            lastEmptyDateRow = -1;
                        }
                        else
                        {
                            writeRightRow = Math.Max(writeRightRow, lastRightRow) + 1;
                        }

                        ws.Cells[writeRightRow, 8].Value2 = rec.SampleDate.ToString("yyyy.MM.dd");
                        if (hasH2) ws.Cells[writeRightRow, 9].Value2 = h2Val;
                        ws.Cells[writeRightRow, 10].Value2 = nh3Val;

                        existingRightList.Add(Tuple.Create(rec.SampleDate, rH2, rNh3));
                        if (!existingCountByDate.ContainsKey(rec.SampleDate)) existingCountByDate[rec.SampleDate] = 0;
                        existingCountByDate[rec.SampleDate]++;
                        rightAdded++;
                        summary.AddedCount++;
                    }

                    if (rightAdded > 0 && config.UpdateChartRanges && lastRightRow >= 3)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, lastRightRow, writeRightRow, _log);
                    }

                    if (leftAdded > 0 || rightAdded > 0)
                    {
                        _log(string.Format("  [{0}] 左侧常规指标新增 {1} 天，右侧 H2/NH3 新增 {2} 条。",
                            expectedSheet, leftAdded, rightAdded));
                    }
                }

                wb.Save();
                summary.Success = true;
                summary.Message = string.Format("新增 {0} 项，跳过已有 {1} 项", summary.AddedCount, summary.SkippedCount);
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

        #endregion
    }
}
