using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace NPPChemDataImporter
{
    /// <summary>
    /// 核心数据解析、预览校验、四台账自动导入与回读验证引擎
    /// </summary>
    public class ImportEngine
    {
        private readonly Action<string> _log;
        private readonly Action<int> _progress;

        private static readonly Dictionary<int, string> NuclideColumnNames = new Dictionary<int, string>
        {
            { 6,  "I-131" },
            { 7,  "I-132" },
            { 8,  "I-133" },
            { 9,  "I-134" },
            { 10, "I-135" },
            { 11, "SUM(I-131~135)" },
            { 12, "I131当量活度" },
            { 13, "总GAMMA" },
            { 14, "Na-24" },
            { 15, "K-42" },
            { 16, "Ar-41" },
            { 17, "Kr-85M" },
            { 18, "Kr-87" },
            { 19, "Kr-88" },
            { 20, "Xe-133" },
            { 21, "Xe-135" },
            { 22, "Xe-135m" },
            { 23, "Xe-138" },
            { 24, "Cs-134(T0)" },
            { 25, "Cs-137(T0)" },
            { 26, "Cs-138" },
            { 27, "Cr-51" },
            { 28, "Mn-54" },
            { 29, "Fe-59" },
            { 30, "Co-58" },
            { 31, "Co-60" },
            { 32, "Sb-122" },
            { 33, "Sb-124" },
            { 34, "Ag-110M" },
            { 35, "Zn-65" },
            { 36, "Ru-106" },
            { 37, "Sb-125" },
            { 38, "Cs-134(T0+3)" },
            { 39, "Cs-137(T0+3)" }
        };

        public ImportEngine(Action<string> log, Action<int> progress)
        {
            _log = log ?? (s => { });
            _progress = progress ?? (p => { });
        }

        /// <summary>
        /// 正式执行导入（向后兼容接口）
        /// </summary>
        public List<TargetImportSummary> Execute(ImportConfig config)
        {
            List<PreviewItem> unused;
            return RunPipeline(config, false, out unused);
        }

        /// <summary>
        /// 正式执行导入并捕获写入项列表（供步骤4执行导入前后回读校验）
        /// </summary>
        public List<TargetImportSummary> ExecuteWithCapture(ImportConfig config, out List<PreviewItem> executedItems)
        {
            return RunPipeline(config, false, out executedItems);
        }

        /// <summary>
        /// 只读模式生成数据预览与异常校验清单（不修改任何文件）
        /// </summary>
        public PreviewResult BuildPreview(ImportConfig config)
        {
            var result = new PreviewResult();
            if (config.SourceFiles == null || config.SourceFiles.Count == 0)
            {
                throw new InvalidOperationException("请至少选择一个“默认导出结果”源文件。");
            }

            dynamic excel = null;
            try
            {
                _log("正在启动后台 Microsoft Excel 引擎（只读预览模式）...");
                _progress(5);
                excel = ExcelHelper.CreateExcelApp();

                var jaaRecords = new List<JaaRecord>();
                var lcqRecords = new List<LcqRecord>();
                LoadAllSources(excel, config, jaaRecords, lcqRecords);
                result.JaaTotal = jaaRecords.Count;
                result.LcqTotal = lcqRecords.Count;

                var previewItems = new List<PreviewItem>();
                RunTargets(excel, config, jaaRecords, lcqRecords, true, previewItems, result.Summaries);
                result.Items = previewItems;

                _progress(100);
                _log("只读预览与校验生成完毕。");
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return result;
        }

        /// <summary>
        /// 检查单个源文件摘要（供步骤1调用）
        /// </summary>
        public SourceInfo InspectSource(string filePath)
        {
            var list = InspectSources(new[] { filePath });
            return list.Count > 0 ? list[0] : null;
        }

        /// <summary>
        /// 批量检查多个源文件摘要（复用单个 Excel 实例，显著提速）
        /// </summary>
        public List<SourceInfo> InspectSources(IEnumerable<string> filePaths)
        {
            var results = new List<SourceInfo>();
            var paths = (filePaths ?? new string[0]).ToList();
            if (paths.Count == 0) return results;

            dynamic excel = null;
            try
            {
                excel = ExcelHelper.CreateExcelApp();
                var emptyCfg = new ImportConfig();
                foreach (var path in paths)
                {
                    var info = new SourceInfo
                    {
                        FilePath = path,
                        FileName = Path.GetFileName(path)
                    };
                    if (!File.Exists(path))
                    {
                        info.SystemTypes = "-";
                        info.Status = "文件不存在";
                        info.ErrorMessage = "找不到指定文件";
                        results.Add(info);
                        continue;
                    }

                    try
                    {
                        var jaa = new List<JaaRecord>();
                        var lcq = new List<LcqRecord>();
                        LoadSourceWorkbook(excel, path, emptyCfg, jaa, lcq, true);

                        info.JaaCount = jaa.Count;
                        info.LcqCount = lcq.Count;
                        info.RecordCount = jaa.Count + lcq.Count;

                        if (jaa.Count > 0 && lcq.Count > 0) info.SystemTypes = "混合(JAA+LCQ)";
                        else if (jaa.Count > 0) info.SystemTypes = "JAA(一回路)";
                        else if (lcq.Count > 0) info.SystemTypes = "LCQ(排污水)";
                        else info.SystemTypes = "未识别";

                        var allDates = new List<DateTime>();
                        var unitSet = new HashSet<int>();
                        foreach (var r in jaa) { allDates.Add(r.SampleDate); unitSet.Add(r.Unit); }
                        foreach (var r in lcq) { allDates.Add(r.SampleDate); unitSet.Add(r.Unit); }

                        if (allDates.Count > 0)
                        {
                            info.MinDate = allDates.Min();
                            info.MaxDate = allDates.Max();
                        }
                        if (unitSet.Count > 0)
                        {
                            info.Units = string.Join(" / ", unitSet.OrderBy(u => u).Select(u => u + "#").ToArray());
                        }
                        else
                        {
                            info.Units = "-";
                        }

                        info.Status = info.RecordCount > 0 ? "就绪" : "无有效记录";
                    }
                    catch (Exception ex)
                    {
                        info.SystemTypes = "读取异常";
                        info.Status = "读取失败";
                        info.ErrorMessage = ex.Message;
                    }
                    results.Add(info);
                }
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return results;
        }

        /// <summary>
        /// 批量检查四个目标台账文件的存在状态、识别年份及最新寿期工作表名（供步骤2卡片展示）
        /// </summary>
        public Dictionary<int, TargetInspectInfo> InspectTargets(string t1, string t2, string t3, string t4)
        {
            var dict = new Dictionary<int, TargetInspectInfo>();
            var pairs = new[]
            {
                Tuple.Create(1, t1),
                Tuple.Create(2, t2),
                Tuple.Create(3, t3),
                Tuple.Create(4, t4)
            };

            bool anyExists = pairs.Any(p => !string.IsNullOrWhiteSpace(p.Item2) && File.Exists(p.Item2));
            dynamic excel = null;
            try
            {
                if (anyExists) excel = ExcelHelper.CreateExcelApp();

                foreach (var p in pairs)
                {
                    int key = p.Item1;
                    string path = (p.Item2 ?? "").Trim();
                    var info = new TargetInspectInfo
                    {
                        FilePath = path,
                        Exists = !string.IsNullOrWhiteSpace(path) && File.Exists(path),
                        FileYear = ExcelHelper.ExtractYearFromFileName(path),
                        LatestSheets = "-"
                    };

                    if (info.Exists && excel != null)
                    {
                        dynamic wb = null;
                        try
                        {
                            wb = ExcelHelper.OpenWorkbookReadOnly(excel, path);
                            if (key == 1)
                            {
                                dynamic ws1 = ExcelHelper.FindLastWorksheetContaining(wb, "1JAA");
                                dynamic ws2 = ExcelHelper.FindLastWorksheetContaining(wb, "2JAA");
                                var names = new List<string>();
                                if (ws1 != null) names.Add((Convert.ToString(ws1.Name) ?? "").Trim());
                                if (ws2 != null) names.Add((Convert.ToString(ws2.Name) ?? "").Trim());
                                info.LatestSheets = names.Count > 0 ? string.Join(" | ", names.ToArray()) : "未找到 JAA 工作表";
                            }
                            else if (key == 2)
                            {
                                dynamic ws1 = ExcelHelper.FindLastWorksheetContaining(wb, "1JAA放化趋势");
                                dynamic ws2 = ExcelHelper.FindLastWorksheetContaining(wb, "2JAA放化趋势");
                                var names = new List<string>();
                                if (ws1 != null) names.Add((Convert.ToString(ws1.Name) ?? "").Trim());
                                if (ws2 != null) names.Add((Convert.ToString(ws2.Name) ?? "").Trim());
                                info.LatestSheets = names.Count > 0 ? string.Join(" | ", names.ToArray()) : "未找到放化趋势工作表";
                            }
                            else
                            {
                                int wsCount = (int)wb.Worksheets.Count;
                                int latestMonth = 0;
                                for (int m = 12; m >= 1; m--)
                                {
                                    if (ExcelHelper.FindUnitMonthWorksheet(wb, 1, m) != null ||
                                        ExcelHelper.FindUnitMonthWorksheet(wb, 2, m) != null)
                                    {
                                        latestMonth = m;
                                        break;
                                    }
                                }
                                info.LatestSheets = latestMonth > 0
                                    ? string.Format("共 {0} 张表（含 1~{1}月）", wsCount, latestMonth)
                                    : string.Format("共 {0} 张表", wsCount);
                            }
                        }
                        catch (Exception ex)
                        {
                            info.ErrorMessage = ex.Message;
                            info.LatestSheets = "读取工作表失败";
                        }
                        finally
                        {
                            ExcelHelper.SafeCloseWorkbook(wb, false);
                        }
                    }
                    dict[key] = info;
                }
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return dict;
        }

        /// <summary>
        /// 导入完成后，重新只读读取输出文件对应单元格，与 PreviewItem 逐格比对校验
        /// </summary>
        public VerifySummary VerifyWrittenResults(List<TargetImportSummary> summaries, List<PreviewItem> previewItems)
        {
            var verify = new VerifySummary();
            if (summaries == null || previewItems == null) return verify;

            var checkItems = previewItems
                .Where(x => x.Action != PreviewAction.Skip && x.Row > 0 && x.Column > 0)
                .ToList();
            if (checkItems.Count == 0) return verify;

            var pathByKey = new Dictionary<int, string>();
            foreach (var s in summaries)
            {
                if (s.Success && !string.IsNullOrWhiteSpace(s.OutputPath) && File.Exists(s.OutputPath))
                {
                    pathByKey[s.TargetKey] = s.OutputPath;
                }
            }

            dynamic excel = null;
            try
            {
                excel = ExcelHelper.CreateExcelApp();
                foreach (var targetGroup in checkItems.GroupBy(x => x.TargetKey))
                {
                    if (!pathByKey.ContainsKey(targetGroup.Key))
                    {
                        foreach (var it in targetGroup)
                        {
                            it.ActualValue = "(文件未输出)";
                            it.VerifyStatus = "不一致";
                            verify.TotalChecked++;
                            verify.MismatchCount++;
                        }
                        continue;
                    }

                    string outPath = pathByKey[targetGroup.Key];
                    dynamic wb = null;
                    try
                    {
                        wb = ExcelHelper.OpenWorkbookReadOnly(excel, outPath);
                        foreach (var sheetGroup in targetGroup.GroupBy(x => x.Sheet))
                        {
                            dynamic ws = FindWorksheetExactOrTrimmed(wb, sheetGroup.Key);
                            foreach (var it in sheetGroup)
                            {
                                verify.TotalChecked++;
                                if (ws == null)
                                {
                                    it.ActualValue = "(工作表缺失)";
                                    it.VerifyStatus = "不一致";
                                    verify.MismatchCount++;
                                    continue;
                                }

                                object rawVal = ws.Cells[it.Row, it.Column].Value2;
                                string textVal = ExcelHelper.SafeTrim(ws.Cells[it.Row, it.Column].Text);
                                string rawStr = ExcelHelper.SafeTrim(rawVal);
                                it.ActualValue = !string.IsNullOrEmpty(textVal) && !textVal.StartsWith("#") ? textVal : rawStr;

                                bool matched = CompareWrittenCell(it.ExpectedRawValue, it.NewValue, rawVal, textVal);
                                if (matched)
                                {
                                    it.VerifyStatus = "通过";
                                    verify.PassedCount++;
                                }
                                else
                                {
                                    it.VerifyStatus = "不一致";
                                    verify.MismatchCount++;
                                }
                            }
                        }
                    }
                    finally
                    {
                        ExcelHelper.SafeCloseWorkbook(wb, false);
                    }
                }
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return verify;
        }

        private static dynamic FindWorksheetExactOrTrimmed(dynamic wb, string sheetName)
        {
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic ws = wb.Worksheets.Item(i);
                string n = Convert.ToString(ws.Name) ?? "";
                if (string.Equals(n, sheetName, StringComparison.Ordinal)) return ws;
            }
            return ExcelHelper.FindWorksheetByTrimmedName(wb, sheetName);
        }

        private static bool CompareWrittenCell(object expectedRaw, string expectedDisplay, object actualRaw, string actualText)
        {
            if (expectedRaw is double)
            {
                double expNum = (double)expectedRaw;
                double actNum;
                if (actualRaw is double || actualRaw is float || actualRaw is int || actualRaw is long)
                {
                    actNum = Convert.ToDouble(actualRaw);
                    double tol = Math.Max(1e-4, Math.Abs(expNum) * 1e-3);
                    return Math.Abs(actNum - expNum) <= tol;
                }
                if (ExcelHelper.TryParseNumeric(ExcelHelper.SafeTrim(actualRaw), false, out actNum) ||
                    ExcelHelper.TryParseNumeric(actualText, false, out actNum))
                {
                    double tol = Math.Max(1e-4, Math.Abs(expNum) * 1e-3);
                    return Math.Abs(actNum - expNum) <= tol;
                }
                return false;
            }

            string expStr = (expectedRaw != null ? Convert.ToString(expectedRaw) : expectedDisplay) ?? "";
            expStr = expStr.Trim();
            string actRawStr = ExcelHelper.SafeTrim(actualRaw);
            string actTxtStr = (actualText ?? "").Trim();

            if (string.Equals(expStr, actRawStr, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(expStr, actTxtStr, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            // 兼容日期字符串被 Excel 存储为序列号
            DateTime dExp, dAct;
            if (ExcelHelper.TryParseDate(expStr, out dExp) &&
                (ExcelHelper.TryParseDate(actualRaw, out dAct) || ExcelHelper.TryParseDate(actTxtStr, out dAct)))
            {
                return dExp.Date == dAct.Date;
            }
            return false;
        }

        private List<TargetImportSummary> RunPipeline(ImportConfig config, bool dryRun, out List<PreviewItem> capturedItems)
        {
            var results = new List<TargetImportSummary>();
            capturedItems = new List<PreviewItem>();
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
                LoadAllSources(excel, config, jaaRecords, lcqRecords);

                RunTargets(excel, config, jaaRecords, lcqRecords, dryRun, capturedItems, results);

                _progress(100);
                _log("全部导入任务执行完毕！");
            }
            finally
            {
                ExcelHelper.SafeQuitExcel(excel);
            }
            return results;
        }

        private void LoadAllSources(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords, List<LcqRecord> lcqRecords)
        {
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
                LoadSourceWorkbook(excel, src, config, jaaRecords, lcqRecords, false);
                _progress(5 + (int)(25.0 * (i + 1) / srcCount));
            }

            _log(string.Format("源文件解析完成：共提取 JAA(一回路) 记录 {0} 条，LCQ(排污水) 记录 {1} 条。",
                jaaRecords.Count, lcqRecords.Count));
        }

        private void RunTargets(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords, List<LcqRecord> lcqRecords,
            bool dryRun, List<PreviewItem> previewItems, List<TargetImportSummary> results)
        {
            if (config.EnableTotalIodine && !string.IsNullOrWhiteSpace(config.TargetTotalIodinePath))
            {
                _progress(35);
                results.Add(ProcessTotalIodine(excel, config, jaaRecords, dryRun, previewItems));
            }

            if (config.EnableRadiochem && !string.IsNullOrWhiteSpace(config.TargetRadiochemPath))
            {
                _progress(52);
                results.Add(ProcessRadiochem(excel, config, jaaRecords, dryRun, previewItems));
            }

            if (config.EnableBlowdown && !string.IsNullOrWhiteSpace(config.TargetBlowdownPath))
            {
                _progress(70);
                results.Add(ProcessBlowdown(excel, config, lcqRecords, dryRun, previewItems));
            }

            if (config.EnablePrimaryChem && !string.IsNullOrWhiteSpace(config.TargetPrimaryChemPath))
            {
                _progress(86);
                results.Add(ProcessPrimaryChem(excel, config, jaaRecords, dryRun, previewItems));
            }
        }

        #region 1. 源文件解析

        private void LoadSourceWorkbook(dynamic excel, string path, ImportConfig config,
            List<JaaRecord> jaaList, List<LcqRecord> lcqList, bool silent)
        {
            dynamic wb = null;
            try
            {
                wb = ExcelHelper.OpenWorkbookReadOnly(excel, path);
                dynamic ws = wb.Worksheets.Item(1);
                dynamic used = ws.UsedRange;
                int rows = (int)used.Rows.Count;
                int cols = (int)used.Columns.Count;
                if (rows < 3 || cols < 10)
                {
                    if (!silent) _log("  [警告] 表格行列数过少，跳过此文件。");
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

                // JAA 特征列（多列匹配，自动兼容新旧重复列、独立 NH3/总碱金属/阴离子列、下标及全角括号）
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
                        if (ch == 0) continue;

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

                if (!silent)
                {
                    _log(string.Format("  提取成功：JAA {0} 条，LCQ {1} 条。", jaaAdded, lcqAdded));
                    if (jaaAdded > 0)
                    {
                        _log(string.Format("  [列映射] NH3={0} | H2(在线表)={1} | H2(手工)={2}",
                            FormatColList(colsJaaNh3), FormatColList(colsJaaH2Online), FormatColList(colsJaaH2Manual)));
                    }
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

        private static void RecordPreview(List<PreviewItem> items, int targetKey, string targetName,
            string sheet, int row, int col, string colName, PreviewAction action,
            string oldVal, string newVal, object expectedRaw, DateTime sampleDate, int unit,
            string reason, string metricType, double? numericValue)
        {
            if (items == null) return;
            bool abnormal = false;
            string finalReason = reason ?? "";
            if (action != PreviewAction.Skip && numericValue.HasValue && !string.IsNullOrEmpty(metricType))
            {
                string warn;
                if (ValidationRules.CheckAbnormal(metricType, numericValue.Value, out warn))
                {
                    abnormal = true;
                    finalReason = string.IsNullOrEmpty(finalReason) ? warn : (finalReason + "；" + warn);
                }
            }
            items.Add(new PreviewItem
            {
                TargetKey = targetKey,
                Target = targetName,
                Sheet = sheet,
                Row = row,
                Column = col,
                ColumnName = colName,
                Action = action,
                OldValue = oldVal ?? "",
                NewValue = newVal ?? "",
                ExpectedRawValue = expectedRaw,
                ActualValue = "",
                VerifyStatus = "",
                SampleDate = sampleDate,
                Unit = unit,
                Reason = finalReason,
                IsAbnormal = abnormal
            });
        }

        #endregion

        #region 2. 目标附件1：1、2JAA放射性总碘趋势跟踪图.xlsx

        private TargetImportSummary ProcessTotalIodine(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords,
            bool dryRun, List<PreviewItem> previewItems)
        {
            const int targetKey = 1;
            const string targetName = "1、2JAA放射性总碘趋势跟踪图";
            var summary = new TargetImportSummary { TargetKey = targetKey, TargetName = targetName };
            _log("--------------------------------------------------");
            _log((dryRun ? "正在预览目标1：" : "正在处理目标1：") + Path.GetFileName(config.TargetTotalIodinePath));

            if (!File.Exists(config.TargetTotalIodinePath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetTotalIodinePath);
                return summary;
            }

            string workPath = dryRun
                ? config.TargetTotalIodinePath
                : ExcelHelper.PrepareWorkingCopy(config.TargetTotalIodinePath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, dryRun);

                for (int unit = 1; unit <= 2; unit++)
                {
                    dynamic ws = ExcelHelper.FindLastWorksheetContaining(wb, unit + "JAA");
                    if (ws == null)
                    {
                        _log("  [警告] 未找到 " + unit + "号机 对应工作表。");
                        continue;
                    }
                    string sheetName = Convert.ToString(ws.Name);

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
                            if (fullPower.Count > 0) toInsert.Add(fullPower.Last());
                            else toInsert.Add(grp.Last());
                        }
                    }
                    else
                    {
                        toInsert.AddRange(candidates);
                    }

                    var finalRows = new List<Tuple<JaaRecord, double>>();
                    foreach (var rec in toInsert)
                    {
                        double val;
                        if (!ExcelHelper.TryParseNumeric(rec.Nuclides[11], true, out val)) continue;
                        string key = rec.SampleDate.ToString("yyyy-MM-dd") + "|" + Math.Round(val, 0);
                        if (existingKeys.Contains(key))
                        {
                            summary.SkippedCount++;
                            RecordPreview(previewItems, targetKey, targetName, sheetName, 0, 2, "SUM(I-131~135)",
                                PreviewAction.Skip, val.ToString("0.00E+00"), val.ToString("0.00E+00"), null,
                                rec.SampleDate, unit, "同日同值已存在", null, null);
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

                    int insertCount = finalRows.Count;
                    if (!dryRun)
                    {
                        for (int k = 0; k < insertCount; k++)
                        {
                            ws.Rows[avgRow].Insert();
                        }
                    }

                    int newLastDataRow = oldLastDataRow + insertCount;
                    int newAvgRow = avgRow + insertCount;
                    string dateFormat = dryRun ? "" : Convert.ToString(ws.Cells[oldLastDataRow, 1].NumberFormat);

                    for (int idx = 0; idx < insertCount; idx++)
                    {
                        int targetRow = oldLastDataRow + 1 + idx;
                        var rec = finalRows[idx].Item1;
                        double val = finalRows[idx].Item2;

                        if (!dryRun)
                        {
                            ws.Range[ws.Cells[oldLastDataRow, 1], ws.Cells[oldLastDataRow, 8]].Copy();
                            ws.Range[ws.Cells[targetRow, 1], ws.Cells[targetRow, 8]].PasteSpecial(-4122);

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
                                ws.Cells[targetRow, 8].Value2 = Math.Round(rec.PowerPercent.Value, 0) + "%功率";
                            else
                                ws.Cells[targetRow, 8].Value2 = "";
                        }

                        string powerNote = (rec.PowerPercent.HasValue && rec.PowerPercent.Value < 99.0)
                            ? ("功率=" + Math.Round(rec.PowerPercent.Value, 0) + "%")
                            : "满功率(100%)";
                        RecordPreview(previewItems, targetKey, targetName, sheetName, targetRow, 2, "SUM(I-131~135)",
                            PreviewAction.Add, "", val.ToString("0.00E+00"), val,
                            rec.SampleDate, unit, powerNote, null, val);

                        summary.AddedCount++;
                        _log(string.Format("  [{0}] {1}行 R{2}: {3:yyyy-MM-dd} | SUM={4:0.00E+00} | 功率={5}",
                            sheetName, dryRun ? "预计新增" : "新增", targetRow, rec.SampleDate, val, rec.PowerRaw));
                    }

                    if (!dryRun)
                    {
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
                }

                if (!dryRun)
                {
                    excel.CutCopyMode = false;
                    wb.Save();
                }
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

        private TargetImportSummary ProcessRadiochem(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords,
            bool dryRun, List<PreviewItem> previewItems)
        {
            const int targetKey = 2;
            const string targetName = "1、2号机一回路放化趋势跟踪";
            var summary = new TargetImportSummary { TargetKey = targetKey, TargetName = targetName };
            _log("--------------------------------------------------");
            _log((dryRun ? "正在预览目标2：" : "正在处理目标2：") + Path.GetFileName(config.TargetRadiochemPath));

            if (!File.Exists(config.TargetRadiochemPath))
            {
                summary.Success = false;
                summary.Message = "文件不存在";
                _log("  [错误] 文件不存在: " + config.TargetRadiochemPath);
                return summary;
            }

            string workPath = dryRun
                ? config.TargetRadiochemPath
                : ExcelHelper.PrepareWorkingCopy(config.TargetRadiochemPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, dryRun);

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
                            RecordPreview(previewItems, targetKey, targetName, sheetName, 0, 3, "取样点",
                                PreviewAction.Skip, rec.DeviceName, rec.DeviceName, null,
                                rec.SampleDate, unit, "同日期/时间/取样点已存在(" + rec.SampleTimeStr + ")", null, null);
                            continue;
                        }
                        existingKeys.Add(key);
                        writeRow++;

                        if (!dryRun)
                        {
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
                        }

                        foreach (var kv in rec.Nuclides.OrderBy(k => k.Key))
                        {
                            int targetCol = kv.Key;
                            string rawVal = kv.Value;
                            string colName = NuclideColumnNames.ContainsKey(targetCol) ? NuclideColumnNames[targetCol] : ("核素C" + targetCol);
                            object expectedRaw;
                            string displayVal;

                            if (rawVal.StartsWith("<") || rawVal.StartsWith("＜"))
                            {
                                if (!dryRun) ws.Cells[writeRow, targetCol].Value2 = rawVal;
                                expectedRaw = rawVal;
                                displayVal = rawVal;
                            }
                            else
                            {
                                double numVal;
                                if (ExcelHelper.TryParseNumeric(rawVal, false, out numVal))
                                {
                                    if (!dryRun)
                                    {
                                        ws.Cells[writeRow, targetCol].Value2 = numVal;
                                        ws.Cells[writeRow, targetCol].NumberFormat = "0.00E+00";
                                    }
                                    expectedRaw = numVal;
                                    displayVal = numVal.ToString("0.00E+00");
                                }
                                else
                                {
                                    if (!dryRun) ws.Cells[writeRow, targetCol].Value2 = rawVal;
                                    expectedRaw = rawVal;
                                    displayVal = rawVal;
                                }
                            }

                            RecordPreview(previewItems, targetKey, targetName, sheetName, writeRow, targetCol, colName,
                                PreviewAction.Add, "", displayVal, expectedRaw,
                                rec.SampleDate, unit, rec.SampleTimeStr + " | " + rec.DeviceName, null, null);
                        }

                        addedForUnit++;
                        summary.AddedCount++;
                        _log(string.Format("  [{0}] {1}行 R{2}: {3:yyyy-MM-dd} {4} | {5} | 核素项={6}",
                            sheetName.Trim(), dryRun ? "预计新增" : "新增", writeRow, rec.SampleDate, rec.SampleTimeStr, rec.DeviceName, rec.Nuclides.Count));
                    }

                    if (!dryRun && addedForUnit > 0 && config.UpdateChartRanges)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, lastDataRow, writeRow, _log);
                    }
                    else if (addedForUnit == 0)
                    {
                        _log(string.Format("  [{0}] 无新增放化记录（最新日期 {1:yyyy-MM-dd}）。", sheetName.Trim(), maxExistingDate));
                    }
                }

                if (!dryRun)
                {
                    excel.CutCopyMode = false;
                    wb.Save();
                }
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

        private TargetImportSummary ProcessBlowdown(dynamic excel, ImportConfig config, List<LcqRecord> lcqRecords,
            bool dryRun, List<PreviewItem> previewItems)
        {
            const int targetKey = 3;
            const string targetName = "排污水阳电导率和氯离子跟踪";
            var summary = new TargetImportSummary { TargetKey = targetKey, TargetName = targetName };
            _log("--------------------------------------------------");
            _log((dryRun ? "正在预览目标3：" : "正在处理目标3：") + Path.GetFileName(config.TargetBlowdownPath));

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

            string workPath = dryRun
                ? config.TargetBlowdownPath
                : ExcelHelper.PrepareWorkingCopy(config.TargetBlowdownPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, dryRun);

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
                    string actualSheetName = Convert.ToString(ws.Name);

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
                        DateTime dayDate = dayGrp.First().SampleDate;
                        bool anyWrittenThisDay = false;

                        for (int ch = 1; ch <= 4; ch++)
                        {
                            var chRecs = dayGrp.Where(x => x.ChannelIndex == ch).OrderBy(x => x.SampleTime).ToList();
                            if (chRecs.Count == 0) continue;

                            int colCond = (ch - 1) * 3 + 1;
                            int colCl = colCond + 1;
                            string jeaName = string.Format("{0}JEA{1}0", mg.Key.Unit, ch);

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

                            double clVal = 0;
                            bool hasCl = false;
                            foreach (var r in chRecs)
                            {
                                if (ExcelHelper.TryParseNumeric(r.Cl, true, out clVal))
                                {
                                    hasCl = true; break;
                                }
                            }

                            if (hasCond && ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, colCond].Value2)))
                            {
                                double roundedCond = Math.Round(condVal, 2);
                                if (!dryRun) ws.Cells[row, colCond].Value2 = roundedCond;
                                anyWrittenThisDay = true;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, row, colCond, jeaName + " λH+",
                                    PreviewAction.Add, "", roundedCond.ToString("0.00"), roundedCond,
                                    dayDate, mg.Key.Unit, "空白填充", "BlowdownCond", roundedCond);
                            }
                            if (hasCl && ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, colCl].Value2)))
                            {
                                if (!dryRun) ws.Cells[row, colCl].Value2 = clVal;
                                anyWrittenThisDay = true;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, row, colCl, jeaName + " Cl-",
                                    PreviewAction.Add, "", clVal.ToString(CultureInfo.InvariantCulture), clVal,
                                    dayDate, mg.Key.Unit, "空白填充", "Cl", clVal);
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
                            RecordPreview(previewItems, targetKey, targetName, actualSheetName, row, 1, "JEA10~40 整日",
                                PreviewAction.Skip, "(已有数据)", "", null,
                                dayDate, mg.Key.Unit, "当日4通道已有数据", null, null);
                        }
                    }

                    if (sheetUpdatedDays > 0)
                    {
                        _log(string.Format("  [{0}] {1} {2} 天排污水数据。", expectedSheet, dryRun ? "预计填充" : "新增/填充", sheetUpdatedDays));
                    }
                }

                if (!dryRun) wb.Save();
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

        private TargetImportSummary ProcessPrimaryChem(dynamic excel, ImportConfig config, List<JaaRecord> jaaRecords,
            bool dryRun, List<PreviewItem> previewItems)
        {
            const int targetKey = 4;
            const string targetName = "一回路控制指标及重要指标跟踪";
            var summary = new TargetImportSummary { TargetKey = targetKey, TargetName = targetName };
            _log("--------------------------------------------------");
            _log((dryRun ? "正在预览目标4：" : "正在处理目标4：") + Path.GetFileName(config.TargetPrimaryChemPath));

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

            string workPath = dryRun
                ? config.TargetPrimaryChemPath
                : ExcelHelper.PrepareWorkingCopy(config.TargetPrimaryChemPath, config.OverwriteOriginal, config.OutputDirectory, _log);
            summary.OutputPath = workPath;

            dynamic wb = null;
            try
            {
                wb = excel.Workbooks.Open(workPath, 0, dryRun);

                var allNormalRecs = jaaRecords.Where(x => !x.IsRetainSample).ToList();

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
                    string actualSheetName = Convert.ToString(ws.Name);

                    int leftAdded = 0, rightAdded = 0, rightUpdated = 0;

                    // --- A. 左侧区（A~F 列，每日 1 行：Cl-, F-, SO42-, 总碱金属, H3BO3） ---
                    foreach (var dayGrp in mg.GroupBy(x => x.SampleDate.Day).OrderBy(g => g.Key))
                    {
                        int day = dayGrp.Key;
                        int row = 2 + day;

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
                        anyWritten |= WriteNumericIfEmptyWithPreview(ws, row, 2, dailyRec.Cl, true, dryRun, previewItems, targetKey, targetName, actualSheetName, "Cl-", "Cl", dailyRec.SampleDate, mg.Key.Unit);
                        anyWritten |= WriteNumericIfEmptyWithPreview(ws, row, 3, dailyRec.F, true, dryRun, previewItems, targetKey, targetName, actualSheetName, "F-", "F", dailyRec.SampleDate, mg.Key.Unit);
                        anyWritten |= WriteNumericIfEmptyWithPreview(ws, row, 4, dailyRec.SO4, true, dryRun, previewItems, targetKey, targetName, actualSheetName, "SO42-", "SO4", dailyRec.SampleDate, mg.Key.Unit);
                        anyWritten |= WriteNumericIfEmptyWithPreview(ws, row, 5, dailyRec.TotalAlkali, false, dryRun, previewItems, targetKey, targetName, actualSheetName, "总碱金属", "TotalAlkali", dailyRec.SampleDate, mg.Key.Unit);

                        string h3bo3 = dailyRec.H3BO3Manual;
                        if (ExcelHelper.IsEmptyOrPlaceholder(h3bo3))
                        {
                            var alt = dayGrp.FirstOrDefault(x => !ExcelHelper.IsEmptyOrPlaceholder(x.H3BO3Manual));
                            if (alt != null) h3bo3 = alt.H3BO3Manual;
                        }
                        anyWritten |= WriteNumericIfEmptyWithPreview(ws, row, 6, h3bo3, false, dryRun, previewItems, targetKey, targetName, actualSheetName, "H3BO3", "H3BO3", dailyRec.SampleDate, mg.Key.Unit);

                        if (anyWritten)
                        {
                            leftAdded++;
                            summary.AddedCount++;
                        }
                        else
                        {
                            summary.SkippedCount++;
                            RecordPreview(previewItems, targetKey, targetName, actualSheetName, row, 2, "常规指标(Cl/F/SO4/碱/硼)",
                                PreviewAction.Skip, "(已有数据)", "", null,
                                dailyRec.SampleDate, mg.Key.Unit, "当日左侧常规指标已有数据", null, null);
                        }
                    }

                    // --- B. 右侧区（自动按表头动态定位：取样日期, H2(在线表), NH3） ---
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
                            if (hasH2Cell || hasNh3Cell) lastRightRow = Math.Max(lastRightRow, r);
                            continue;
                        }

                        if (dt.Month == mg.Key.Month && dt.Year != targetYear && targetYear > 2000)
                        {
                            int safeDay = Math.Min(dt.Day, DateTime.DaysInMonth(targetYear, dt.Month));
                            dt = new DateTime(targetYear, dt.Month, safeDay);
                        }

                        if (!hasH2Cell && !hasNh3Cell)
                        {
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
                        if (!hasH2) hasH2 = ExcelHelper.TryParseNumeric(rec.H2Manual, true, out h2Val);
                        if (!hasH2)
                        {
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

                        // 1) 精确匹配已有记录
                        var exactDup = existingEntries.FirstOrDefault(e =>
                            Math.Abs((e.Date - rec.SampleDate).TotalDays) <= 1.0 &&
                            (!hasNh3 || (e.HasNh3 && Math.Abs(e.Nh3 - rNh3) < 0.005)) &&
                            (!hasH2 || (e.HasH2 && Math.Abs(e.H2 - rH2) < 0.005)) &&
                            ((hasNh3 && e.HasNh3) || (hasH2 && e.HasH2)));

                        if (exactDup != null)
                        {
                            bool patched = false;
                            if (hasH2 && !exactDup.HasH2)
                            {
                                if (!dryRun) ws.Cells[exactDup.Row, colRightH2].Value2 = h2Val;
                                exactDup.HasH2 = true; exactDup.H2 = rH2;
                                patched = true;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, exactDup.Row, colRightH2, "H2(在线表)",
                                    PreviewAction.Fill, "", h2Val.ToString(CultureInfo.InvariantCulture), h2Val,
                                    rec.SampleDate, mg.Key.Unit, "补全已有行缺失H2", "H2", h2Val);
                            }
                            if (hasNh3 && !exactDup.HasNh3)
                            {
                                if (!dryRun) ws.Cells[exactDup.Row, colRightNh3].Value2 = nh3Val;
                                exactDup.HasNh3 = true; exactDup.Nh3 = rNh3;
                                patched = true;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, exactDup.Row, colRightNh3, "NH3",
                                    PreviewAction.Fill, "", nh3Val.ToString(CultureInfo.InvariantCulture), nh3Val,
                                    rec.SampleDate, mg.Key.Unit, "补全已有行缺失NH3", "NH3", nh3Val);
                            }
                            exactDup.Matched = true;
                            if (patched) { rightUpdated++; summary.UpdatedCount++; }
                            else
                            {
                                skipDup++; summary.SkippedCount++;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, exactDup.Row, colRightH2, "H2/NH3",
                                    PreviewAction.Skip,
                                    string.Format("{0}/{1}", exactDup.HasH2 ? exactDup.H2.ToString() : "-", exactDup.HasNh3 ? exactDup.Nh3.ToString() : "-"),
                                    string.Format("{0}/{1}", hasH2 ? h2Val.ToString() : "-", hasNh3 ? nh3Val.ToString() : "-"),
                                    null, rec.SampleDate, mg.Key.Unit, "与已有记录重复", null, null);
                            }
                            continue;
                        }

                        // 2) 同日“一列相同、另一列缺失”可补全行
                        var partialMatch = existingEntries.FirstOrDefault(e =>
                            Math.Abs((e.Date - rec.SampleDate).TotalDays) <= 1.0 &&
                            ((hasNh3 && e.HasNh3 && Math.Abs(e.Nh3 - rNh3) < 0.005 && !e.HasH2 && hasH2) ||
                             (hasH2 && e.HasH2 && Math.Abs(e.H2 - rH2) < 0.005 && !e.HasNh3 && hasNh3)));

                        if (partialMatch != null)
                        {
                            if (hasH2 && !partialMatch.HasH2)
                            {
                                if (!dryRun) ws.Cells[partialMatch.Row, colRightH2].Value2 = h2Val;
                                partialMatch.HasH2 = true; partialMatch.H2 = rH2;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, partialMatch.Row, colRightH2, "H2(在线表)",
                                    PreviewAction.Fill, "", h2Val.ToString(CultureInfo.InvariantCulture), h2Val,
                                    rec.SampleDate, mg.Key.Unit, "按同班NH3匹配补全H2", "H2", h2Val);
                            }
                            if (hasNh3 && !partialMatch.HasNh3)
                            {
                                if (!dryRun) ws.Cells[partialMatch.Row, colRightNh3].Value2 = nh3Val;
                                partialMatch.HasNh3 = true; partialMatch.Nh3 = rNh3;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, partialMatch.Row, colRightNh3, "NH3",
                                    PreviewAction.Fill, "", nh3Val.ToString(CultureInfo.InvariantCulture), nh3Val,
                                    rec.SampleDate, mg.Key.Unit, "按同班H2匹配补全NH3", "NH3", nh3Val);
                            }
                            partialMatch.Matched = true;
                            rightUpdated++; summary.UpdatedCount++;
                            continue;
                        }

                        // 3) 同日冲突行（如手工抄错）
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
                                    if (hasH2 && Math.Abs(conflictRow.H2 - rH2) >= 0.005)
                                    {
                                        string oldH2Str = conflictRow.H2.ToString(CultureInfo.InvariantCulture);
                                        if (!dryRun) ws.Cells[conflictRow.Row, colRightH2].Value2 = h2Val;
                                        conflictRow.H2 = rH2;
                                        RecordPreview(previewItems, targetKey, targetName, actualSheetName, conflictRow.Row, colRightH2, "H2(在线表)",
                                            PreviewAction.Overwrite, oldH2Str, h2Val.ToString(CultureInfo.InvariantCulture), h2Val,
                                            rec.SampleDate, mg.Key.Unit, "覆盖更新差异值", "H2", h2Val);
                                    }
                                    if (hasNh3 && Math.Abs(conflictRow.Nh3 - rNh3) >= 0.005)
                                    {
                                        string oldNh3Str = conflictRow.Nh3.ToString(CultureInfo.InvariantCulture);
                                        if (!dryRun) ws.Cells[conflictRow.Row, colRightNh3].Value2 = nh3Val;
                                        conflictRow.Nh3 = rNh3;
                                        RecordPreview(previewItems, targetKey, targetName, actualSheetName, conflictRow.Row, colRightNh3, "NH3",
                                            PreviewAction.Overwrite, oldNh3Str, nh3Val.ToString(CultureInfo.InvariantCulture), nh3Val,
                                            rec.SampleDate, mg.Key.Unit, "覆盖更新差异值", "NH3", nh3Val);
                                    }
                                    rightUpdated++; summary.UpdatedCount++;
                                    _log(string.Format("  [{0}] {1} R{2} ({3:yyyy.MM.dd}): H2={4}, NH3={5}",
                                        expectedSheet, dryRun ? "预计覆盖更新" : "覆盖更新", conflictRow.Row, rec.SampleDate,
                                        hasH2 ? h2Val.ToString() : "-", hasNh3 ? nh3Val.ToString() : "-"));
                                }
                                else
                                {
                                    skipDup++; summary.SkippedCount++;
                                    RecordPreview(previewItems, targetKey, targetName, actualSheetName, conflictRow.Row, colRightNh3, "H2/NH3",
                                        PreviewAction.Skip,
                                        string.Format("{0}/{1}", conflictRow.H2, conflictRow.Nh3),
                                        string.Format("{0}/{1}", hasH2 ? h2Val.ToString() : "-", hasNh3 ? nh3Val.ToString() : "-"),
                                        null, rec.SampleDate, mg.Key.Unit, "未开启覆盖更新（已有差异值）", null, null);
                                }
                                continue;
                            }
                        }

                        // 4) 历史日期过滤或预填日期空槽
                        bool hasEmptySlot = emptyRowsByDate.ContainsKey(rec.SampleDate) && emptyRowsByDate[rec.SampleDate].Count > 0;
                        if (!hasEmptySlot && maxRightDate != DateTime.MinValue && rec.SampleDate < maxRightDate)
                        {
                            if (sameDayCount > 0)
                            {
                                skipOld++; summary.SkippedCount++;
                                RecordPreview(previewItems, targetKey, targetName, actualSheetName, 0, colRightH2, "H2/NH3",
                                    PreviewAction.Skip, "(已有历史日)",
                                    string.Format("{0}/{1}", hasH2 ? h2Val.ToString() : "-", hasNh3 ? nh3Val.ToString() : "-"),
                                    null, rec.SampleDate, mg.Key.Unit, "早于最新日期且当日已有记录", null, null);
                                continue;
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

                        string dateText = rec.SampleDate.ToString("yyyy.MM.dd");
                        if (!dryRun)
                        {
                            ws.Cells[targetRow, colRightDate].Value2 = dateText;
                            if (hasH2) ws.Cells[targetRow, colRightH2].Value2 = h2Val;
                            if (hasNh3) ws.Cells[targetRow, colRightNh3].Value2 = nh3Val;
                        }

                        string addReason = hasEmptySlot ? ("复用预填日期空槽(" + rec.SampleTimeStr + ")") : ("新增班次(" + rec.SampleTimeStr + ")");
                        if (hasH2)
                        {
                            RecordPreview(previewItems, targetKey, targetName, actualSheetName, targetRow, colRightH2, "H2(在线表)",
                                PreviewAction.Add, "", h2Val.ToString(CultureInfo.InvariantCulture), h2Val,
                                rec.SampleDate, mg.Key.Unit, addReason, "H2", h2Val);
                        }
                        if (hasNh3)
                        {
                            RecordPreview(previewItems, targetKey, targetName, actualSheetName, targetRow, colRightNh3, "NH3",
                                PreviewAction.Add, "", nh3Val.ToString(CultureInfo.InvariantCulture), nh3Val,
                                rec.SampleDate, mg.Key.Unit, addReason, "NH3", nh3Val);
                        }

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

                    if (!dryRun && (rightAdded > 0 || rightUpdated > 0) && config.UpdateChartRanges && lastRightRow >= rightDataStartRow && writeRightRow > lastRightRow)
                    {
                        ExcelHelper.ExtendChartSeriesEndRow(ws, lastRightRow, writeRightRow, _log);
                    }

                    if (leftAdded > 0 || rightAdded > 0 || rightUpdated > 0)
                    {
                        _log(string.Format("  [{0}] 左侧常规指标{1} {2} 天，右侧({3}/{4}/{5}) H2/NH3 {1} {6} 条、补全/更新 {7} 条。",
                            expectedSheet, dryRun ? "预计新增" : "新增", leftAdded,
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

                if (!dryRun) wb.Save();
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

        private static bool WriteNumericIfEmptyWithPreview(dynamic ws, int row, int col, string rawValue, bool stripLessThan,
            bool dryRun, List<PreviewItem> previewItems, int targetKey, string targetName, string sheetName,
            string colName, string metricType, DateTime sampleDate, int unit)
        {
            double val;
            if (!ExcelHelper.TryParseNumeric(rawValue, stripLessThan, out val)) return false;
            if (!ExcelHelper.IsEmptyOrPlaceholder(ExcelHelper.SafeTrim(ws.Cells[row, col].Value2))) return false;
            if (!dryRun) ws.Cells[row, col].Value2 = val;
            RecordPreview(previewItems, targetKey, targetName, sheetName, row, col, colName,
                PreviewAction.Add, "", val.ToString(CultureInfo.InvariantCulture), val,
                sampleDate, unit, "空白填充", metricType, val);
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
