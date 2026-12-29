using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using NPPChemDataImporter.UI;

namespace NPPChemDataImporter
{
    static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        static int Main(string[] args)
        {
            if (args != null && args.Any(a => a.Equals("--cli", StringComparison.OrdinalIgnoreCase)))
            {
                return RunCli(args);
            }

            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainShellForm());
            return 0;
        }

        private static int RunCli(string[] args)
        {
            var config = new ImportConfig();
            string logFile = null;
            bool dryRunOnly = false;
            bool verifyAfter = false;

            for (int i = 0; i < args.Length; i++)
            {
                string key = args[i];
                string val = (i + 1 < args.Length) ? args[i + 1] : "";

                if (key.Equals("--sources", StringComparison.OrdinalIgnoreCase))
                {
                    config.SourceFiles.AddRange(val.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries));
                    i++;
                }
                else if (key.Equals("--t1", StringComparison.OrdinalIgnoreCase)) { config.TargetTotalIodinePath = val; i++; }
                else if (key.Equals("--t2", StringComparison.OrdinalIgnoreCase)) { config.TargetRadiochemPath = val; i++; }
                else if (key.Equals("--t3", StringComparison.OrdinalIgnoreCase)) { config.TargetBlowdownPath = val; i++; }
                else if (key.Equals("--t4", StringComparison.OrdinalIgnoreCase)) { config.TargetPrimaryChemPath = val; i++; }
                else if (key.Equals("--outDir", StringComparison.OrdinalIgnoreCase)) { config.OutputDirectory = val; i++; }
                else if (key.Equals("--log", StringComparison.OrdinalIgnoreCase)) { logFile = val; i++; }
                else if (key.Equals("--overwrite", StringComparison.OrdinalIgnoreCase)) { config.OverwriteOriginal = true; }
                else if (key.Equals("--overwrite-right", StringComparison.OrdinalIgnoreCase)) { config.OverwriteExistingPrimaryRightValues = true; }
                else if (key.Equals("--all-power", StringComparison.OrdinalIgnoreCase)) { config.PreferFullPowerForTotalIodine = false; }
                else if (key.Equals("--dry-run", StringComparison.OrdinalIgnoreCase)) { dryRunOnly = true; }
                else if (key.Equals("--verify-after", StringComparison.OrdinalIgnoreCase)) { verifyAfter = true; }
            }

            var sb = new StringBuilder();
            Action<string> logger = msg =>
            {
                string line = string.Format("[{0:HH:mm:ss}] {1}", DateTime.Now, msg);
                sb.AppendLine(line);
                Console.WriteLine(line);
            };

            try
            {
                var engine = new ImportEngine(logger, null);
                bool allOk = true;

                if (dryRunOnly)
                {
                    var preview = engine.BuildPreview(config);
                    logger("==================================================");
                    logger("CLI 预览汇总 (DRY-RUN)：");
                    foreach (var r in preview.Summaries)
                    {
                        logger(string.Format("  [{0}] {1} -> {2}",
                            r.Success ? "成功" : "失败", r.TargetName, r.Message));
                        if (!r.Success) allOk = false;
                    }
                    logger(string.Format("  PREVIEW_ITEMS: Total={0}, Add={1}, Fill={2}, Overwrite={3}, Skip={4}, Abnormal={5}",
                        preview.Items.Count,
                        preview.Items.Count(x => x.Action == PreviewAction.Add),
                        preview.Items.Count(x => x.Action == PreviewAction.Fill),
                        preview.Items.Count(x => x.Action == PreviewAction.Overwrite),
                        preview.Items.Count(x => x.Action == PreviewAction.Skip),
                        preview.Items.Count(x => x.IsAbnormal)));
                }
                else
                {
                    List<PreviewItem> captured;
                    var results = engine.ExecuteWithCapture(config, out captured);

                    logger("==================================================");
                    logger("CLI 执行汇总：");
                    foreach (var r in results)
                    {
                        logger(string.Format("  [{0}] {1} -> {2} | 输出: {3}",
                            r.Success ? "成功" : "失败", r.TargetName, r.Message, r.OutputPath));
                        if (!r.Success) allOk = false;
                    }

                    if (verifyAfter)
                    {
                        var verify = engine.VerifyWrittenResults(results, captured);
                        logger(string.Format("  VERIFY_AFTER: Checked={0}, Passed={1}, Mismatch={2}",
                            verify.TotalChecked, verify.PassedCount, verify.MismatchCount));
                        if (verify.MismatchCount > 0) allOk = false;
                    }
                }

                if (!string.IsNullOrWhiteSpace(logFile))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(logFile)));
                    File.WriteAllText(logFile, sb.ToString(), Encoding.UTF8);
                }
                return allOk ? 0 : 1;
            }
            catch (Exception ex)
            {
                logger("[致命错误] " + ex.ToString());
                if (!string.IsNullOrWhiteSpace(logFile))
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(logFile)));
                    File.WriteAllText(logFile, sb.ToString(), Encoding.UTF8);
                }
                return 2;
            }
        }
    }
}
