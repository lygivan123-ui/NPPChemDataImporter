using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace NPPChemDataImporter
{
    static class Program
    {
        [STAThread]
        static int Main(string[] args)
        {
            if (args != null && args.Any(a => a.Equals("--cli", StringComparison.OrdinalIgnoreCase)))
            {
                return RunCli(args);
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }

        private static int RunCli(string[] args)
        {
            var config = new ImportConfig();
            string logFile = null;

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
                var results = engine.Execute(config);

                logger("==================================================");
                logger("CLI 执行汇总：");
                bool allOk = true;
                foreach (var r in results)
                {
                    logger(string.Format("  [{0}] {1} -> {2} | 输出: {3}",
                        r.Success ? "成功" : "失败", r.TargetName, r.Message, r.OutputPath));
                    if (!r.Success) allOk = false;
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
