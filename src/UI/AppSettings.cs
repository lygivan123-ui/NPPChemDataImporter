using System;
using System.IO;
using System.Text;

namespace NPPChemDataImporter.UI
{
    /// <summary>
    /// 本地配置文件 importer_config.txt 读写（完全兼容 v1.x 的 T1~T4、OUT 键）
    /// </summary>
    public class AppSettings
    {
        public string T1 { get; set; }
        public string T2 { get; set; }
        public string T3 { get; set; }
        public string T4 { get; set; }
        public string OutputDir { get; set; }

        public bool Enable1 { get; set; }
        public bool Enable2 { get; set; }
        public bool Enable3 { get; set; }
        public bool Enable4 { get; set; }

        /// <summary>
        /// "OUTPUT_DIR" 或 "OVERWRITE"
        /// </summary>
        public string Mode { get; set; }
        public bool PreferFullPower { get; set; }
        public bool UpdateChart { get; set; }
        public bool OverwriteRight { get; set; }

        public AppSettings()
        {
            T1 = "";
            T2 = "";
            T3 = "";
            T4 = "";
            OutputDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "核电台账导入结果");
            Enable1 = true;
            Enable2 = true;
            Enable3 = true;
            Enable4 = true;
            Mode = "OUTPUT_DIR";
            PreferFullPower = true;
            UpdateChart = true;
            OverwriteRight = false;
        }

        public static string GetConfigPath()
        {
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "importer_config.txt");
        }

        public static AppSettings Load()
        {
            var cfg = new AppSettings();
            try
            {
                string path = GetConfigPath();
                if (!File.Exists(path)) return cfg;
                foreach (var line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    int idx = line.IndexOf('=');
                    if (idx <= 0) continue;
                    string k = line.Substring(0, idx).Trim();
                    string v = line.Substring(idx + 1).Trim();
                    if (k == "T1") cfg.T1 = v;
                    else if (k == "T2") cfg.T2 = v;
                    else if (k == "T3") cfg.T3 = v;
                    else if (k == "T4") cfg.T4 = v;
                    else if (k == "OUT" && !string.IsNullOrWhiteSpace(v)) cfg.OutputDir = v;
                    else if (k == "MODE") cfg.Mode = v;
                    else if (k == "PREFER_FULL") cfg.PreferFullPower = ParseBool(v, true);
                    else if (k == "UPDATE_CHART") cfg.UpdateChart = ParseBool(v, true);
                    else if (k == "OVERWRITE_RIGHT") cfg.OverwriteRight = ParseBool(v, false);
                    else if (k == "EN1") cfg.Enable1 = ParseBool(v, true);
                    else if (k == "EN2") cfg.Enable2 = ParseBool(v, true);
                    else if (k == "EN3") cfg.Enable3 = ParseBool(v, true);
                    else if (k == "EN4") cfg.Enable4 = ParseBool(v, true);
                }
            }
            catch { }
            return cfg;
        }

        public void Save()
        {
            try
            {
                var lines = new[]
                {
                    "T1=" + (T1 ?? ""),
                    "T2=" + (T2 ?? ""),
                    "T3=" + (T3 ?? ""),
                    "T4=" + (T4 ?? ""),
                    "OUT=" + (OutputDir ?? ""),
                    "MODE=" + (Mode ?? "OUTPUT_DIR"),
                    "PREFER_FULL=" + (PreferFullPower ? "1" : "0"),
                    "UPDATE_CHART=" + (UpdateChart ? "1" : "0"),
                    "OVERWRITE_RIGHT=" + (OverwriteRight ? "1" : "0"),
                    "EN1=" + (Enable1 ? "1" : "0"),
                    "EN2=" + (Enable2 ? "1" : "0"),
                    "EN3=" + (Enable3 ? "1" : "0"),
                    "EN4=" + (Enable4 ? "1" : "0")
                };
                File.WriteAllLines(GetConfigPath(), lines, Encoding.UTF8);
            }
            catch { }
        }

        private static bool ParseBool(string v, bool defVal)
        {
            if (string.IsNullOrEmpty(v)) return defVal;
            if (v == "1" || v.Equals("true", StringComparison.OrdinalIgnoreCase)) return true;
            if (v == "0" || v.Equals("false", StringComparison.OrdinalIgnoreCase)) return false;
            return defVal;
        }
    }
}
