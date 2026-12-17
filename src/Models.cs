using System;
using System.Collections.Generic;

namespace NPPChemDataImporter
{
    /// <summary>
    /// 导入任务配置
    /// </summary>
    public class ImportConfig
    {
        public List<string> SourceFiles { get; set; }
        public string TargetTotalIodinePath { get; set; }
        public string TargetRadiochemPath { get; set; }
        public string TargetBlowdownPath { get; set; }
        public string TargetPrimaryChemPath { get; set; }

        public bool EnableTotalIodine { get; set; }
        public bool EnableRadiochem { get; set; }
        public bool EnableBlowdown { get; set; }
        public bool EnablePrimaryChem { get; set; }

        /// <summary>
        /// 是否直接覆盖原文件（覆盖前会生成 .bak 备份）；false 则输出到 OutputDirectory
        /// </summary>
        public bool OverwriteOriginal { get; set; }
        public string OutputDirectory { get; set; }

        /// <summary>
        /// 总碘图同日多条记录时，是否优先只取 100% 功率（若当日无 100% 功率则取当日有效记录）
        /// </summary>
        public bool PreferFullPowerForTotalIodine { get; set; }

        /// <summary>
        /// 是否自动扩展图表 Series 数据范围
        /// </summary>
        public bool UpdateChartRanges { get; set; }

        /// <summary>
        /// 是否允许覆盖更新一回路指标表右侧已有的 H2(在线表)/NH3 数值（默认 false：仅新增和补全空缺单元格）
        /// </summary>
        public bool OverwriteExistingPrimaryRightValues { get; set; }

        /// <summary>
        /// 可选起止日期过滤
        /// </summary>
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }

        public ImportConfig()
        {
            SourceFiles = new List<string>();
            EnableTotalIodine = true;
            EnableRadiochem = true;
            EnableBlowdown = true;
            EnablePrimaryChem = true;
            OverwriteOriginal = false;
            PreferFullPowerForTotalIodine = true;
            UpdateChartRanges = true;
        }
    }

    /// <summary>
    /// JAA 一回路默认导出结果中的单行记录
    /// </summary>
    public class JaaRecord
    {
        public int Unit { get; set; }                 // 1 或 2
        public string SystemCode { get; set; }        // JAA
        public string DeviceCode { get; set; }        // KUL01AA702 等
        public string DeviceName { get; set; }        // 1KUL01AA702 等
        public string TaskCode { get; set; }          // GD... / LS...
        public string TaskName { get; set; }
        public string PowerRaw { get; set; }          // 100 / 82 等
        public double? PowerPercent { get; set; }     // 100.0 / 82.0
        public string UnitMode { get; set; }          // 功率运行 等
        public DateTime SampleDate { get; set; }      // 采样完成日期
        public string SampleTimeStr { get; set; }     // HH:mm
        public TimeSpan SampleTime { get; set; }
        public DateTime SampleDateTime { get { return SampleDate.Date.Add(SampleTime); } }

        // 常规化学指标
        public string Cl { get; set; }
        public string F { get; set; }
        public string SO4 { get; set; }
        public string TotalAlkali { get; set; }       // 总碱金属 (mmol/L)
        public string H3BO3Manual { get; set; }       // 手工 H3BO3 (g/kg)
        public string H3BO3Online { get; set; }       // 在线 H3BO3 (g/kg)
        public string H2Online { get; set; }          // H2(在线表) (mg/L)
        public string H2Manual { get; set; }          // H2 手工 (mg/L)
        public string NH3 { get; set; }               // NH3 (mg/L)

        // 放化核素指标（按目标表列索引 6..39 对应存储，键为目标列 1-based 索引）
        public Dictionary<int, string> Nuclides { get; set; }

        public bool Is24hRetain { get { return (DeviceName ?? "").Contains("24小时保留") || (DeviceCode ?? "").Contains("24小时保留"); } }
        public bool Is3dRetain { get { return (DeviceName ?? "").Contains("三天保留") || (DeviceCode ?? "").Contains("三天保留"); } }
        public bool IsRetainSample { get { return Is24hRetain || Is3dRetain; } }

        public JaaRecord()
        {
            Nuclides = new Dictionary<int, string>();
        }
    }

    /// <summary>
    /// LCQ 排污水默认导出结果中的单行记录
    /// </summary>
    public class LcqRecord
    {
        public int Unit { get; set; }                 // 1 或 2
        public string SystemCode { get; set; }        // LCQ
        public string DeviceCode { get; set; }        // QUA11AA201..204
        public string DeviceName { get; set; }        // 1QUA11AA201..204
        public string TaskCode { get; set; }
        public string TaskName { get; set; }
        public DateTime SampleDate { get; set; }
        public string SampleTimeStr { get; set; }
        public TimeSpan SampleTime { get; set; }

        /// <summary>
        /// 对应蒸汽发生器通道编号：1=JEA10(AA201), 2=JEA20(AA202), 3=JEA30(AA203), 4=JEA40(AA204)
        /// </summary>
        public int ChannelIndex { get; set; }

        public string CationCondOnline { get; set; }  // λH+(在线表)
        public string CationCondManual { get; set; }  // λH+ 手工
        public string Cl { get; set; }                // 阴离子 Cl-
    }

    /// <summary>
    /// 单个目标文件的导入统计结果
    /// </summary>
    public class TargetImportSummary
    {
        public string TargetName { get; set; }
        public string OutputPath { get; set; }
        public int AddedCount { get; set; }
        public int UpdatedCount { get; set; }
        public int SkippedCount { get; set; }
        public bool Success { get; set; }
        public string Message { get; set; }
    }
}
