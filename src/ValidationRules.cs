using System;

namespace NPPChemDataImporter
{
    /// <summary>
    /// 水化学指标异常值标红阈值配置（仅用于预览提示标红，不阻止导入）
    /// </summary>
    public static class ValidationRules
    {
        // 一回路 H2(在线表) 正常范围 (mg/L)
        public const double H2OnlineMin = 0.5;
        public const double H2OnlineMax = 5.0;

        // 一回路 NH3 正常范围 (mg/L)
        public const double Nh3Min = 2.0;
        public const double Nh3Max = 20.0;

        // 一回路/排污水阴离子 Cl- / F- / SO42- 上限 (μg/L 或 μg/kg)
        public const double AnionMax = 50.0;

        // 一回路总碱金属正常范围 (mmol/L)
        public const double TotalAlkaliMin = 0.02;
        public const double TotalAlkaliMax = 0.8;

        // 一回路硼酸 H3BO3 正常范围 (g/kg)
        public const double H3BO3Min = 0.0;
        public const double H3BO3Max = 15.0;

        // 二回路排污水阳电导率 λH+ 上限 (μS/cm)
        public const double BlowdownCationCondMax = 0.5;

        /// <summary>
        /// 校验数值是否超出正常范围；若异常返回 true 并输出中文说明
        /// </summary>
        public static bool CheckAbnormal(string metricType, double value, out string warning)
        {
            warning = "";
            if (string.IsNullOrEmpty(metricType)) return false;

            if (metricType == "H2")
            {
                if (value < H2OnlineMin || value > H2OnlineMax)
                {
                    warning = string.Format("异常: 超出正常范围({0}~{1} mg/L)", H2OnlineMin, H2OnlineMax);
                    return true;
                }
            }
            else if (metricType == "NH3")
            {
                if (value < Nh3Min || value > Nh3Max)
                {
                    warning = string.Format("异常: 超出正常范围({0}~{1} mg/L)", Nh3Min, Nh3Max);
                    return true;
                }
            }
            else if (metricType == "Cl" || metricType == "F" || metricType == "SO4")
            {
                if (value > AnionMax)
                {
                    warning = string.Format("异常: 大于上限({0} μg/L)", AnionMax);
                    return true;
                }
            }
            else if (metricType == "TotalAlkali")
            {
                if (value < TotalAlkaliMin || value > TotalAlkaliMax)
                {
                    warning = string.Format("异常: 超出正常范围({0}~{1} mmol/L)", TotalAlkaliMin, TotalAlkaliMax);
                    return true;
                }
            }
            else if (metricType == "H3BO3")
            {
                if (value < H3BO3Min || value > H3BO3Max)
                {
                    warning = string.Format("异常: 超出正常范围({0}~{1} g/kg)", H3BO3Min, H3BO3Max);
                    return true;
                }
            }
            else if (metricType == "BlowdownCond")
            {
                if (value > BlowdownCationCondMax)
                {
                    warning = string.Format("异常: 大于上限({0} μS/cm)", BlowdownCationCondMax);
                    return true;
                }
            }
            return false;
        }
    }
}
