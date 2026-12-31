using System;
using System.Collections.Generic;

namespace BondTradeFiller
{
    public enum SheetTarget
    {
        NetPrice = 0,          // 净价算价
        YieldToMaturity = 1,   // 收益率算净价-总额
        YieldToExercise = 2    // 行权收益率算净价-总额
    }

    public static class SheetNames
    {
        public const string NetPrice = "净价算价";
        public const string YieldToMaturity = "收益率算净价-总额";
        public const string YieldToExercise = "行权收益率算净价-总额";
        public const string FixedIncomePlatform = "固收平台";

        public static string FromTarget(SheetTarget target)
        {
            switch (target)
            {
                case SheetTarget.NetPrice: return NetPrice;
                case SheetTarget.YieldToMaturity: return YieldToMaturity;
                case SheetTarget.YieldToExercise: return YieldToExercise;
                default: return NetPrice;
            }
        }

        public static SheetTarget FromName(string name)
        {
            if (name == YieldToMaturity) return SheetTarget.YieldToMaturity;
            if (name == YieldToExercise) return SheetTarget.YieldToExercise;
            return SheetTarget.NetPrice;
        }
    }

    public class TradeRecord
    {
        public SheetTarget TargetSheet { get; set; }
        public string ProductName { get; set; }          // A列: 产品名称 (简称)
        public string Direction { get; set; }            // B列: 交易方向 (买入/卖出/回售)
        public string BondCode { get; set; }             // C列: 代码
        public string BondShortName { get; set; }        // 仅预览展示，不覆盖D列iFinD公式
        public double? FaceAmount { get; set; }          // E列: 面额 (万元)
        public double? NetPrice { get; set; }            // F列: 净价 (Sheet1)
        public double? YieldValue { get; set; }          // G列数值: 收益率 (Sheet2/Sheet3)
        public string YieldDisplay { get; set; }         // G列展示: 如 1.924 或 1.56行权
        public string ClearingSpeed { get; set; }        // H列: T+0 / T+1
        public string Counterparty { get; set; }         // I列: 交易对手 (过券对手)
        public string TraderOrSeatCode { get; set; }     // J列: 固收交易员代码/深交所席位号
        public string AgreementNo { get; set; }          // K列: 约定号
        public string AccountNo { get; set; }            // L列: 深交所证券账号
        public string StatusNote { get; set; }           // 核对状态说明
        public bool HasWarning { get; set; }             // 是否需要人工关注
        public string RawSource { get; set; }            // 原始文本，便于排查
        public bool IsMergeOrder { get; set; }           // 是否标注合单/合并
        public double? MergeDeclaredTotal { get; set; }  // 合单标注的目标总额(万元)，如 合单5k -> 5000
        public bool HasExplicitPassThrough { get; set; } // 是否已有明确的过券对手(发/请求/固收代码)
        public DateTime? TradeDate { get; set; }         // 指令中解析出的委托/交易日期(基准日)，未提及则为 null
        public DateTime? SettlementDate { get; set; }    // 最终结算/交割日期 = 基准日 + (T+1 ? 1 : 0)
        public string RemarkRaw { get; set; }            // 原始备注列，用于拆单识别
        public string TailCombinedRaw { get; set; }      // 对手+备注合并原文，兼容空格分隔拆单

        public TradeRecord()
        {
            TargetSheet = SheetTarget.NetPrice;
            ProductName = "";
            Direction = "";
            BondCode = "";
            BondShortName = "";
            YieldDisplay = "";
            ClearingSpeed = "T+0";
            Counterparty = "";
            TraderOrSeatCode = "";
            AgreementNo = "";
            AccountNo = "";
            StatusNote = "";
            RawSource = "";
            RemarkRaw = "";
            TailCombinedRaw = "";
        }

        public TradeRecord Clone()
        {
            return (TradeRecord)MemberwiseClone();
        }
    }

    public class LookupResult
    {
        public bool Found { get; set; }
        public string InstitutionName { get; set; }
        public string MatchDetail { get; set; }
    }

    public class WriteResult
    {
        public int NetPriceCount { get; set; }
        public int YieldCount { get; set; }
        public int ExerciseYieldCount { get; set; }
        public string WorkbookName { get; set; }
        public bool Saved { get; set; }
        public List<string> Details { get; set; }

        public WriteResult()
        {
            Details = new List<string>();
        }

        public int TotalCount
        {
            get { return NetPriceCount + YieldCount + ExerciseYieldCount; }
        }
    }

    public class ClearResult
    {
        public string WorkbookName { get; set; }
        public int NetPriceClearedRows { get; set; }
        public int YieldClearedRows { get; set; }
        public int ExerciseYieldClearedRows { get; set; }
        public int RestoredDateFormulas { get; set; }
        public bool Saved { get; set; }

        public int TotalClearedRows
        {
            get { return NetPriceClearedRows + YieldClearedRows + ExerciseYieldClearedRows; }
        }
    }

    public class ElementRowRecord
    {
        public bool IsBlankRow { get; set; }
        public string TraderName { get; set; }       // 交易员 (4列输入时的第1列，同步给功能3的B列)
        public string ProductName { get; set; }      // A列: 产品
        public string Direction { get; set; }        // B列: 交易方向 (买入/卖出/缴款/分销/回售)
        public string RawElement { get; set; }       // C列: 要素原文
        public string BondCode { get; set; }         // H列: 代码
        public double? FaceAmount { get; set; }      // I列: 票面金额 (万元)
        public string YieldDisplay { get; set; }     // J列: 收益率 (如 1.8 / 2.003 / 1.69行权)
        public double? YieldValue { get; set; }      // 数值收益率 (用于校验)
        public bool IsExerciseYield { get; set; }    // 是否行权收益率
        public double? NetPrice { get; set; }        // K列: 净价 (仅显式给出时填)
        public string ClearingSpeedTag { get; set; } // L列: 仅银行间T+1填 "(+1)"，其余留空
        public string ClearingSpeedRaw { get; set; } // 内部原始清算速度 T+0 / T+1
        public DateTime? TradeDate { get; set; }     // 解析出的交易/委托日期
        public DateTime? SettlementDate { get; set; }// 交割日期 = 基准日 + (T+1 ? 1 : 0)
        public double? CachedSettlementAmount { get; set; } // Sheet2 计算出的结算金额缓存 (可选)
        public bool HasWarning { get; set; }
        public string StatusNote { get; set; }

        public ElementRowRecord()
        {
            TraderName = "";
            ProductName = "";
            Direction = "";
            RawElement = "";
            BondCode = "";
            YieldDisplay = "";
            ClearingSpeedTag = "";
            ClearingSpeedRaw = "T+0";
            StatusNote = "";
        }
    }

    public class ElementWriteResult
    {
        public string WorkbookName { get; set; }
        public string SheetName { get; set; }
        public int DataRowCount { get; set; }
        public int TotalRowCount { get; set; }
        public int StartRow { get; set; }
        public int EndRow { get; set; }
        public bool Saved { get; set; }
        public List<string> Details { get; set; }

        public ElementWriteResult()
        {
            Details = new List<string>();
        }
    }
}
