using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace BondTradeFiller
{
    public class TradeParser
    {
        private readonly CounterpartyLookup _lookup;

        // Common institution abbreviations/keywords not always ending in 证券/银行
        private static readonly string[] ExtraKnownInstitutions = new[]
        {
            "国泰海通", "中金公司", "中信建投", "申万宏源", "国联民生", "华安财保资产",
            "人寿养老保险", "做市待定", "中金财富", "东方花旗", "摩根大通", "汇丰前海",
            "野村东方", "金圆统一", "证金公司", "申宏承销", "一创承销", "国联保荐",
            "平安资管", "泰康资产", "国寿资产", "太保资产", "人保资产", "中邮理财",
            "上银理财", "浦银理财", "招银理财", "建信理财", "工银理财", "农银理财",
            "中银理财", "交银理财", "光大理财", "兴银理财", "信银理财", "民生理财",
            "华夏理财", "平安理财", "宁银理财", "苏银理财", "杭银理财", "南银理财"
        };

        // Complete own-account product families (longest first so specific prefixes match before shorter ones)
        private static readonly string[] OwnProductPrefixes = new[]
        {
            "系列A日日盈", "日日盈示例", "固收策略", "固收示例", "稳享A",
            "策略A", "稳盈A", "稳享B", "策略B", "策略C",
            "至诚示例", "纯债示例", "海盛稳享", "海派稳健", "海派稳利",
            "华夏策略", "山城瑞丰", "日日盈", "步步晟", "产品示例",
            "尊A", "尊B", "尊C", "尊D", "尊E", "尊F",
            "稳健示例", "工享", "鸿鹄", "稳裕", "汇川", "汇盈",
            "丰润", "睿盈", "稳享"
        };

        private static readonly Regex RxBondCodeWithSuffix = new Regex(@"(?<![A-Za-z0-9])(\d{6,9}\.(?:IB|SH|SZ))(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxFixedIncomeCode = new Regex(@"(?<![A-Za-z0-9])(i02\d{5,7}|i\d{9}|Z\d{5})(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxAgreementNo = new Regex(@"(?<!违)(?:约定号|约)\s*[:：#]?\s*(\d{2,10}|[A-Za-z0-9]{3,10})", RegexOptions.Compiled);
        private static readonly Regex RxTransferSeparator = new Regex(@"(?:\s+to\s+|\s*出给\s*|\s*->\s*|\s*→\s*)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxBondShortNameToken = new Regex(@"^\d{2}[\u4e00-\u9fa5].*(?:\d{2}|CD|MTN|SCP|CP|PPN|EB|G\d|D\d|Y\d|BC|二级|永续|国开|国债|农发|进出)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxBondShortNameInline = new Regex(@"(?<![\u4e00-\u9fa5A-Za-z0-9])\d{2}[\u4e00-\u9fa5A-Za-z0-9()（）]{1,18}?(?:CD|MTN|SCP|CP|PPN|EB|BC|二级资本债|永续债|金融债|三农债|国开|国债|农发|进出)\d*[A-Za-z0-9()（）]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxCounterpartyLabel = new Regex(@"(?:交易对手方?|对手方|对手)\s*[:：]?\s*", RegexOptions.Compiled);
        private static readonly Regex RxSzSeatCode = new Regex(@"(?:交易单元|席位号?|对方席位)\s*[:：]?\s*([A-Za-z0-9]{4,10})|(?<![A-Za-z0-9])(04SE\d{4})(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxSzAccountNo = new Regex(@"(?:证券账号|股东账号|账户|账号)\s*[:：]?\s*([A-Za-z0-9]{8,16})|(?<![A-Za-z0-9])(36\d{8})(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxClearingSpeed = new Regex(@"(?<![A-Za-z0-9])(?:T|\d{1,2}[./-]\d{1,2}|\d{1,2}月\d{1,2}[日号]?|今[日天]|明[日天])\+([01])(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxTenorToken = new Regex(@"^\d+(?:\.\d+)?[YyDdMm](?:[+＋](?:\d+(?:\.\d+)?|[Nn])[YyDdMm])*(?:[\(（][^\)）]*[\)）])?$", RegexOptions.Compiled);
        private static readonly Regex RxRatingToken = new Regex(@"^(?:AAA|AA\+|AA-|AA|A\+|A-|A-1|A)$", RegexOptions.Compiled);
        private static readonly Regex RxCompactDate = new Regex(@"^20\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$", RegexOptions.Compiled);
        private static readonly Regex RxStandaloneDirHeader = new Regex(@"^(?:[\(（【]?\d+[\)）】.、]?\s*)?(?:明日|明天|今日|今天|T\+[01]|本方)?(买入|卖出|回售)[：:]?$", RegexOptions.Compiled);
        private static readonly Regex RxPassThroughTrigger = new Regex(@"(?:【请求】\s*(?:发给|发)?|请求\s*(?:发给|发)?|(?:国利|国际|中诚|上田|平安|信唐)发|发给|(?:^|[\s,，；;】])发(?=\s*[\u4e00-\u9fa5]))", RegexOptions.Compiled);
        private static readonly Regex RxMergeOrder = new Regex(@"(?:合单|合并)(?:\s*(\d+(?:\.\d+)?)\s*(k|K|千|万|w|W|亿)?)?", RegexOptions.Compiled);

        public TradeParser(CounterpartyLookup lookup)
        {
            _lookup = lookup ?? new CounterpartyLookup();
        }

        public List<TradeRecord> Parse(string rawText)
        {
            List<TradeRecord> results = new List<TradeRecord>();
            if (string.IsNullOrWhiteSpace(rawText)) return results;

            string normalized = NormalizeInput(rawText);
            string[] lines = normalized.Split('\n');
            string currentBlockProduct = "";
            string currentBlockDirection = "";
            string currentBlockCounterparty = "";
            string currentBlockClearingSpeed = "";
            DateTime? currentBlockDate = null;

            foreach (string rawLine in lines)
            {
                string line = rawLine.Trim();
                if (string.IsNullOrEmpty(line)) continue;

                // Ignore @ mentions and obvious chat/broker footer lines
                if (line.StartsWith("@") || line.StartsWith("＠")) continue;
                if (line.StartsWith("询价") || line.StartsWith("经纪人") || line.StartsWith("联系人")) continue;

                // Ignore table header lines
                if (IsHeaderLine(line)) continue;

                // Ignore pure section marker lines
                if (line == "现券" || line == "现券交易" || line == "新增" || line == "成交" || line == "明细") continue;

                // Check for a trailing bulk clearing-speed line (e.g. "都是T+1", "全部T+1", "均T+1", "以上都是T+1", "统一T+1")
                Match mBulkClear = Regex.Match(line, @"^(?:以上|上面|这几笔|这笔)?(?:都|全|全部|均|统一|一律)?(?:是|按|走|改|改为)?\s*T\s*\+\s*([01])\s*[。！!，,；;]?$", RegexOptions.IgnoreCase);
                if (mBulkClear.Success && line.Length <= 16)
                {
                    string bulkCs = "T+" + mBulkClear.Groups[1].Value;
                    bool hasQualifier = Regex.IsMatch(line, @"(?:都|全|全部|均|统一|一律|以上|上面|是|按|走|改)");
                    if (hasQualifier && results.Count > 0)
                    {
                        for (int k = results.Count - 1; k >= 0; k--)
                        {
                            TradeRecord prevRec = results[k];
                            if (!string.IsNullOrEmpty(currentBlockProduct)
                                && !string.IsNullOrEmpty(prevRec.ProductName)
                                && prevRec.ProductName != currentBlockProduct)
                            {
                                break;
                            }
                            prevRec.ClearingSpeed = bulkCs;
                            ApplyDateAndComputeSettlement(prevRec, prevRec.RawSource ?? "", currentBlockDate);
                        }
                        continue;
                    }
                    currentBlockClearingSpeed = bulkCs;
                    continue;
                }

                // Check for a standalone clearing speed / date header line (e.g. "12.26+0", "12.25+1", "T+1", "2026-12-26", "12.26")
                string standaloneClear, standaloneClearRem;
                if (TryParseClearingSpeedToken(line, out standaloneClear, out standaloneClearRem) && string.IsNullOrEmpty(standaloneClearRem))
                {
                    currentBlockClearingSpeed = standaloneClear;
                    DateTime? hdrDate = ExtractExplicitDateFromText(line);
                    currentBlockDate = hdrDate;
                    continue;
                }
                DateTime? onlyDate = TryParseStandaloneDateHeader(line);
                if (onlyDate.HasValue)
                {
                    currentBlockDate = onlyDate;
                    continue;
                }

                // Check for a block metadata header/footer line:
                // e.g. "策略A14号：", "策略A48号买入", "明日卖出   固收策略5  做市明天给"
                string blockProd;
                string blockDir;
                string blockCp;
                DateTime? blockDate;
                if (TryParseBlockMetaLine(line, out blockProd, out blockDir, out blockCp, out blockDate))
                {
                    bool isNumberedForwardHeader = Regex.IsMatch(line, @"^[\(（【]?\d+[\)）】.、]");
                    bool backfilledAny = !isNumberedForwardHeader && BackfillPrecedingIncompleteBlock(results, blockProd, blockDir, blockCp, blockDate);
                    if (backfilledAny)
                    {
                        // Used as a trailing footer for the preceding block; reset so it doesn't bleed into the next unrelated block
                        currentBlockProduct = "";
                        currentBlockDirection = "";
                        currentBlockCounterparty = "";
                        currentBlockClearingSpeed = "";
                        currentBlockDate = null;
                    }
                    else
                    {
                        currentBlockProduct = blockProd;
                        currentBlockDirection = blockDir;
                        currentBlockCounterparty = blockCp;
                        if (blockDate.HasValue) currentBlockDate = blockDate;
                    }
                    continue;
                }

                // Try natural language format first (e.g. "本方买入 163123.SH ...")
                if (IsNaturalLanguageTradeLine(line))
                {
                    TradeRecord rec = ParseNaturalLanguageLine(line, currentBlockProduct);
                    if (rec != null)
                    {
                        if (!string.IsNullOrEmpty(currentBlockClearingSpeed) && !RxClearingSpeed.IsMatch(line))
                            rec.ClearingSpeed = currentBlockClearingSpeed;
                        ApplyDateAndComputeSettlement(rec, line, currentBlockDate);
                        ApplyBlockCounterpartyIfNeeded(rec, currentBlockCounterparty);
                        results.Add(rec);
                        continue;
                    }
                }

                // Try structured table or broker-deal row (Tab or Space separated)
                TradeRecord tableRec = TryParseTableLine(line, currentBlockProduct, currentBlockDirection, currentBlockClearingSpeed);
                if (tableRec != null)
                {
                    ApplyDateAndComputeSettlement(tableRec, line, currentBlockDate);
                    ApplyBlockCounterpartyIfNeeded(tableRec, currentBlockCounterparty);
                    results.Add(tableRec);
                    continue;
                }

                // Check if this is a supplementary line belonging to the previous trade
                // e.g. "约定号569", "中信证券：i020000002", or "阳光金创盈乐享12期 i020000006 to 策略A36号买入"
                if (results.Count > 0 && !RxBondCodeWithSuffix.IsMatch(line) && IsSupplementaryLine(line))
                {
                    ApplySupplementaryInfo(results[results.Count - 1], line);
                    continue;
                }

                // Universal order-independent fallback (handles arbitrary column order, mixed spaces+tabs, and partial fields)
                TradeRecord anyRec = TryParseOrderIndependentLine(line, currentBlockProduct, currentBlockDirection, currentBlockClearingSpeed);
                if (anyRec != null)
                {
                    ApplyDateAndComputeSettlement(anyRec, line, currentBlockDate);
                    ApplyBlockCounterpartyIfNeeded(anyRec, currentBlockCounterparty);
                    results.Add(anyRec);
                    continue;
                }
            }

            return ConsolidateMergeOrders(ExpandSplitOrders(results));
        }

        private class SplitLeg
        {
            public double Amount;
            public string Counterparty;
            public string FiCode;
            public string AgreementNo;
            public bool HasWarning;
            public string Detail;
        }

        private List<TradeRecord> ExpandSplitOrders(List<TradeRecord> records)
        {
            if (records == null || records.Count == 0) return records;
            List<TradeRecord> expanded = new List<TradeRecord>();

            foreach (TradeRecord rec in records)
            {
                List<TradeRecord> split = TryExpandSplitOrder(rec);
                if (split != null && split.Count >= 2)
                {
                    expanded.AddRange(split);
                }
                else
                {
                    expanded.Add(rec);
                }
            }

            return expanded;
        }

        private List<TradeRecord> TryExpandSplitOrder(TradeRecord rec)
        {
            if (rec == null || rec.IsMergeOrder) return null;

            // Try RemarkRaw first (cleanest for tab-separated rows), then fall back to TailCombinedRaw (for space-separated rows)
            List<SplitLeg> legs = TryParseSplitLegsFromText(rec.RemarkRaw);
            if (legs == null && !string.IsNullOrWhiteSpace(rec.TailCombinedRaw)
                && !string.Equals(rec.TailCombinedRaw, rec.RemarkRaw, StringComparison.Ordinal))
            {
                legs = TryParseSplitLegsFromText(rec.TailCombinedRaw);
            }

            if (legs == null || legs.Count < 2) return null;

            double sumAmt = legs.Sum(x => x.Amount);
            bool hasOrigAmt = rec.FaceAmount.HasValue;
            bool sumMatches = !hasOrigAmt || Math.Abs(sumAmt - rec.FaceAmount.Value) < 1e-6;
            bool anyLegHasFi = legs.Any(x => !string.IsNullOrEmpty(x.FiCode));
            bool anyLegHasAgr = legs.Any(x => !string.IsNullOrEmpty(x.AgreementNo));

            List<TradeRecord> result = new List<TradeRecord>();
            for (int i = 0; i < legs.Count; i++)
            {
                SplitLeg leg = legs[i];
                TradeRecord clone = rec.Clone();
                clone.FaceAmount = leg.Amount;
                clone.Counterparty = leg.Counterparty;
                if (anyLegHasFi) clone.TraderOrSeatCode = leg.FiCode ?? "";
                if (anyLegHasAgr) clone.AgreementNo = leg.AgreementNo ?? "";
                clone.HasExplicitPassThrough = true;

                if (sumMatches)
                {
                    clone.StatusNote = string.Format("拆单({0}/{1}，核对一致)", i + 1, legs.Count);
                    clone.HasWarning = leg.HasWarning;
                }
                else
                {
                    clone.StatusNote = string.Format("拆单({0}/{1}，合计{2}万与原面额{3}万不一致，请核对)",
                        i + 1, legs.Count, FormatNumberCompact(sumAmt), FormatNumberCompact(rec.FaceAmount.Value));
                    clone.HasWarning = true;
                }
                AnnotateMissingFields(clone);
                result.Add(clone);
            }

            return result;
        }

        private List<SplitLeg> TryParseSplitLegsFromText(string text)
        {
            string remark = (text ?? "").Trim();
            if (string.IsNullOrEmpty(remark)) return null;

            // Mode A: Explicit separator (;, ；, ,, ，, /, +, 、) -> e.g. "3k 申港证券;2k 国海证券", "申港证券3000万，国海证券2000万"
            string[] parts = remark.Split(new[] { ';', '；', ',', '，', '/', '+', '、' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length >= 2)
            {
                List<SplitLeg> parsedLegs = new List<SplitLeg>();
                bool allValid = true;
                foreach (string rawPart in parts)
                {
                    string p = rawPart.Trim();
                    if (string.IsNullOrEmpty(p)) continue;
                    SplitLeg leg = TryParseSplitLeg(p);
                    if (leg == null)
                    {
                        allValid = false;
                        break;
                    }
                    parsedLegs.Add(leg);
                }
                if (allValid && parsedLegs.Count >= 2)
                {
                    return parsedLegs;
                }
            }

            // Mode B1: Space-separated "<amount with unit> <counterparty>" pairs without punctuation (e.g. "3k 申港证券 2k 国海证券")
            MatchCollection mcAmtFirst = Regex.Matches(remark, @"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*(k|K|千|万元|万|w|W|亿元|亿)\s*([^\d;；,，/+、]+)");
            if (mcAmtFirst.Count >= 2)
            {
                List<SplitLeg> parsedLegs = new List<SplitLeg>();
                foreach (Match m in mcAmtFirst)
                {
                    SplitLeg leg = TryParseSplitLeg(m.Value.Trim());
                    if (leg != null) parsedLegs.Add(leg);
                }
                if (parsedLegs.Count >= 2)
                {
                    return parsedLegs;
                }
            }

            // Mode B2: Space-separated "<counterparty> <amount with unit>" pairs without punctuation (e.g. "申港证券3k 国海证券2k")
            MatchCollection mcInstFirst = Regex.Matches(remark, @"([^\d\s;；,，/+、]+)\s*(\d+(?:\.\d+)?)\s*(k|K|千|万元|万|w|W|亿元|亿)(?![A-Za-z0-9])");
            if (mcInstFirst.Count >= 2)
            {
                List<SplitLeg> parsedLegs = new List<SplitLeg>();
                foreach (Match m in mcInstFirst)
                {
                    SplitLeg leg = TryParseSplitLeg(m.Value.Trim());
                    if (leg != null) parsedLegs.Add(leg);
                }
                if (parsedLegs.Count >= 2)
                {
                    return parsedLegs;
                }
            }

            return null;
        }

        private SplitLeg TryParseSplitLeg(string part)
        {
            if (string.IsNullOrWhiteSpace(part)) return null;

            // Remove QQ / agreement / fixed-income codes before scanning for the split amount
            string agrNo = "";
            Match mAgr = RxAgreementNo.Match(part);
            if (mAgr.Success) agrNo = mAgr.Groups[1].Value;

            string fiCode = "";
            Match mFi = RxFixedIncomeCode.Match(part);
            if (mFi.Success) fiCode = mFi.Groups[1].Value;

            string forAmt = Regex.Replace(part, @"[（(]\s*QQ[^）)]*[）)]", " ", RegexOptions.IgnoreCase);
            forAmt = Regex.Replace(forAmt, @"QQ\s*[:：]?\s*\d+", " ", RegexOptions.IgnoreCase);
            forAmt = RxAgreementNo.Replace(forAmt, " ");
            forAmt = RxFixedIncomeCode.Replace(forAmt, " ");

            // Match amount with unit first (e.g. 3k, 2K, 1.5k, 3千, 3000万, 3000w, 0.3亿), then plain number >= 100
            double amt = 0;
            bool hasAmt = false;
            string forInst = forAmt;

            Match mUnitAmt = Regex.Match(forAmt, @"(?<![A-Za-z0-9.])(\d+(?:,\d{3})*(?:\.\d+)?)\s*(k|K|千|万元|万|w|W|亿元|亿)(?![A-Za-z0-9])");
            if (mUnitAmt.Success)
            {
                double v;
                if (TryParseNumber(mUnitAmt.Groups[1].Value, out v))
                {
                    string u = mUnitAmt.Groups[2].Value;
                    if (u.Equals("k", StringComparison.OrdinalIgnoreCase) || u == "千") v *= 1000.0;
                    else if (u.StartsWith("亿")) v *= 10000.0;
                    amt = v;
                    hasAmt = true;
                    forInst = forAmt.Remove(mUnitAmt.Index, mUnitAmt.Length).Trim();
                }
            }
            else
            {
                Match mPlainAmt = Regex.Match(forAmt, @"(?<![A-Za-z0-9.])(\d+(?:,\d{3})*(?:\.\d+)?)(?![A-Za-z0-9.])");
                if (mPlainAmt.Success)
                {
                    double v;
                    if (TryParseNumber(mPlainAmt.Groups[1].Value, out v) && v >= 100.0)
                    {
                        amt = v;
                        hasAmt = true;
                        forInst = forAmt.Remove(mPlainAmt.Index, mPlainAmt.Length).Trim();
                    }
                }
            }

            if (!hasAmt || amt <= 0) return null;

            // Resolve counterparty via fiCode first, then institution name
            string inst = "";
            bool warn = false;
            string detail = "";
            if (!string.IsNullOrEmpty(fiCode))
            {
                LookupResult lr = _lookup.LookupByCode(fiCode);
                if (lr.Found)
                {
                    inst = lr.InstitutionName;
                    detail = lr.MatchDetail;
                }
                else
                {
                    inst = ExtractInstitutionName(forInst);
                    warn = true;
                }
            }
            else
            {
                inst = ExtractInstitutionName(forInst);
            }

            if (string.IsNullOrEmpty(inst)) return null;

            return new SplitLeg
            {
                Amount = amt,
                Counterparty = inst,
                FiCode = fiCode,
                AgreementNo = agrNo,
                HasWarning = warn,
                Detail = detail
            };
        }

        private static List<TradeRecord> ConsolidateMergeOrders(List<TradeRecord> records)
        {
            if (records == null || records.Count == 0) return records;

            List<TradeRecord> output = new List<TradeRecord>();
            Dictionary<string, int> mergeGroupToOutIdx = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            Dictionary<int, int> mergeCounts = new Dictionary<int, int>();

            foreach (TradeRecord rec in records)
            {
                if (!rec.IsMergeOrder)
                {
                    output.Add(rec);
                    continue;
                }

                string priceKey = rec.TargetSheet == SheetTarget.NetPrice
                    ? (rec.NetPrice.HasValue ? FormatNumberCompact(rec.NetPrice.Value) : "")
                    : (rec.YieldValue.HasValue ? FormatNumberCompact(rec.YieldValue.Value) : rec.YieldDisplay);

                string declKey = rec.MergeDeclaredTotal.HasValue
                    ? FormatNumberCompact(rec.MergeDeclaredTotal.Value)
                    : "";

                string settleKey = rec.SettlementDate.HasValue
                    ? rec.SettlementDate.Value.ToString("yyyyMMdd")
                    : "";

                string key = string.Join("|", new[]
                {
                    ((int)rec.TargetSheet).ToString(),
                    rec.ProductName ?? "",
                    rec.Direction ?? "",
                    rec.BondCode ?? "",
                    priceKey,
                    rec.ClearingSpeed ?? "",
                    settleKey,
                    rec.Counterparty ?? "",
                    rec.TraderOrSeatCode ?? "",
                    rec.AgreementNo ?? "",
                    rec.AccountNo ?? "",
                    declKey
                });

                int existingIdx;
                if (mergeGroupToOutIdx.TryGetValue(key, out existingIdx))
                {
                    TradeRecord target = output[existingIdx];
                    double prevAmt = target.FaceAmount.HasValue ? target.FaceAmount.Value : 0.0;
                    double addAmt = rec.FaceAmount.HasValue ? rec.FaceAmount.Value : 0.0;
                    target.FaceAmount = prevAmt + addAmt;
                    mergeCounts[existingIdx] = mergeCounts[existingIdx] + 1;
                }
                else
                {
                    int newIdx = output.Count;
                    output.Add(rec);
                    mergeGroupToOutIdx[key] = newIdx;
                    mergeCounts[newIdx] = 1;
                }
            }

            // Annotate merged records and validate against declared merge total (e.g. 合单5k -> 5000)
            foreach (KeyValuePair<int, int> kv in mergeCounts)
            {
                TradeRecord rec = output[kv.Key];
                int cnt = kv.Value;
                double sum = rec.FaceAmount.HasValue ? rec.FaceAmount.Value : 0.0;

                if (cnt >= 2)
                {
                    if (rec.MergeDeclaredTotal.HasValue)
                    {
                        double decl = rec.MergeDeclaredTotal.Value;
                        if (Math.Abs(sum - decl) < 1e-6)
                        {
                            rec.StatusNote = string.Format("合单已合并({0}笔->{1}万，核对一致)", cnt, FormatNumberCompact(sum));
                        }
                        else
                        {
                            rec.StatusNote = string.Format("合单已合并({0}笔->{1}万，与标注{2}万不一致，请核对)",
                                cnt, FormatNumberCompact(sum), FormatNumberCompact(decl));
                            rec.HasWarning = true;
                        }
                    }
                    else
                    {
                        rec.StatusNote = string.Format("合单已合并({0}笔->{1}万)", cnt, FormatNumberCompact(sum));
                    }
                }
                else if (rec.MergeDeclaredTotal.HasValue && Math.Abs(sum - rec.MergeDeclaredTotal.Value) >= 1e-6)
                {
                    rec.StatusNote = string.Format("标注合单{0}万，本次仅1笔({1}万)，请核对",
                        FormatNumberCompact(rec.MergeDeclaredTotal.Value), FormatNumberCompact(sum));
                    rec.HasWarning = true;
                }
            }

            return output;
        }

        private bool TryParseBlockMetaLine(string line, out string productName, out string direction, out string counterparty, out DateTime? blockDate)
        {
            productName = "";
            direction = "";
            counterparty = "";
            blockDate = null;

            if (line.Length > 60) return false;
            // Allow wrapped bracket headers like "【示例产品1号12/29+0买入1笔】" ONLY if they contain an own-account product name
            bool isWrappedHeader = (line.StartsWith("【") && line.EndsWith("】")) || (line.StartsWith("[") && line.EndsWith("]"));
            if ((line.StartsWith("【") || line.StartsWith("[")) && !isWrappedHeader) return false;
            if (isWrappedHeader && string.IsNullOrEmpty(ExtractOwnProductFromWrappedHeader(line))) return false;
            if (Regex.IsMatch(line, @"(?:约定号|账号|席位|交易单元|询价)")) return false;
            if (RxTransferSeparator.IsMatch(line)) return false;
            if (Regex.IsMatch(line, @"\d{6,9}")) return false;
            if (RxFixedIncomeCode.IsMatch(line)) return false;

            string trimmed = line.Trim('【', '】', '[', ']', '：', ':', ' ', '\t');
            if (string.IsNullOrEmpty(trimmed)) return false;

            blockDate = ExtractExplicitDateFromText(trimmed);

            if (isWrappedHeader)
            {
                string ownProd = ExtractOwnProductFromWrappedHeader(trimmed);
                if (!string.IsNullOrEmpty(ownProd))
                {
                    productName = ownProd;
                    Match mDirW = Regex.Match(trimmed, @"(买入|卖出|回售)");
                    if (mDirW.Success) direction = mDirW.Groups[1].Value;
                    return true;
                }
            }

            // Case 0: Standalone direction header line (e.g. "2）买入", "1) 卖出", "明日买入")
            Match mOnlyDir = RxStandaloneDirHeader.Match(trimmed);
            if (mOnlyDir.Success)
            {
                direction = mOnlyDir.Groups[1].Value;
                return true;
            }

            // Case 1: Simple single-token product header (e.g. "策略A14号：", "策略A48号买入", "纯债示例1号今日卖出，担保交收：")
            Match mSimpleDir = Regex.Match(trimmed, @"^(.+?(?:号|\d))[\s：:]*(?:明日|明天|今日|今天|T\+[01]|本方)?(买入|卖出|回售|买|卖)(?:[，,；;\s]*(?:担保交收|非担保交收|大宗交易?|协议交易?|竞价交易?|辛苦.*|请发.*))?$");
            if (mSimpleDir.Success && !trimmed.Contains(" "))
            {
                productName = CleanProductName(mSimpleDir.Groups[1].Value);
                direction = NormalizeDirection(mSimpleDir.Groups[2].Value);
                return !string.IsNullOrEmpty(productName);
            }

            if (!trimmed.Contains(" ") && !trimmed.Contains("\t"))
            {
                if (Regex.IsMatch(trimmed, @"(?:买入|卖出|回售)")) return false;
                bool endsWithColon = line.EndsWith("：") || line.EndsWith(":");
                if (endsWithColon || trimmed.Contains("号") || Regex.IsMatch(trimmed, @"^[\u4e00-\u9fa5]{2,16}\d{1,4}$"))
                {
                    productName = CleanProductName(trimmed);
                    return !string.IsNullOrEmpty(productName);
                }
                return false;
            }

            // Case 2: Multi-token block header/footer line (e.g. "明日卖出   固收策略5  做市明天给", "策略A48号 买入 发中信证券")
            string[] tokens = trimmed.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            List<string> leftover = new List<string>();

            foreach (string rawTok in tokens)
            {
                string tok = rawTok.Trim('：', ':', '，', ',');
                if (string.IsNullOrEmpty(tok)) continue;

                // Check direction token (e.g. "明日卖出", "今日买入", "明天卖出", "买入", "卖出", "回售")
                Match mDirTok = Regex.Match(tok, @"^(?:明日|明天|今日|今天|T\+[01]|本方)?(买入|卖出|回售)$");
                if (mDirTok.Success && string.IsNullOrEmpty(direction))
                {
                    direction = mDirTok.Groups[1].Value;
                    continue;
                }

                // Check market-maker / TBD counterparty (e.g. "做市明天给", "做市待定", "做市另给", "做市")
                if (Regex.IsMatch(tok, @"^做市.*$") || tok == "待定")
                {
                    counterparty = "做市待定";
                    continue;
                }

                // Check product token (e.g. "固收策略5", "示例信托-尊A15号", "策略A48号")
                if (string.IsNullOrEmpty(productName)
                    && (tok.StartsWith("示例信托")
                        || (tok.Contains("号") && !tok.Contains("理财") && !tok.Contains("管理人"))
                        || Regex.IsMatch(tok, @"^[\u4e00-\u9fa5]{2,16}\d{1,4}$")))
                {
                    // Check if direction is glued to product (e.g. "策略A48号买入")
                    Match mGlued = Regex.Match(tok, @"^(.+?(?:号|\d))(买入|卖出|回售|买|卖)$");
                    if (mGlued.Success)
                    {
                        productName = CleanProductName(mGlued.Groups[1].Value);
                        if (string.IsNullOrEmpty(direction)) direction = NormalizeDirection(mGlued.Groups[2].Value);
                    }
                    else
                    {
                        productName = CleanProductName(tok);
                    }
                    continue;
                }

                leftover.Add(tok);
            }

            // Check leftover tokens for pass-through counterparty (e.g. "发中信证券", "请求华泰证券")
            if (string.IsNullOrEmpty(counterparty) && leftover.Count > 0)
            {
                string rem = string.Join(" ", leftover);
                if (RxPassThroughTrigger.IsMatch(rem))
                {
                    Match mPt = RxPassThroughTrigger.Match(rem);
                    string inst = ExtractInstitutionName(rem.Substring(mPt.Index + mPt.Length));
                    if (!string.IsNullOrEmpty(inst)) counterparty = inst;
                }
            }

            // Must have extracted a product name (and not look like a full trade sentence with numbers)
            return !string.IsNullOrEmpty(productName);
        }

        private static string ExtractOwnProductFromWrappedHeader(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string inner = text.Trim('【', '】', '[', ']', ' ', '\t');
            string prod;
            if (TryExtractOwnProduct(inner, out prod)) return prod;
            return "";
        }

        private static bool BackfillPrecedingIncompleteBlock(List<TradeRecord> results, string blockProd, string blockDir, string blockCp, DateTime? blockDate)
        {
            if (results == null || results.Count == 0) return false;

            // Check if the immediately preceding trade(s) are missing product name or direction
            int idx = results.Count - 1;
            bool needBackfill = string.IsNullOrEmpty(results[idx].ProductName) || string.IsNullOrEmpty(results[idx].Direction);
            if (!needBackfill) return false;

            int filledCount = 0;
            while (idx >= 0)
            {
                TradeRecord r = results[idx];
                bool missingProd = string.IsNullOrEmpty(r.ProductName);
                bool missingDir = string.IsNullOrEmpty(r.Direction);
                if (!missingProd && !missingDir) break;

                if (missingProd && !string.IsNullOrEmpty(blockProd)) r.ProductName = blockProd;
                if (missingDir && !string.IsNullOrEmpty(blockDir)) r.Direction = blockDir;
                if (!r.TradeDate.HasValue && blockDate.HasValue)
                {
                    r.TradeDate = blockDate;
                    ComputeSettlementDate(r);
                }
                ApplyBlockCounterpartyIfNeeded(r, blockCp);

                // Refresh missing-field warnings after backfill
                RefreshMissingFieldWarning(r);
                filledCount++;
                idx--;
            }

            return filledCount > 0;
        }

        private static void ApplyDateAndComputeSettlement(TradeRecord rec, string line, DateTime? defaultBlockDate)
        {
            if (rec == null) return;
            DateTime? lineDate = ExtractExplicitDateFromText(line);
            if (lineDate.HasValue)
                rec.TradeDate = lineDate;
            else if (defaultBlockDate.HasValue)
                rec.TradeDate = defaultBlockDate;

            ComputeSettlementDate(rec);
        }

        private static void ComputeSettlementDate(TradeRecord rec)
        {
            if (rec == null) return;
            DateTime baseDate = rec.TradeDate.HasValue ? rec.TradeDate.Value.Date : DateTime.Today;
            int addDays = string.Equals(rec.ClearingSpeed, "T+1", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
            rec.SettlementDate = baseDate.AddDays(addDays);
        }

        private static DateTime? TryParseStandaloneDateHeader(string line)
        {
            if (string.IsNullOrWhiteSpace(line) || line.Length > 20) return null;
            string t = line.Trim().TrimEnd(':', '：');
            Match mIso = Regex.Match(t, @"^(20\d{2})[-/](\d{1,2})[-/](\d{1,2})$");
            if (mIso.Success) return TryBuildDate(int.Parse(mIso.Groups[1].Value), int.Parse(mIso.Groups[2].Value), int.Parse(mIso.Groups[3].Value));

            Match mCompact = Regex.Match(t, @"^(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$");
            if (mCompact.Success) return TryBuildDate(int.Parse(mCompact.Groups[1].Value), int.Parse(mCompact.Groups[2].Value), int.Parse(mCompact.Groups[3].Value));

            Match mMd = Regex.Match(t, @"^(1[0-2]|0?[1-9])[./-](3[01]|[12]\d|0?[1-9])$");
            if (mMd.Success) return ResolveMonthDay(int.Parse(mMd.Groups[1].Value), int.Parse(mMd.Groups[2].Value));

            Match mCn = Regex.Match(t, @"^(1[0-2]|0?[1-9])月(3[01]|[12]\d|0?[1-9])[日号]?$");
            if (mCn.Success) return ResolveMonthDay(int.Parse(mCn.Groups[1].Value), int.Parse(mCn.Groups[2].Value));

            return null;
        }

        private static DateTime? ExtractExplicitDateFromText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;

            // 1. YYYY-MM-DD or YYYY/MM/DD
            Match mIso = Regex.Match(text, @"(?<![A-Za-z0-9])(20\d{2})[-/](1[0-2]|0?[1-9])[-/](3[01]|[12]\d|0?[1-9])(?![A-Za-z0-9])");
            if (mIso.Success)
                return TryBuildDate(int.Parse(mIso.Groups[1].Value), int.Parse(mIso.Groups[2].Value), int.Parse(mIso.Groups[3].Value));

            // 2. Compact YYYYMMDD (e.g. 20261226)
            Match mCompact = Regex.Match(text, @"(?<![A-Za-z0-9])(20\d{2})(1[0-2]|0[1-9])(3[01]|[12]\d|0[1-9])(?![A-Za-z0-9])");
            if (mCompact.Success)
                return TryBuildDate(int.Parse(mCompact.Groups[1].Value), int.Parse(mCompact.Groups[2].Value), int.Parse(mCompact.Groups[3].Value));

            // 3. Month.Day+0/+1 or Month/Day+0/+1 or Month-Day+0/+1 (e.g. "12.26+0", "12.25+1", "1.4+0")
            Match mMdPlus = Regex.Match(text, @"(?<![\d.])(1[0-2]|0?[1-9])[./-](3[01]|[12]\d|0?[1-9])\+[01](?![A-Za-z0-9])");
            if (mMdPlus.Success)
                return ResolveMonthDay(int.Parse(mMdPlus.Groups[1].Value), int.Parse(mMdPlus.Groups[2].Value));

            // 4. Chinese month-day (e.g. "12月26日+0", "12月18日")
            Match mCn = Regex.Match(text, @"(1[0-2]|0?[1-9])月(3[01]|[12]\d|0?[1-9])[日号]?(?![\d])");
            if (mCn.Success)
                return ResolveMonthDay(int.Parse(mCn.Groups[1].Value), int.Parse(mCn.Groups[2].Value));

            // 5. Relative date keywords (明日/明天/今日/今天)
            if (Regex.IsMatch(text, @"明[日天](?:\+[01]|买入|卖出|回售)?"))
                return DateTime.Today.AddDays(1);
            if (Regex.IsMatch(text, @"今[日天](?:\+[01]|买入|卖出|回售)?"))
                return DateTime.Today;

            return null;
        }

        private static DateTime? TryBuildDate(int year, int month, int day)
        {
            try { return new DateTime(year, month, day); }
            catch { return null; }
        }

        private static DateTime? ResolveMonthDay(int month, int day)
        {
            DateTime today = DateTime.Today;
            DateTime? cand = TryBuildDate(today.Year, month, day);
            if (!cand.HasValue) return null;

            // Handle year-end rollover (e.g., today is 2026-12-25 and message says "1.4+0" -> 2027-01-04)
            if (cand.Value < today.AddDays(-180))
            {
                DateTime? nextYear = TryBuildDate(today.Year + 1, month, day);
                if (nextYear.HasValue) return nextYear;
            }
            else if (cand.Value > today.AddDays(180))
            {
                DateTime? prevYear = TryBuildDate(today.Year - 1, month, day);
                if (prevYear.HasValue) return prevYear;
            }
            return cand;
        }

        private static void ApplyBlockCounterpartyIfNeeded(TradeRecord rec, string blockCp)
        {
            if (rec == null || string.IsNullOrEmpty(blockCp)) return;
            if (!rec.HasExplicitPassThrough)
            {
                rec.Counterparty = blockCp;
                rec.HasExplicitPassThrough = true;
                rec.StatusNote = "过券对手(取自汇总行)";
                rec.HasWarning = false;
            }
        }

        private static void RefreshMissingFieldWarning(TradeRecord rec)
        {
            // Strip any prior "；缺:..." or "缺:..." suffix and recompute
            if (!string.IsNullOrEmpty(rec.StatusNote))
            {
                rec.StatusNote = Regex.Replace(rec.StatusNote, @"(?:；)?缺:[^；]*$", "").Trim();
            }
            rec.HasWarning = false;
            AnnotateMissingFields(rec);
        }

        private static string NormalizeInput(string raw)
        {
            string s = raw.Replace("\r\n", "\n").Replace("\r", "\n");
            s = s.Replace("\u00A0", " ").Replace("\u3000", " ").Replace("\u200B", "");

            // Split accidentally concatenated messages on the same line:
            // 1. Before "本方买入" / "本方卖出" / "本方回售"
            s = Regex.Replace(s, @"(?<=[^\n])(?=本方(?:买入|卖出|回售))", "\n");
            // 2. Before "序号\t委托日期" or "序号 委托日期"
            s = Regex.Replace(s, @"(?<=[^\n])(?=序号[ \t]+委托日期)", "\n");
            // 3. Before a new numbered row: "<non-digit><1-2 digits><space/tab><YYYY-MM-DD or YYYY/MM/DD><space/tab><买入|卖出|回售>"
            s = Regex.Replace(s, @"(?<=[^\d\n])(?=\d{1,2}[ \t]+20\d{2}[-/]\d{1,2}[-/]\d{1,2}[ \t]+(?:买入|卖出|回售))", "\n");
            // 4. Before a bracketed numbered trade marker like "【1】" / "【2】" concatenated on the same line
            s = Regex.Replace(s, @"(?<=[^\n])(?=【\d{1,2}】)", "\n");
            // 5. Merge spaced "12.26 T+0" / "12.26 t+0" / "12月26日 T+0" into "12.26+0" / "12月26日+0"
            //    so "12.26" is cleanly recognized as date+clearing instead of being mistaken for a yield!
            s = Regex.Replace(s, @"(?<![\d.])((?:1[0-2]|0?[1-9])[./-](?:3[01]|[12]\d|0?[1-9])|(?:1[0-2]|0?[1-9])月(?:3[01]|[12]\d|0?[1-9])[日号]?)[ \t]+[Tt]\+([01])(?![A-Za-z0-9])", "$1+$2");

            return s;
        }

        private static bool IsHeaderLine(string line)
        {
            return (line.Contains("委托日期") && (line.Contains("债券代码") || line.Contains("报价方式") || line.Contains("专户名称")))
                || (line.Contains("产品名称") && line.Contains("交易方向") && line.Contains("代码"));
        }

        private static bool IsNaturalLanguageTradeLine(string line)
        {
            if (Regex.IsMatch(line, @"本方(?:买入|卖出|回售)")) return true;
            return false;
        }

        private TradeRecord ParseNaturalLanguageLine(string line, string defaultProduct)
        {
            TradeRecord rec = new TradeRecord();
            rec.RawSource = line;

            // Direction
            Match mDir = Regex.Match(line, @"(?:本方)?(买入|卖出|回售)|(?:^|\s)(买|卖)(?=\s)");
            if (mDir.Success)
            {
                string rawDir = !string.IsNullOrEmpty(mDir.Groups[1].Value) ? mDir.Groups[1].Value : mDir.Groups[2].Value;
                rec.Direction = NormalizeDirection(rawDir);
            }

            // Bond code
            Match mCode = RxBondCodeWithSuffix.Match(line);
            if (mCode.Success)
            {
                rec.BondCode = mCode.Groups[1].Value.ToUpperInvariant();
            }
            else
            {
                Match mNumCode = Regex.Match(line, @"(?<![A-Za-z0-9])(\d{6,9})(?![A-Za-z0-9.])");
                if (mNumCode.Success) rec.BondCode = mNumCode.Groups[1].Value;
            }

            if (string.IsNullOrEmpty(rec.BondCode)) return null;

            // Amount (万元 / 万 / w / 亿元 / 亿 / 张)
            Match mAmt = Regex.Match(line, @"(\d+(?:,\d{3})*(?:\.\d+)?)\s*(万元|万|w|W|亿元|亿|张)");
            if (mAmt.Success)
            {
                double v;
                if (TryParseNumber(mAmt.Groups[1].Value, out v))
                {
                    string unit = mAmt.Groups[2].Value;
                    if (unit.StartsWith("亿")) v *= 10000.0;
                    else if (unit == "张") v /= 100.0;
                    rec.FaceAmount = v;
                }
            }

            // Price / Yield
            Match mExerciseYield = Regex.Match(line, @"(?:行权收益率|行权)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%?|(\d+(?:\.\d+)?)\s*%?\s*行权");
            Match mYtm = Regex.Match(line, @"(?:到期收益率|收益率|到期)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%?|(\d+(?:\.\d+)?)\s*%?\s*到期|(?<![\d.])(\d{1,2}(?:\.\d+)?)\s*%");
            Match mNetPrice = Regex.Match(line, @"净价\s*[:：]?\s*(\d+(?:\.\d+)?)\s*元?|(\d+(?:\.\d+)?)\s*元?\s*净价");

            if (mExerciseYield.Success)
            {
                string valStr = !string.IsNullOrEmpty(mExerciseYield.Groups[1].Value)
                    ? mExerciseYield.Groups[1].Value
                    : mExerciseYield.Groups[2].Value;
                double y;
                if (TryParseNumber(valStr, out y))
                {
                    rec.YieldValue = y;
                    rec.YieldDisplay = FormatNumberCompact(y) + "行权";
                    rec.TargetSheet = SheetTarget.YieldToExercise;
                }
            }
            else if (mNetPrice.Success)
            {
                string valStr = !string.IsNullOrEmpty(mNetPrice.Groups[1].Value)
                    ? mNetPrice.Groups[1].Value
                    : mNetPrice.Groups[2].Value;
                double p;
                if (TryParseNumber(valStr, out p))
                {
                    rec.NetPrice = p;
                    rec.TargetSheet = SheetTarget.NetPrice;
                }
            }
            else if (mYtm.Success)
            {
                string valStr = !string.IsNullOrEmpty(mYtm.Groups[1].Value)
                    ? mYtm.Groups[1].Value
                    : (!string.IsNullOrEmpty(mYtm.Groups[2].Value) ? mYtm.Groups[2].Value : mYtm.Groups[3].Value);
                double y;
                if (TryParseNumber(valStr, out y))
                {
                    rec.YieldValue = y;
                    rec.YieldDisplay = FormatNumberCompact(y);
                    rec.TargetSheet = SheetTarget.YieldToMaturity;
                }
            }

            if (rec.Direction == "回售")
            {
                rec.TargetSheet = SheetTarget.NetPrice;
            }

            // Clearing speed
            Match mClear = RxClearingSpeed.Match(line);
            rec.ClearingSpeed = mClear.Success ? ("T+" + mClear.Groups[1].Value) : "T+0";

            // Product name (typically contains 示例信托... or ...号...)
            Match mProd = Regex.Match(line, @"(示例信托[^\s【】\[\]]+)");
            if (mProd.Success)
            {
                rec.ProductName = CleanProductName(mProd.Groups[1].Value);
            }
            else
            {
                // Fallback: look for token containing "号" that isn't "约定号..."
                foreach (string tok in line.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    if (tok.Contains("号") && !tok.Contains("约定号") && !tok.Contains("账号"))
                    {
                        rec.ProductName = CleanProductName(tok);
                        break;
                    }
                }
            }
            if (string.IsNullOrEmpty(rec.ProductName) && !string.IsNullOrEmpty(defaultProduct))
            {
                rec.ProductName = defaultProduct;
            }

            // Bond short name (token right after bond code if not amount/price)
            if (mCode.Success)
            {
                string afterCode = line.Substring(mCode.Index + mCode.Length).TrimStart();
                string[] toks = afterCode.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                if (toks.Length > 0 && !Regex.IsMatch(toks[0], @"^\d+(?:\.\d+)?(?:万元|万|亿元|亿|张)$") && !toks[0].StartsWith("净价"))
                {
                    rec.BondShortName = toks[0];
                }
            }

            // Extract counterparty, fixed-income code, agreement no, SZ seat/account
            // Cut the portion after product name / 【空】 if present so product name isn't confused with counterparty
            string cpZone = line;
            int kongIdx = line.IndexOf("【空】");
            if (kongIdx >= 0)
            {
                cpZone = line.Substring(kongIdx + 3).Trim();
            }
            else if (mProd.Success)
            {
                cpZone = line.Substring(mProd.Index + mProd.Length).Trim();
            }

            ExtractCounterpartyAndCodes(rec, "", cpZone);
            AnnotateMissingFields(rec);
            return rec;
        }

        private TradeRecord TryParseTableLine(string line, string defaultProduct, string defaultDirection, string defaultClearingSpeed)
        {
            bool hasTab = line.Contains('\t');
            string[] cols = hasTab
                ? line.Split('\t')
                : line.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);

            if (cols.Length < 2) return null;

            // Find direction column (supports 买入/卖出/回售 and standalone shorthand 买/卖)
            int dirIdx = -1;
            for (int i = 0; i < Math.Min(cols.Length, 6); i++)
            {
                string c = cols[i].Trim();
                if (c == "买入" || c == "卖出" || c == "回售" || c == "买" || c == "卖")
                {
                    dirIdx = i;
                    break;
                }
            }

            // Find bond code column (prefer code with .IB/.SH/.SZ suffix anywhere in first 8 tokens)
            int codeSearchStart = dirIdx >= 0 ? dirIdx + 1 : 0;
            int codeSearchEnd = dirIdx >= 0 ? Math.Min(cols.Length, dirIdx + 6) : Math.Min(cols.Length, 5);
            int codeIdx = -1;
            bool codeHasMarketSuffix = false;
            for (int i = codeSearchStart; i < codeSearchEnd; i++)
            {
                string c = cols[i].Trim();
                if (Regex.IsMatch(c, @"^\d{6,9}\.(?:IB|SH|SZ)$", RegexOptions.IgnoreCase))
                {
                    codeIdx = i;
                    codeHasMarketSuffix = true;
                    break;
                }
            }
            // Fallback: 6-9 digit code without suffix (never match 8-digit compact dates like 20261223)
            if (codeIdx < 0)
            {
                for (int i = codeSearchStart; i < codeSearchEnd; i++)
                {
                    string c = cols[i].Trim();
                    if (Regex.IsMatch(c, @"^\d{6,9}$") && !RxCompactDate.IsMatch(c))
                    {
                        // Guard against mistaking QQ/phone/account/agreement numbers for bond codes when direction is missing
                        if (dirIdx < 0 && string.IsNullOrEmpty(defaultDirection))
                        {
                            if (i > 0 && Regex.IsMatch(cols[i - 1], @"(?:QQ|电话|手机|微信|账号|账户|约定号|席位|交易单元)", RegexOptions.IgnoreCase))
                                continue;
                            // Must have at least one trade clue in the remaining tokens
                            bool hasTradeClue = false;
                            for (int j = i + 1; j < cols.Length; j++)
                            {
                                string tj = cols[j].Trim();
                                string dummyC, dummyR;
                                if (IsNumericOrYieldToken(tj) || IsQuoteTypeToken(tj)
                                    || TryParseClearingSpeedToken(tj, out dummyC, out dummyR)
                                    || RxFixedIncomeCode.IsMatch(tj) || RxPassThroughTrigger.IsMatch(tj)
                                    || tj.Contains("行权") || tj.Contains("到期") || tj.Contains("%") || tj.Contains("万"))
                                {
                                    hasTradeClue = true;
                                    break;
                                }
                            }
                            if (!hasTradeClue) continue;
                        }
                        codeIdx = i;
                        break;
                    }
                }
            }
            if (codeIdx < 0) return null;

            // Even with a market suffix, require at least 1 other token on the line (or direction)
            if (!codeHasMarketSuffix && dirIdx < 0 && string.IsNullOrEmpty(defaultDirection) && cols.Length < 2) return null;

            TradeRecord rec = new TradeRecord();
            rec.RawSource = line;
            rec.Direction = dirIdx >= 0 ? NormalizeDirection(cols[dirIdx].Trim()) : (defaultDirection ?? "");
            rec.BondCode = cols[codeIdx].Trim().ToUpperInvariant();

            // Product name: prefer 示例信托... anywhere on the line (including parenthesized "(示例信托-...)"), then check before codeIdx/dirIdx
            string rawProd = "";
            int prodTokenIdx = -1;
            for (int i = 0; i < cols.Length; i++)
            {
                string ct = cols[i].Trim().Trim('(', ')', '（', '）', '[', ']', '【', '】');
                if (ct.StartsWith("示例信托") && ct != "示例信托" && ct.Length > 4)
                {
                    rawProd = ct;
                    prodTokenIdx = i;
                    break;
                }
            }
            if (string.IsNullOrEmpty(rawProd))
            {
                if (dirIdx >= 0)
                {
                    if (codeIdx - 1 > dirIdx && !string.IsNullOrWhiteSpace(cols[codeIdx - 1]) && !IsTenorOrNonProductToken(cols[codeIdx - 1].Trim()))
                        rawProd = cols[codeIdx - 1].Trim();
                    else if (dirIdx + 1 < codeIdx && !string.IsNullOrWhiteSpace(cols[dirIdx + 1]) && !IsTenorOrNonProductToken(cols[dirIdx + 1].Trim()))
                        rawProd = cols[dirIdx + 1].Trim();
                    else
                    {
                        for (int i = dirIdx - 1; i >= 0; i--)
                        {
                            string ct = cols[i].Trim();
                            if (!string.IsNullOrWhiteSpace(ct) && !IsTenorOrNonProductToken(ct))
                            {
                                rawProd = ct;
                                break;
                            }
                        }
                    }
                }
                else if (codeIdx > 0 && !string.IsNullOrWhiteSpace(cols[codeIdx - 1]) && !IsTenorOrNonProductToken(cols[codeIdx - 1].Trim()))
                {
                    rawProd = cols[codeIdx - 1].Trim();
                }
            }
            string cleanedProd = !string.IsNullOrEmpty(rawProd) ? CleanProductName(rawProd) : "";
            rec.ProductName = !string.IsNullOrEmpty(cleanedProd) ? cleanedProd : (defaultProduct ?? "");

            // Find quote type and clearing speed (supports T+0, T+1, 12.15+0, +0, and glued "+0,请求发万联证券")
            int quoteIdx = -1;
            int clearIdx = -1;
            string parsedClearSpeed = "";
            string clearTailRemainder = "";
            for (int i = codeIdx + 1; i < cols.Length; i++)
            {
                string c = cols[i].Trim();
                if (quoteIdx < 0 && IsQuoteTypeToken(c))
                {
                    quoteIdx = i;
                }
                string normClear;
                string rem;
                if (clearIdx < 0 && TryParseClearingSpeedToken(c, out normClear, out rem))
                {
                    clearIdx = i;
                    parsedClearSpeed = normClear;
                    clearTailRemainder = rem;
                }
            }
            // Also check for T+0/T+1 placed BEFORE codeIdx (e.g. "产品\t卖出\tT+0\t102483722.IB...")
            if (string.IsNullOrEmpty(parsedClearSpeed))
            {
                for (int i = 0; i < codeIdx; i++)
                {
                    string normClear, rem;
                    if (TryParseClearingSpeedToken(cols[i].Trim(), out normClear, out rem))
                    {
                        parsedClearSpeed = normClear;
                        break;
                    }
                }
            }

            // Bond short name: between codeIdx+1 and (quoteIdx or first numeric/code/trigger token)
            int shortNameEnd = -1;
            if (quoteIdx > codeIdx + 1)
            {
                rec.BondShortName = string.Join(" ", cols.Skip(codeIdx + 1).Take(quoteIdx - codeIdx - 1)).Trim();
                shortNameEnd = quoteIdx - 1;
            }
            else if (codeIdx + 1 < cols.Length && quoteIdx != codeIdx + 1)
            {
                string cand = cols[codeIdx + 1].Trim();
                if (!IsNumericOrYieldToken(cand)
                    && (clearIdx < 0 || codeIdx + 1 < clearIdx)
                    && !RxFixedIncomeCode.IsMatch(cand)
                    && !RxAgreementNo.IsMatch(cand)
                    && !RxPassThroughTrigger.IsMatch(cand))
                {
                    rec.BondShortName = cand;
                    shortNameEnd = codeIdx + 1;
                }
            }

            // Extract quote type, price, amount
            string quoteType = quoteIdx >= 0 ? cols[quoteIdx].Trim() : "";
            string priceRaw = "";
            string amountRaw = "";
            string extraYieldRaw = "";
            int lastConsumedIdx = shortNameEnd >= 0 ? shortNameEnd : codeIdx;

            if (quoteIdx >= 0)
            {
                lastConsumedIdx = quoteIdx;
                if (quoteIdx + 1 < cols.Length && (clearIdx < 0 || quoteIdx + 1 < clearIdx))
                {
                    priceRaw = cols[quoteIdx + 1].Trim();
                    lastConsumedIdx = quoteIdx + 1;
                }
                if (quoteIdx + 2 < cols.Length && (clearIdx < 0 || quoteIdx + 2 < clearIdx))
                {
                    amountRaw = cols[quoteIdx + 2].Trim();
                    lastConsumedIdx = quoteIdx + 2;
                }
            }
            else
            {
                // Broker-style, shorthand, or incomplete row: scan numeric/yield tokens between codeIdx+1 and clearIdx
                int end = clearIdx > 0 ? clearIdx : cols.Length;
                List<string> nums = new List<string>();
                for (int i = codeIdx + 1; i < end; i++)
                {
                    string tok = cols[i].Trim();
                    if (IsNumericOrYieldToken(tok))
                    {
                        nums.Add(tok);
                        lastConsumedIdx = i;
                    }
                }

                if (rec.Direction == "回售")
                {
                    if (nums.Count == 1) amountRaw = nums[0];
                    else if (nums.Count >= 2)
                    {
                        amountRaw = nums[0];
                        priceRaw = nums[1];
                    }
                }
                else if (nums.Count == 1)
                {
                    // Smart disambiguation for single-number incomplete line (e.g. "257147.SH 5000" vs "2600006.IB 1.924")
                    if (IsAmountLikeToken(nums[0]))
                        amountRaw = nums[0];
                    else
                        priceRaw = nums[0];
                }
                else if (nums.Count == 2)
                {
                    priceRaw = nums[0];
                    amountRaw = nums[1];
                    // If first token is clearly amount (has 万/亿/张 or >= 200) and second is price/yield (< 200), swap
                    double v0, v1;
                    bool ok0 = TryParseNumber(StripPriceUnits(priceRaw), out v0);
                    bool ok1 = TryParseNumber(StripPriceUnits(amountRaw), out v1);
                    if ((IsAmountLikeToken(priceRaw) && !IsAmountLikeToken(amountRaw))
                        || (ok0 && ok1 && !priceRaw.Contains("行权") && !priceRaw.Contains("%") && !priceRaw.Contains("到期") && v0 >= 200.0 && v1 < 200.0))
                    {
                        string tmp = priceRaw;
                        priceRaw = amountRaw;
                        amountRaw = tmp;
                    }
                }
                else if (nums.Count >= 3)
                {
                    // e.g. amount + net price + yield ("1,000 100.4338 1.59")
                    foreach (string n in nums)
                    {
                        double nv;
                        bool ok = TryParseNumber(StripPriceUnits(n), out nv);
                        if (string.IsNullOrEmpty(amountRaw) && IsAmountLikeToken(n))
                            amountRaw = n;
                        else if (string.IsNullOrEmpty(priceRaw) && ok && nv >= 25.0 && nv < 200.0 && !n.Contains("%") && !n.Contains("行权") && !n.Contains("到期"))
                            priceRaw = n;
                        else if (string.IsNullOrEmpty(extraYieldRaw) && (n.Contains("%") || n.Contains("行权") || n.Contains("到期") || (ok && nv < 25.0)))
                            extraYieldRaw = n;
                    }
                    if (string.IsNullOrEmpty(priceRaw) && !string.IsNullOrEmpty(extraYieldRaw))
                    {
                        priceRaw = extraYieldRaw;
                        extraYieldRaw = "";
                    }
                }
            }

            // Parse amount
            double amtVal;
            if (TryParseAmount(amountRaw, out amtVal))
            {
                rec.FaceAmount = amtVal;
            }

            // Determine sheet & parse price/yield
            AssignPriceAndRoute(rec, quoteType, priceRaw);
            if (rec.TargetSheet == SheetTarget.NetPrice && !string.IsNullOrEmpty(extraYieldRaw))
            {
                bool hasEx = extraYieldRaw.Contains("行权") || quoteType.Contains("行权") || (rec.RawSource ?? "").Contains("行权");
                string cleanY = extraYieldRaw.Replace("%", "").Replace("到期", "").Replace("行权", "").Trim();
                double yv;
                if (TryParseNumber(StripPriceUnits(extraYieldRaw), out yv))
                {
                    rec.YieldValue = yv;
                    cleanY = FormatNumberCompact(yv);
                }
                rec.YieldDisplay = hasEx ? (cleanY + "行权") : cleanY;
            }

            // Clearing speed
            if (!string.IsNullOrEmpty(parsedClearSpeed))
            {
                rec.ClearingSpeed = parsedClearSpeed;
            }
            else if (!string.IsNullOrEmpty(defaultClearingSpeed))
            {
                rec.ClearingSpeed = defaultClearingSpeed;
            }
            else
            {
                rec.ClearingSpeed = rec.Direction == "回售" ? "" : "T+0";
            }

            // Counterparty & Remark columns after clearIdx (or after last consumed number/code if clearIdx missing!)
            string colCounterparty = "";
            string colRemark = "";
            int tailStart = clearIdx >= 0 ? clearIdx + 1 : (lastConsumedIdx + 1);

            if (hasTab)
            {
                if (!string.IsNullOrEmpty(clearTailRemainder))
                {
                    colRemark = clearTailRemainder;
                    if (tailStart < cols.Length)
                        colRemark = (colRemark + " " + string.Join(" ", cols.Skip(tailStart).Select(x => x.Trim()).Where(x => x.Length > 0))).Trim();
                }
                else
                {
                    if (tailStart < cols.Length) colCounterparty = cols[tailStart].Trim();
                    if (tailStart + 1 < cols.Length)
                        colRemark = string.Join(" ", cols.Skip(tailStart + 1).Select(x => x.Trim()).Where(x => x.Length > 0));
                }
            }
            else
            {
                List<string> tailTokens = new List<string>();
                if (!string.IsNullOrEmpty(clearTailRemainder)) tailTokens.Add(clearTailRemainder);
                for (int i = tailStart; i < cols.Length; i++)
                {
                    if (i == prodTokenIdx) continue; // Don't feed trailing product name into counterparty extractor!
                    string ct = cols[i].Trim();
                    if (ct.Length > 0) tailTokens.Add(ct);
                }
                string tailAll = string.Join(" ", tailTokens);

                // If tail contains a pass-through instruction (e.g. "财信证券 出给 光大理财 ，【请求】发平安银行" or "发 华泰证券 李必晗"),
                // slice everything after the LAST pass-through trigger as the remark/pass-through counterparty!
                MatchCollection ptMatches = RxPassThroughTrigger.Matches(tailAll);
                if (ptMatches.Count > 0)
                {
                    Match lastPt = ptMatches[ptMatches.Count - 1];
                    colCounterparty = tailAll.Substring(0, lastPt.Index).Trim();
                    colRemark = tailAll.Substring(lastPt.Index + lastPt.Length).Trim();
                }
                else if (tailAll.Contains("出给"))
                {
                    // Broker-matched "A 出给 B" without explicit 发/请求 pass-through -> keep provisional so footer (e.g. 做市明天给) can override
                    colCounterparty = tailAll;
                    colRemark = "";
                }
                else if (tailTokens.Count == 1)
                {
                    colRemark = tailTokens[0];
                }
                else if (tailTokens.Count >= 2)
                {
                    colCounterparty = tailTokens[0];
                    colRemark = string.Join(" ", tailTokens.Skip(1));
                }
            }

            ExtractCounterpartyAndCodes(rec, colCounterparty, colRemark);
            // Fallback: scan full line for 约XXX / 约定号XXX in case it appeared BEFORE T+0/+0 (e.g. "1000 100.608 约608 +0")
            if (string.IsNullOrEmpty(rec.AgreementNo))
            {
                Match mAgrFull = RxAgreementNo.Match(line);
                if (mAgrFull.Success) rec.AgreementNo = mAgrFull.Groups[1].Value;
            }
            if (RxTransferSeparator.IsMatch(line) && (string.IsNullOrEmpty(rec.ProductName) || string.IsNullOrEmpty(rec.Direction)))
            {
                TryApplyTransferDirectionAndSides(rec, line);
            }
            AnnotateMissingFields(rec);
            return rec;
        }

        private TradeRecord TryParseOrderIndependentLine(string line, string defaultProduct, string defaultDirection, string defaultClearingSpeed)
        {
            // Insert space after leading serial markers glued to content (e.g. "1）281246.SH" -> "1） 281246.SH")
            string cleanLine = Regex.Replace(line, @"^(\s*\d{1,2}[)）])(?=\S)", "$1 ");
            // Tokenize on tabs, spaces, Chinese/English commas, semicolons, and parentheses so clauses like
            // "6000万元，净价100.007，约定号700，中粮信托元福1号（i020000002）" separate cleanly
            string[] tokens = cleanLine.Split(new[] { '\t', ' ', '，', ',', '；', ';', '（', '）', '(', ')' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0) return null;

            HashSet<int> usedIndices = new HashSet<int>();

            // 1. Find bond code ANYWHERE on the line (prefer with .IB/.SH/.SZ suffix)
            int codeIdx = -1;
            string bondCode = "";
            for (int i = 0; i < tokens.Length; i++)
            {
                string t = tokens[i].Trim();
                if (Regex.IsMatch(t, @"^\d{6,9}\.(?:IB|SH|SZ)$", RegexOptions.IgnoreCase))
                {
                    codeIdx = i;
                    bondCode = t.ToUpperInvariant();
                    usedIndices.Add(i);
                    break;
                }
            }
            if (codeIdx < 0)
            {
                // Fallback: standalone 6-9 digit code not preceded by QQ/账号/约定号
                for (int i = 0; i < tokens.Length; i++)
                {
                    string t = tokens[i].Trim();
                    if (Regex.IsMatch(t, @"^\d{6,9}$"))
                    {
                        if (i > 0 && Regex.IsMatch(tokens[i - 1], @"(?:QQ|电话|手机|微信|账号|账户|约定号|席位|交易单元)", RegexOptions.IgnoreCase))
                            continue;
                        codeIdx = i;
                        bondCode = t;
                        usedIndices.Add(i);
                        break;
                    }
                }
            }

            // 2. Find direction ANYWHERE on the line
            string direction = "";
            for (int i = 0; i < tokens.Length; i++)
            {
                if (usedIndices.Contains(i)) continue;
                string t = tokens[i].Trim();
                if (t == "买入" || t == "卖出" || t == "回售" || t == "买" || t == "卖"
                    || t == "本方买入" || t == "本方卖出" || t == "本方回售")
                {
                    direction = NormalizeDirection(t.Replace("本方", ""));
                    usedIndices.Add(i);
                    break;
                }
            }
            if (string.IsNullOrEmpty(direction)) direction = defaultDirection ?? "";

            // 3. Find clearing speed ANYWHERE on the line
            string clearingSpeed = "";
            List<string> extraRemarkParts = new List<string>();
            for (int i = 0; i < tokens.Length; i++)
            {
                if (usedIndices.Contains(i)) continue;
                string normClear, rem;
                if (TryParseClearingSpeedToken(tokens[i], out normClear, out rem))
                {
                    clearingSpeed = normClear;
                    usedIndices.Add(i);
                    if (!string.IsNullOrEmpty(rem)) extraRemarkParts.Add(rem);
                    break;
                }
            }

            // 4. Find product name ANYWHERE on the line (Priority 1: starts with 示例信托; Priority 2: own product token containing 号)
            string productName = "";
            for (int i = 0; i < tokens.Length; i++)
            {
                if (usedIndices.Contains(i)) continue;
                string t = tokens[i].Trim();
                if (t.StartsWith("示例信托"))
                {
                    productName = CleanProductName(t);
                    usedIndices.Add(i);
                    break;
                }
            }
            if (string.IsNullOrEmpty(productName))
            {
                string ownProd;
                if (TryExtractOwnProduct(line, out ownProd))
                {
                    productName = ownProd;
                }
            }
            if (string.IsNullOrEmpty(productName))
            {
                for (int i = 0; i < tokens.Length; i++)
                {
                    if (usedIndices.Contains(i)) continue;
                    string t = tokens[i].Trim();
                    if (t.Contains("号")
                        && !t.Contains("约定号") && !t.Contains("账号") && !t.Contains("席位")
                        && !t.Contains("理财") && !t.Contains("管理人") && !t.Contains("华宝") && !t.Contains("国投泰康"))
                    {
                        productName = CleanProductName(t);
                        usedIndices.Add(i);
                        break;
                    }
                }
            }
            if (string.IsNullOrEmpty(productName)) productName = defaultProduct ?? "";

            // 5. Identify bond short name (check token right after or right before bond code, e.g. 26浦发银行CD095)
            string bondShortName = "";
            int[] shortNameCands = codeIdx >= 0 ? new[] { codeIdx + 1, codeIdx - 1 } : new int[0];
            foreach (int candIdx in shortNameCands)
            {
                if (candIdx >= 0 && candIdx < tokens.Length && !usedIndices.Contains(candIdx))
                {
                    string cand = tokens[candIdx].Trim();
                    if (!IsNumericOrYieldToken(cand)
                        && !IsQuoteTypeToken(cand)
                        && !RxFixedIncomeCode.IsMatch(cand)
                        && !RxAgreementNo.IsMatch(cand)
                        && !RxPassThroughTrigger.IsMatch(cand)
                        && (Regex.IsMatch(cand, @"^\d{2}[\u4e00-\u9fa5]") || Regex.IsMatch(cand, @"(?:CD|MTN|SCP|CP|PPN|G\d|D\d|Y\d|BC|二级|永续|国开|国债|农发|进出)", RegexOptions.IgnoreCase)))
                    {
                        bondShortName = cand;
                        usedIndices.Add(candIdx);
                        break;
                    }
                }
            }

            // 6. Skip dates, quote type labels, tenors, and pure 1-2 digit row index at position 0
            string quoteTypeHint = "";
            for (int i = 0; i < tokens.Length; i++)
            {
                if (usedIndices.Contains(i)) continue;
                string t = tokens[i].Trim();
                if (Regex.IsMatch(t, @"^20\d{2}[-/]\d{1,2}[-/]\d{1,2}$") || RxCompactDate.IsMatch(t)) { usedIndices.Add(i); continue; }
                if (RxTenorToken.IsMatch(t)) { usedIndices.Add(i); continue; }
                if (RxRatingToken.IsMatch(t)) { usedIndices.Add(i); continue; }
                if (IsQuoteTypeToken(t)) { quoteTypeHint = t; usedIndices.Add(i); continue; }
                if (i == 0 && Regex.IsMatch(t, @"^\d{1,2}$")) { usedIndices.Add(i); continue; }
            }

            // 7. Collect all remaining numeric/yield/amount tokens anywhere on the line
            List<string> nums = new List<string>();
            for (int i = 0; i < tokens.Length; i++)
            {
                if (usedIndices.Contains(i)) continue;
                string t = tokens[i].Trim();
                if (IsNumericOrYieldToken(t))
                {
                    nums.Add(t);
                    usedIndices.Add(i);
                }
            }

            // Must have at least a bond code OR (direction + at least 1 trade number/product) to avoid creating records from random chat text
            bool hasStrongTradeSignal = !string.IsNullOrEmpty(bondCode)
                || (!string.IsNullOrEmpty(direction) && (nums.Count > 0 || !string.IsNullOrEmpty(productName)));
            if (!hasStrongTradeSignal) return null;

            // If pure-digit bond code (no .IB/.SH/.SZ) and no direction/nums/product/clearing/i02, ignore as random number
            if (!string.IsNullOrEmpty(bondCode) && !bondCode.Contains(".")
                && string.IsNullOrEmpty(direction) && nums.Count == 0 && string.IsNullOrEmpty(clearingSpeed)
                && !RxFixedIncomeCode.IsMatch(line))
            {
                return null;
            }

            TradeRecord rec = new TradeRecord();
            rec.RawSource = line;
            rec.ProductName = productName;
            rec.Direction = direction;
            rec.BondCode = bondCode;
            rec.BondShortName = bondShortName;
            rec.ClearingSpeed = !string.IsNullOrEmpty(clearingSpeed)
                ? clearingSpeed
                : (!string.IsNullOrEmpty(defaultClearingSpeed) ? defaultClearingSpeed : (direction == "回售" ? "" : "T+0"));

            // Classify numeric tokens into Amount / NetPrice / Yield
            string amountRaw = "";
            string netPriceRaw = "";
            string yieldRaw = "";

            foreach (string n in nums)
            {
                double nv;
                bool ok = TryParseNumber(StripPriceUnits(n), out nv);
                if (n.Contains("行权") || n.Contains("到期") || n.Contains("%"))
                {
                    if (string.IsNullOrEmpty(yieldRaw)) yieldRaw = n;
                }
                else if (IsAmountLikeToken(n))
                {
                    if (string.IsNullOrEmpty(amountRaw)) amountRaw = n;
                }
                else if (ok && nv >= 25.0 && nv < 200.0)
                {
                    if (string.IsNullOrEmpty(netPriceRaw)) netPriceRaw = n;
                }
                else if (ok && nv < 25.0)
                {
                    if (string.IsNullOrEmpty(yieldRaw)) yieldRaw = n;
                }
                else if (string.IsNullOrEmpty(amountRaw))
                {
                    amountRaw = n;
                }
            }

            double amtVal;
            if (TryParseAmount(amountRaw, out amtVal)) rec.FaceAmount = amtVal;

            if (rec.Direction == "回售")
            {
                rec.TargetSheet = SheetTarget.NetPrice;
                double np;
                if (TryParseNumber(StripPriceUnits(netPriceRaw), out np)) rec.NetPrice = np;
            }
            else if (!string.IsNullOrEmpty(netPriceRaw))
            {
                // Net price given (possibly with yield alongside, e.g. 98.5769 + 1.3725 -> Sheet 1 净价算价, F=98.5769, G=1.3725)
                AssignPriceAndRoute(rec, "净价", netPriceRaw);
                if (!string.IsNullOrEmpty(yieldRaw))
                {
                    bool hasEx = yieldRaw.Contains("行权") || quoteTypeHint.Contains("行权") || line.Contains("行权");
                    string cleanY = yieldRaw.Replace("%", "").Replace("到期", "").Replace("行权", "").Trim();
                    double yv;
                    if (TryParseNumber(StripPriceUnits(yieldRaw), out yv))
                    {
                        rec.YieldValue = yv;
                        cleanY = FormatNumberCompact(yv);
                    }
                    rec.YieldDisplay = hasEx ? (cleanY + "行权") : cleanY;
                }
            }
            else if (!string.IsNullOrEmpty(yieldRaw))
            {
                AssignPriceAndRoute(rec, quoteTypeHint, yieldRaw);
            }
            else
            {
                rec.TargetSheet = SheetTarget.NetPrice;
            }

            // 8. Remaining unused tokens -> counterparty / codes extraction
            List<string> remTokens = new List<string>();
            remTokens.AddRange(extraRemarkParts);
            for (int i = 0; i < tokens.Length; i++)
            {
                if (!usedIndices.Contains(i)) remTokens.Add(tokens[i].Trim());
            }
            string remAll = string.Join(" ", remTokens).Trim();
            string cpCol = "";
            string rmCol = remAll;
            MatchCollection ptMatches = RxPassThroughTrigger.Matches(remAll);
            if (ptMatches.Count > 0)
            {
                Match lastPt = ptMatches[ptMatches.Count - 1];
                cpCol = remAll.Substring(0, lastPt.Index).Trim();
                rmCol = remAll.Substring(lastPt.Index + lastPt.Length).Trim();
            }

            ExtractCounterpartyAndCodes(rec, cpCol, rmCol);
            if (string.IsNullOrEmpty(rec.AgreementNo))
            {
                Match mAgrFull = RxAgreementNo.Match(line);
                if (mAgrFull.Success) rec.AgreementNo = mAgrFull.Groups[1].Value;
            }
            if (RxTransferSeparator.IsMatch(line) && (string.IsNullOrEmpty(rec.ProductName) || string.IsNullOrEmpty(rec.Direction)))
            {
                TryApplyTransferDirectionAndSides(rec, line);
            }
            AnnotateMissingFields(rec);
            return rec;
        }

        private static string NormalizeDirection(string raw)
        {
            if (raw == "买") return "买入";
            if (raw == "卖") return "卖出";
            return raw ?? "";
        }

        private static string StripPriceUnits(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("净价", "").Replace("全价", "").Replace("行权", "").Replace("到期", "").Replace("%", "").Replace("元", "")
                .Replace("万元", "").Replace("万", "").Replace("亿元", "").Replace("亿", "").Replace("张", "")
                .Replace("w", "").Replace("W", "").Trim();
        }

        private static bool IsAmountLikeToken(string tok)
        {
            if (string.IsNullOrWhiteSpace(tok)) return false;
            if (tok.EndsWith("万元") || tok.EndsWith("万") || tok.EndsWith("w") || tok.EndsWith("W")
                || tok.EndsWith("亿元") || tok.EndsWith("亿") || tok.EndsWith("张"))
                return true;
            if (tok.Contains("净价") || tok.Contains("全价") || tok.Contains("行权") || tok.Contains("到期") || tok.Contains("%") || tok.Contains("元"))
                return false;
            double v;
            return TryParseNumber(tok, out v) && v >= 200.0;
        }

        private static void AnnotateMissingFields(TradeRecord rec)
        {
            List<string> missing = new List<string>();
            if (string.IsNullOrWhiteSpace(rec.ProductName)) missing.Add("产品");
            if (string.IsNullOrWhiteSpace(rec.Direction)) missing.Add("方向");
            if (!rec.FaceAmount.HasValue) missing.Add("面额");
            if (rec.Direction != "回售" && !rec.NetPrice.HasValue && !rec.YieldValue.HasValue) missing.Add("价格/收益率");

            if (missing.Count > 0)
            {
                string missText = "缺:" + string.Join("/", missing);
                rec.StatusNote = string.IsNullOrEmpty(rec.StatusNote) ? missText : (rec.StatusNote + "；" + missText);
                rec.HasWarning = true;
            }
        }

        private static bool IsTenorOrNonProductToken(string tok)
        {
            if (string.IsNullOrWhiteSpace(tok)) return true;
            // Strip leading serial prefix like "1、", "2.", "1）" before checking tenor (e.g. "1、2.82Y")
            string stripped = Regex.Replace(tok, @"^\s*\d{1,3}[、.．)）]\s*", "");
            if (string.IsNullOrWhiteSpace(stripped)) return true;
            if (RxTenorToken.IsMatch(tok) || RxTenorToken.IsMatch(stripped)) return true;
            if (RxRatingToken.IsMatch(tok)) return true;
            if (RxBondShortNameToken.IsMatch(tok)) return true;
            string dummyC, dummyR;
            if (TryParseClearingSpeedToken(tok, out dummyC, out dummyR)) return true;
            if (tok.StartsWith("【") && tok.EndsWith("】")) return true;
            if (Regex.IsMatch(tok, @"^\d+-\d+\)?$")) return true;
            if (Regex.IsMatch(tok, @"^\d{1,3}$")) return true; // pure row index like "1", "2"
            if (tok == "买入" || tok == "卖出" || tok == "回售" || tok == "买" || tok == "卖") return true;
            if (Regex.IsMatch(tok, @"^20\d{2}[-/]\d{1,2}[-/]\d{1,2}$") || RxCompactDate.IsMatch(tok)) return true;
            return false;
        }

        private static bool TryParseClearingSpeedToken(string tok, out string normalized, out string remainder)
        {
            normalized = "";
            remainder = "";
            if (string.IsNullOrWhiteSpace(tok)) return false;
            string t = tok.Trim();
            Match mExact = Regex.Match(t, @"^(?:T|\d{1,2}[./-]\d{1,2}|\d{1,2}月\d{1,2}[日号]?|今[日天]|明[日天])?\+([01])$", RegexOptions.IgnoreCase);
            if (mExact.Success)
            {
                normalized = "T+" + mExact.Groups[1].Value;
                return true;
            }
            // Also support glued "+0,请求发万联证券" or "12月18日+0，发浦发银行"
            Match mGlued = Regex.Match(t, @"^(?:T|\d{1,2}[./-]\d{1,2}|\d{1,2}月\d{1,2}[日号]?|今[日天]|明[日天])?\+([01])[,，;；、]+(.+)$", RegexOptions.IgnoreCase);
            if (mGlued.Success)
            {
                normalized = "T+" + mGlued.Groups[1].Value;
                remainder = mGlued.Groups[2].Value.Trim();
                return true;
            }
            return false;
        }

        private static bool IsNumericOrYieldToken(string tok)
        {
            if (string.IsNullOrWhiteSpace(tok)) return false;
            if (RxCompactDate.IsMatch(tok)) return false;
            return Regex.IsMatch(tok, @"^\d+(?:,\d{3})*(?:\.\d+)?(?:%?(?:行权|到期)|元?(?:净价|全价)|%|元|万元|万|w|W|亿元|亿|张)?$")
                || Regex.IsMatch(tok, @"^(?:行权|到期|净价|全价)[:：]?\d+(?:\.\d+)?[%元]?$");
        }

        private static bool IsQuoteTypeToken(string token)
        {
            return token == "净价"
                || token == "全价"
                || token == "到期收益率"
                || token == "行权收益率"
                || token == "收益率"
                || token.Contains("收益率")
                || token == "行权"
                || token == "到期";
        }

        private static void AssignPriceAndRoute(TradeRecord rec, string quoteType, string priceRaw)
        {
            bool hasExerciseKeyword = quoteType.Contains("行权") || priceRaw.Contains("行权");
            bool isYieldQuote = quoteType.Contains("收益率") || quoteType.Contains("到期")
                || priceRaw.Contains("到期") || priceRaw.Contains("%")
                || quoteType.Equals("YTM", StringComparison.OrdinalIgnoreCase);
            bool isNetPriceQuote = quoteType.Contains("净价") || quoteType.Contains("全价")
                || priceRaw.Contains("净价") || priceRaw.Contains("全价");

            string cleanNum = priceRaw.Replace("净价", "").Replace("全价", "").Replace("行权", "").Replace("到期", "").Replace("%", "").Replace("元", "").Replace(":", "").Replace("：", "").Trim();
            double val;
            bool hasVal = TryParseNumber(cleanNum, out val);

            if (rec.Direction == "回售")
            {
                rec.TargetSheet = SheetTarget.NetPrice;
                if (hasVal) rec.NetPrice = val;
                return;
            }

            if (hasExerciseKeyword)
            {
                rec.TargetSheet = SheetTarget.YieldToExercise;
                if (hasVal)
                {
                    rec.YieldValue = val;
                    rec.YieldDisplay = FormatNumberCompact(val) + "行权";
                }
            }
            else if (isYieldQuote)
            {
                rec.TargetSheet = SheetTarget.YieldToMaturity;
                if (hasVal)
                {
                    rec.YieldValue = val;
                    rec.YieldDisplay = FormatNumberCompact(val);
                }
            }
            else if (isNetPriceQuote)
            {
                rec.TargetSheet = SheetTarget.NetPrice;
                if (hasVal) rec.NetPrice = val;
            }
            else if (hasVal)
            {
                // Heuristic fallback
                if (val < 25.0)
                {
                    rec.TargetSheet = SheetTarget.YieldToMaturity;
                    rec.YieldValue = val;
                    rec.YieldDisplay = FormatNumberCompact(val);
                }
                else
                {
                    rec.TargetSheet = SheetTarget.NetPrice;
                    rec.NetPrice = val;
                }
            }
        }

        private static bool IsSupplementaryLine(string line)
        {
            if (RxTransferSeparator.IsMatch(line)) return true;
            if (RxFixedIncomeCode.IsMatch(line)) return true;
            if (RxAgreementNo.IsMatch(line)) return true;
            if (RxSzSeatCode.IsMatch(line)) return true;
            if (RxSzAccountNo.IsMatch(line)) return true;
            if (Regex.IsMatch(line, @"^[\u4e00-\u9fa5]{2,12}\s*[:：]\s*[A-Za-z0-9]+$")) return true;
            return false;
        }

        private void ApplySupplementaryInfo(TradeRecord rec, string line)
        {
            rec.RawSource = rec.RawSource + " | " + line;

            // Agreement No (supports 约定号569 and 约608)
            Match mAgr = RxAgreementNo.Match(line);
            if (mAgr.Success) rec.AgreementNo = mAgr.Groups[1].Value;

            // SZ Seat / Account
            Match mSeat = RxSzSeatCode.Match(line);
            if (mSeat.Success && string.IsNullOrEmpty(rec.TraderOrSeatCode))
            {
                rec.TraderOrSeatCode = !string.IsNullOrEmpty(mSeat.Groups[1].Value) ? mSeat.Groups[1].Value : mSeat.Groups[2].Value;
            }
            Match mAcc = RxSzAccountNo.Match(line);
            if (mAcc.Success && string.IsNullOrEmpty(rec.AccountNo))
            {
                rec.AccountNo = !string.IsNullOrEmpty(mAcc.Groups[1].Value) ? mAcc.Groups[1].Value : mAcc.Groups[2].Value;
            }

            // Handle "A to B" / "A 出给 B" / "A -> B" (auto-detect own account, 买入/卖出 direction, and counterparty!)
            if (RxTransferSeparator.IsMatch(line) && TryApplyTransferDirectionAndSides(rec, line))
            {
                RefreshMissingFieldWarning(rec);
                return;
            }

            // Fixed-income code (overrides counterparty via 固收平台 lookup!)
            Match mFi = RxFixedIncomeCode.Match(line);
            if (mFi.Success)
            {
                string fiCode = mFi.Groups[1].Value;
                rec.TraderOrSeatCode = fiCode;
                LookupResult lr = _lookup.LookupByCode(fiCode);
                if (lr.Found)
                {
                    rec.Counterparty = lr.InstitutionName;
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = lr.MatchDetail;
                    rec.HasWarning = false;
                }
                else
                {
                    string instFromLine = ExtractInstitutionName(line);
                    if (!string.IsNullOrEmpty(instFromLine))
                    {
                        rec.Counterparty = instFromLine;
                    }
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = string.Format("固收表未收录({0})，请核对对手", fiCode);
                    rec.HasWarning = true;
                }
            }
            RefreshMissingFieldWarning(rec);
        }

        private bool TryApplyTransferDirectionAndSides(TradeRecord rec, string text)
        {
            Match mSep = RxTransferSeparator.Match(text);
            if (!mSep.Success) return false;

            string leftSide = text.Substring(0, mSep.Index).Trim();
            string rightSide = text.Substring(mSep.Index + mSep.Length).Trim();

            string leftOwnProd, rightOwnProd;
            bool leftIsOwn = TryExtractOwnProduct(leftSide, out leftOwnProd);
            bool rightIsOwn = TryExtractOwnProduct(rightSide, out rightOwnProd);

            if (rightIsOwn && !leftIsOwn)
            {
                // Seller (left) -> Our Account (right) => 买入!
                rec.ProductName = rightOwnProd;
                rec.Direction = "买入";
                ApplyCounterpartyFromSide(rec, leftSide);
                return true;
            }
            if (leftIsOwn && !rightIsOwn)
            {
                // Our Account (left) -> Buyer (right) => 卖出!
                rec.ProductName = leftOwnProd;
                rec.Direction = "卖出";
                ApplyCounterpartyFromSide(rec, rightSide);
                return true;
            }
            return false;
        }

        private void ApplyCounterpartyFromSide(TradeRecord rec, string sideText)
        {
            if (string.IsNullOrWhiteSpace(sideText)) return;

            // If sideText contains an explicit "对手方" / "交易对手" label (e.g. "112617126.IB 26光大银行CD126 ... 对手方 北京银行股份有限公司"),
            // slice AFTER the label so bond short names like "26光大银行CD126" can never interfere!
            string targetText = sideText;
            Match mLabel = RxCounterpartyLabel.Match(sideText);
            if (mLabel.Success)
            {
                targetText = sideText.Substring(mLabel.Index + mLabel.Length).Trim();
            }

            Match mFi = RxFixedIncomeCode.Match(targetText);
            if (!mFi.Success) mFi = RxFixedIncomeCode.Match(sideText);
            if (mFi.Success)
            {
                string fiCode = mFi.Groups[1].Value;
                rec.TraderOrSeatCode = fiCode;
                LookupResult lr = _lookup.LookupByCode(fiCode);
                if (lr.Found)
                {
                    rec.Counterparty = lr.InstitutionName;
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = lr.MatchDetail;
                    rec.HasWarning = false;
                    return;
                }
                string nearInst = ExtractInstitutionNearCode(targetText, Math.Min(mFi.Index, targetText.Length));
                if (string.IsNullOrEmpty(nearInst)) nearInst = ExtractInstitutionName(targetText);
                rec.Counterparty = nearInst;
                rec.HasExplicitPassThrough = true;
                rec.StatusNote = string.Format("固收表未收录({0})，已取原文", fiCode);
                rec.HasWarning = true;
                return;
            }

            string inst = ExtractInstitutionName(targetText);
            if (!string.IsNullOrEmpty(inst))
            {
                rec.Counterparty = inst;
                rec.HasExplicitPassThrough = true;
                rec.StatusNote = "过券对手(to/出给推导)";
                rec.HasWarning = false;
            }
        }

        private static bool TryExtractOwnProduct(string text, out string productName)
        {
            productName = "";
            if (string.IsNullOrWhiteSpace(text)) return false;

            // 1. Explicit "示例信托..."
            Match mCcb = Regex.Match(text, @"示例信托[-—–_·]?\s*[\u4e00-\u9fa5A-Za-z]+\s*\d{1,4}\s*号?(?:(?:单一资金|集合资金|资金)?信托计划|集合|单一)?");
            if (mCcb.Success)
            {
                string raw = Regex.Replace(mCcb.Value, @"(?:买入|卖出|回售|买|卖)$", "");
                productName = CleanProductName(raw);
                return !string.IsNullOrEmpty(productName);
            }

            // 2. Match any known own-account prefix + number (e.g. "策略A36号买入", "策略C 16 号", "鸿鹄89", "固收策略5")
            foreach (string prefix in OwnProductPrefixes)
            {
                Match m = Regex.Match(text, Regex.Escape(prefix) + @"\s*\d{1,4}\s*号?");
                if (m.Success)
                {
                    productName = CleanProductName(m.Value);
                    return !string.IsNullOrEmpty(productName);
                }
            }

            return false;
        }

        private void ExtractCounterpartyAndCodes(TradeRecord rec, string colCounterparty, string colRemark)
        {
            string combined = (colCounterparty + " " + colRemark).Trim();
            rec.RemarkRaw = !string.IsNullOrWhiteSpace(colRemark) ? colRemark.Trim() : colCounterparty.Trim();
            rec.TailCombinedRaw = combined;

            // 0. Merge order marker (e.g. "合单5k", "合单3k", "合单4k", "合单5000万", "合并")
            Match mMerge = RxMergeOrder.Match(combined);
            if (mMerge.Success)
            {
                rec.IsMergeOrder = true;
                if (!string.IsNullOrEmpty(mMerge.Groups[1].Value))
                {
                    double declVal;
                    if (TryParseNumber(mMerge.Groups[1].Value, out declVal))
                    {
                        string unit = mMerge.Groups[2].Value;
                        if (unit.Equals("k", StringComparison.OrdinalIgnoreCase) || unit == "千")
                            declVal *= 1000.0;
                        else if (unit == "亿")
                            declVal *= 10000.0;
                        rec.MergeDeclaredTotal = declVal;
                    }
                }
            }

            // 0. If BOTH sides are separated by "to" / "出给" / "->" and one side is our own firm ("示例信托"),
            //    resolve direction & counterparty directly BEFORE falling back to colRemark (prevents "I=to"!).
            if (RxTransferSeparator.IsMatch(combined) && !RxFixedIncomeCode.IsMatch(combined))
            {
                Match mSep = RxTransferSeparator.Match(combined);
                string left = combined.Substring(0, mSep.Index).Trim();
                string right = combined.Substring(mSep.Index + mSep.Length).Trim();
                string lOwn, rOwn;
                bool lIsOwn = TryExtractOwnProduct(left, out lOwn) || left.Contains("示例信托");
                bool rIsOwn = TryExtractOwnProduct(right, out rOwn) || right.Contains("示例信托");
                if (rIsOwn && !lIsOwn)
                {
                    if (!string.IsNullOrEmpty(rOwn) && string.IsNullOrEmpty(rec.ProductName)) rec.ProductName = rOwn;
                    if (string.IsNullOrEmpty(rec.Direction)) rec.Direction = "买入";
                    string cp = ExtractInstitutionName(left);
                    if (!string.IsNullOrEmpty(cp))
                    {
                        rec.Counterparty = cp;
                        rec.HasExplicitPassThrough = true;
                        rec.StatusNote = "过券对手(to/出给推导)";
                        rec.HasWarning = false;
                        return;
                    }
                }
                else if (lIsOwn && !rIsOwn)
                {
                    if (!string.IsNullOrEmpty(lOwn) && string.IsNullOrEmpty(rec.ProductName)) rec.ProductName = lOwn;
                    if (string.IsNullOrEmpty(rec.Direction)) rec.Direction = "卖出";
                    string cp = ExtractInstitutionName(right);
                    if (!string.IsNullOrEmpty(cp))
                    {
                        rec.Counterparty = cp;
                        rec.HasExplicitPassThrough = true;
                        rec.StatusNote = "过券对手(to/出给推导)";
                        rec.HasWarning = false;
                        return;
                    }
                }
            }

            // 1. Agreement No (约定号)
            Match mAgr = RxAgreementNo.Match(combined);
            if (mAgr.Success)
            {
                rec.AgreementNo = mAgr.Groups[1].Value;
            }

            // 2. SZ Seat & Account codes
            Match mSeat = RxSzSeatCode.Match(combined);
            if (mSeat.Success)
            {
                rec.TraderOrSeatCode = !string.IsNullOrEmpty(mSeat.Groups[1].Value) ? mSeat.Groups[1].Value : mSeat.Groups[2].Value;
            }
            Match mAcc = RxSzAccountNo.Match(combined);
            if (mAcc.Success)
            {
                rec.AccountNo = !string.IsNullOrEmpty(mAcc.Groups[1].Value) ? mAcc.Groups[1].Value : mAcc.Groups[2].Value;
            }

            // 3. Fixed-income platform code (i02... or Z...) — highest priority for Counterparty!
            //    If BOTH Seller and Buyer sides have i02 codes separated by "出给" (e.g. "国融证券i020000004出给申万宏源i020000003"):
            //    - When our direction is 买入 (we are Buyer), counterparty is LEFT of 出给 (Seller: 国融证券 i020000004).
            //    - When our direction is 卖出 (we are Seller), counterparty is RIGHT of 出给 (Buyer: 联储证券 i020000005).
            Match mFi = null;
            string fiContextText = combined;
            int chuGeiIdx = combined.IndexOf("出给", StringComparison.Ordinal);
            if (chuGeiIdx >= 0)
            {
                string leftSide = combined.Substring(0, chuGeiIdx).Trim();
                string rightSide = combined.Substring(chuGeiIdx + 2).Trim();
                Match mLeft = RxFixedIncomeCode.Match(leftSide);
                Match mRight = RxFixedIncomeCode.Match(rightSide);
                if (mLeft.Success && mRight.Success)
                {
                    if (rec.Direction == "卖出")
                    {
                        mFi = mRight;
                        fiContextText = rightSide;
                    }
                    else
                    {
                        mFi = mLeft;
                        fiContextText = leftSide;
                    }
                }
            }
            if (mFi == null) mFi = RxFixedIncomeCode.Match(combined);

            if (mFi.Success)
            {
                string fiCode = mFi.Groups[1].Value;
                rec.TraderOrSeatCode = fiCode;

                LookupResult lr = _lookup.LookupByCode(fiCode);
                if (lr.Found)
                {
                    rec.Counterparty = lr.InstitutionName;
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = lr.MatchDetail;
                    rec.HasWarning = false;
                    return;
                }
                else
                {
                    // Not in 固收平台 (e.g. fund company i029906502): extract institution near the code
                    string nearInst = ExtractInstitutionNearCode(fiContextText, mFi.Index);
                    if (string.IsNullOrEmpty(nearInst)) nearInst = ExtractInstitutionName(colRemark);
                    if (string.IsNullOrEmpty(nearInst)) nearInst = ExtractInstitutionName(colCounterparty);
                    rec.Counterparty = nearInst;
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = string.Format("固收表未收录({0})，已取原文", fiCode);
                    rec.HasWarning = true;
                    return;
                }
            }

            // 4. Interbank / general pass-through counterparty:
            // User rule: "所有的交易对手只填过券的对手" -> prioritize 交易备注 (colRemark) over 交易对手 (colCounterparty)!
            if (!string.IsNullOrWhiteSpace(colRemark))
            {
                string fromRemark = ExtractInstitutionName(colRemark);
                if (!string.IsNullOrEmpty(fromRemark))
                {
                    rec.Counterparty = fromRemark;
                    rec.HasExplicitPassThrough = true;
                    rec.StatusNote = "过券对手(取自备注)";
                    rec.HasWarning = false;
                    return;
                }
            }

            // 5. Fallback to colCounterparty
            if (!string.IsNullOrWhiteSpace(colCounterparty))
            {
                string fromCp = ExtractInstitutionName(colCounterparty);
                if (string.IsNullOrEmpty(fromCp)) fromCp = colCounterparty.Trim();
                rec.Counterparty = fromCp;

                // Warn if it looks like an ultimate product account rather than a broker (e.g. 理财...号)
                if (rec.BondCode.EndsWith(".SH", StringComparison.OrdinalIgnoreCase))
                {
                    rec.StatusNote = "上交所缺固收代码，请确认过券对手";
                    rec.HasWarning = true;
                }
                else if (colCounterparty.Contains("管理人") || colCounterparty.Contains("号"))
                {
                    rec.StatusNote = "未见备注过券方，暂填对手列";
                    rec.HasWarning = true;
                }
                else
                {
                    rec.StatusNote = "取自对手列";
                }
                return;
            }

            // 6. No counterparty found
            if (rec.Direction != "回售")
            {
                rec.StatusNote = "未识别到交易对手";
                rec.HasWarning = true;
            }
        }

        private string ExtractInstitutionNearCode(string text, int codeIndex)
        {
            // Look inside 【...】 containing the code first
            Match mBracket = Regex.Match(text, @"【([^】]*)】");
            if (mBracket.Success && mBracket.Index <= codeIndex && mBracket.Index + mBracket.Length >= codeIndex)
            {
                string inside = RxFixedIncomeCode.Replace(mBracket.Groups[1].Value, "").Trim();
                string inst = ExtractInstitutionName(inside);
                if (!string.IsNullOrEmpty(inst)) return inst;
            }

            // Otherwise look at the text immediately preceding the code
            string before = text.Substring(0, codeIndex).Trim();
            if (!string.IsNullOrEmpty(before))
            {
                // Take the last whitespace-delimited segment before the code
                string[] parts = before.Split(new[] { ' ', '\t', '：', ':' }, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length > 0)
                {
                    string last = parts[parts.Length - 1];
                    string cleaned = ShortenInstitutionName(last);
                    if (!string.IsNullOrEmpty(cleaned) && cleaned != "【空】") return cleaned;
                }
            }
            return "";
        }

        private string ExtractInstitutionName(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";

            string s = raw;
            // If explicit "对手方" / "交易对手" label exists, focus only on text after it!
            Match mCpLbl = RxCounterpartyLabel.Match(s);
            if (mCpLbl.Success)
            {
                s = s.Substring(mCpLbl.Index + mCpLbl.Length).Trim();
            }

            // Remove bond codes & bond short names (e.g. "26光大银行CD126", "26浦发银行CD095") so issuer banks inside bond names are NEVER mistaken for counterparties!
            s = RxBondCodeWithSuffix.Replace(s, " ");
            s = RxBondShortNameInline.Replace(s, " ");

            // Remove QQ info, parentheses with QQ/phone, agreement no, codes
            s = Regex.Replace(s, @"[（(]\s*QQ[^）)]*[）)]", " ", RegexOptions.IgnoreCase);
            s = Regex.Replace(s, @"QQ\s*[:：]?\s*\d+", " ", RegexOptions.IgnoreCase);
            s = RxAgreementNo.Replace(s, " ");
            s = RxMergeOrder.Replace(s, " ");
            s = RxFixedIncomeCode.Replace(s, " ");
            s = RxSzSeatCode.Replace(s, " ");
            s = RxSzAccountNo.Replace(s, " ");
            s = s.Replace("【空】", " ").Replace("【", " ").Replace("】", " ");

            // Normalize full corporate names first (e.g. 中国国际金融股份有限公司 -> 中金公司)
            s = s.Replace("中国国际金融股份有限公司", "中金公司");

            // Strip standalone "国际" and multi-char noise phrases (safe, won't damage institution names like 广发证券/浦发银行)
            s = Regex.Replace(s, @"(?:^|\s)国际(?=\s|$)", " ");
            s = Regex.Replace(s, @"(?:请求|烦请|麻烦|辛苦|代发|过券|撮合|确认要素|这个是上交所的|上交所|深交所|银行间|发给|通过|对接|联系|机构经纪)", " ");
            s = Regex.Replace(s, @"[:：,，;；]", " ").Trim();

            if (string.IsNullOrEmpty(s)) return "";

            // 1. Check exact full-name mapping from 固收平台 Col C -> Col A
            string mappedFull = _lookup.MapFullNameToShort(s);
            if (!string.IsNullOrEmpty(mappedFull) && mappedFull != s)
            {
                return mappedFull;
            }

            // 2. Check exact substring match against all known institutions from 固收平台 (longest first)
            foreach (string known in _lookup.KnownInstitutionsByLengthDesc)
            {
                if (known.Length >= 2 && s.Contains(known))
                {
                    return known;
                }
            }

            // 2. Check extra known institutions
            foreach (string known in ExtraKnownInstitutions.OrderByDescending(x => x.Length))
            {
                if (s.Contains(known))
                {
                    return known;
                }
            }

            // Strip single-char action prefixes ONLY at the start of a token (e.g. "发渤海银行" -> "渤海银行", "发浦发银行" -> "浦发银行")
            s = Regex.Replace(s, @"(?:^|\s)[发给找过走](?=[\u4e00-\u9fa5]{2,})", " ").Trim();

            // 3. Match standard Chinese financial institution suffix pattern
            Match mInst = Regex.Match(s, @"([\u4e00-\u9fa5]{2,14}(?:基金管理(?:股份|有限责任|有限)公司|证券(?:股份|有限责任|有限)公司|银行(?:股份|有限责任|有限)公司|理财(?:有限责任|有限)公司|信托(?:股份|有限责任|有限)公司|资产管理(?:股份|有限责任|有限)公司|农村商业银行|农商银行|农商行|商业银行|村镇银行|证券|银行|基金|理财|信托|资管|资产|保险|期货|财务公司|信用社|农信社))");
            if (mInst.Success)
            {
                return ShortenInstitutionName(mInst.Groups[1].Value);
            }

            // 4. Fallback: first Chinese token of length >= 2 (never return separator noise like "to"!)
            string[] tokens = s.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string tok in tokens)
            {
                if (Regex.IsMatch(tok, @"^[\u4e00-\u9fa5]{2,}$"))
                {
                    return ShortenInstitutionName(tok);
                }
            }

            foreach (string tok in tokens)
            {
                string lt = tok.ToLowerInvariant();
                if (lt == "to" || lt == "->" || lt == "→" || lt == "出给") continue;
                return ShortenInstitutionName(tok);
            }
            return "";
        }

        public static string CleanProductName(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";
            string s = raw.Trim().Trim('(', ')', '（', '）', '[', ']', '【', '】').Trim();

            // Remove leading 示例信托- (or similar dash) and trailing direction if glued
            s = Regex.Replace(s, @"^示例信托\s*[-—–_·]?\s*", "");
            s = Regex.Replace(s, @"(?:买入|卖出|回售)$", "");

            // Remove trailing 集合资金信托计划 / 单一资金信托计划 / 信托计划 / 集合 / 单一
            s = Regex.Replace(s, @"(?:单一资金|集合资金|资金)?信托计划$", "");
            s = Regex.Replace(s, @"(?:单一|集合)?资产管理计划$", "");
            s = Regex.Replace(s, @"私募证券投资基金$", "");
            s = Regex.Replace(s, @"(?:集合|单一)$", "");

            // Normalize internal spaces around digits / 号 (e.g. "策略C 16 号" -> "策略C16号")
            s = Regex.Replace(s, @"\s+", "").Trim();

            // Auto-append "号" if a Chinese product name ends with digits without "号" (e.g. "固收策略5" -> "固收策略5号", "鸿鹄89" -> "鸿鹄89号")
            if (Regex.IsMatch(s, @"^[\u4e00-\u9fa5]{2,16}\d{1,4}$"))
            {
                s += "号";
            }

            return s;
        }

        public static string ShortenInstitutionName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return "";
            string s = name.Trim();

            if (s == "中国国际金融股份有限公司") return "中金公司";
            if (s == "中信建投证券股份有限公司" || s == "中信建投证券") return "中信建投";
            if (s == "国泰海通证券股份有限公司" || s == "国泰海通证券") return "国泰海通";

            s = Regex.Replace(s, @"基金管理(?:股份|有限责任|有限)公司$", "基金");
            s = Regex.Replace(s, @"证券(?:股份|有限责任|有限)公司$", "证券");
            s = Regex.Replace(s, @"银行(?:股份|有限责任|有限)公司$", "银行");
            s = Regex.Replace(s, @"理财(?:股份|有限责任|有限)公司$", "理财");
            s = Regex.Replace(s, @"信托(?:股份|有限责任|有限)公司$", "信托");
            s = Regex.Replace(s, @"资产管理(?:股份|有限责任|有限)公司$", "资管");
            return s.Trim();
        }

        private static bool TryParseNumber(string s, out double value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(s)) return false;
            string cleaned = s.Trim().Replace(",", "").Replace("，", "");
            return double.TryParse(cleaned, NumberStyles.Float, CultureInfo.InvariantCulture, out value);
        }

        private static bool TryParseAmount(string s, out double value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(s)) return false;
            string t = s.Trim().Replace(",", "").Replace("，", "");
            double mult = 1.0;
            if (t.EndsWith("亿元")) { t = t.Substring(0, t.Length - 2); mult = 10000.0; }
            else if (t.EndsWith("亿")) { t = t.Substring(0, t.Length - 1); mult = 10000.0; }
            else if (t.EndsWith("万元")) { t = t.Substring(0, t.Length - 2); }
            else if (t.EndsWith("万") || t.EndsWith("w") || t.EndsWith("W")) { t = t.Substring(0, t.Length - 1); }
            else if (t.EndsWith("张")) { t = t.Substring(0, t.Length - 1); mult = 0.01; }

            double v;
            if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v))
            {
                value = v * mult;
                return true;
            }
            return false;
        }

        public static string FormatNumberCompact(double val)
        {
            return val.ToString("0.######", CultureInfo.InvariantCulture);
        }
    }
}
