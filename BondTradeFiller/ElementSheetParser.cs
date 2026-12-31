using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace BondTradeFiller
{
    public class ElementSheetParser
    {
        private static readonly Regex RxCodeWithSuffix = new Regex(@"(?<![A-Za-z0-9])(\d{6,9}\.(?:IB|SH|SZ))(?![A-Za-z0-9])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RxCodePlain = new Regex(@"(?<![A-Za-z0-9.])(\d{6,9})(?![A-Za-z0-9.])", RegexOptions.Compiled);
        private static readonly Regex RxCompactDate = new Regex(@"^20\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])$", RegexOptions.Compiled);

        // Tenors: 18.25Y(休2), 4.32Y + 5Y, 4.55Y+5Y休1, 2.67Y+NY, 4.30Y+N, 242D+5Y, 34D, 1m, 1M, 6D
        private static readonly Regex RxTenor = new Regex(
            @"(?<![A-Za-z0-9.])\d+(?:\.\d+)?\s*[YyDdMm](?:\s*[+＋]\s*(?:\d+(?:\.\d+)?|[Nn])[YyDdMm]?)?(?:\s*[\(（]?休\d+[\)）]?)?(?![A-Za-z0-9])",
            RegexOptions.Compiled);

        // Bond short names (e.g. 26核工华兴MTN002, 26工行二级资本债04BC(税), 26国券S2, 24招证G4, 22银河G5, 25平证24, 26中证S8, GZ国保01, 25河北19, GR28A1, 金采玖5A)
        private static readonly Regex RxBondShortName = new Regex(
            @"(?<![\u4e00-\u9fa5A-Za-z0-9])(?:\d{2}[\u4e00-\u9fa5A-Za-z0-9()（）]{1,22}?(?:CD|MTN|SCP|CP|PPN|EB|BC|二级资本债|二级|永续债|永续|金融债|三农债|国开|国债|农发|进出|河北债|湖北债|河北|湖北|地方债|城投)\d*[A-Za-z0-9()（）]*|\d{2}[\u4e00-\u9fa5]{1,8}[A-Za-z]\d{1,3}|\d{2}[\u4e00-\u9fa5]{2,8}\d{1,3}[A-Za-z]?|[A-Z]{2,4}[\u4e00-\u9fa5]{1,8}\d{1,3}[A-Za-z]?|[A-Z]{2,4}\d{1,3}[A-Z]\d|[\u4e00-\u9fa5]{2,6}\d[A-Z])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Dates & clearing speeds (supports 12.29+0, 12/29+0, 12-29+0, 12.29交易所, 12月29日+0, 2026-12-29)
        private static readonly Regex RxDatePlusClear = new Regex(
            @"(?<![\d.])(?:(20\d{2})[-/])?(1[0-2]|0?[1-9])[./-](3[01]|[12]\d|0?[1-9])\s*\+\s*([01])(?![A-Za-z0-9])",
            RegexOptions.Compiled);
        private static readonly Regex RxDateExchange = new Regex(
            @"(?<![\d.])(?:(20\d{2})[-/])?(1[0-2]|0?[1-9])[./-](3[01]|[12]\d|0?[1-9])\s*(?:交易所|上交所|深交所)",
            RegexOptions.Compiled);
        private static readonly Regex RxCnDate = new Regex(
            @"(1[0-2]|0?[1-9])月(3[01]|[12]\d|0?[1-9])[日号]?(?:\s*\+\s*([01]))?(?![\d])",
            RegexOptions.Compiled);
        private static readonly Regex RxIsoDate = new Regex(
            @"(?<![A-Za-z0-9])(20\d{2})[-/](1[0-2]|0?[1-9])[-/](3[01]|[12]\d|0?[1-9])(?![A-Za-z0-9])",
            RegexOptions.Compiled);
        private static readonly Regex RxClearingOnly = new Regex(
            @"(?<![A-Za-z0-9])(?:[Tt]\s*\+|今[日天]\s*\+|明[日天]\s*\+|(?<=[\s,，;；])\+)\s*([01])(?![A-Za-z0-9])",
            RegexOptions.Compiled);

        public List<ElementRowRecord> Parse(string rawText)
        {
            List<ElementRowRecord> rows = new List<ElementRowRecord>();
            if (string.IsNullOrWhiteSpace(rawText)) return rows;

            string normalized = rawText.Replace("\r\n", "\n").Replace("\r", "\n")
                .Replace("\u00A0", " ").Replace("\u3000", " ").Replace("\u200B", "");

            string[] lines = normalized.Split('\n');
            // Trim trailing completely empty lines only (preserve internal & leading blank lines for exact row alignment!)
            int lastNonEmpty = lines.Length - 1;
            while (lastNonEmpty >= 0 && string.IsNullOrWhiteSpace(lines[lastNonEmpty]))
                lastNonEmpty--;

            if (lastNonEmpty < 0) return rows;

            DateTime? currentBlockDate = null;

            for (int i = 0; i <= lastNonEmpty; i++)
            {
                string rawLine = lines[i];

                // Check if header line (e.g. "产品\t交易方向\t要素...")
                if (i == 0 && IsHeaderLine(rawLine))
                    continue;

                if (string.IsNullOrWhiteSpace(rawLine))
                {
                    rows.Add(new ElementRowRecord { IsBlankRow = true });
                    continue;
                }

                string trader = "";
                string prod = "";
                string dir = "";
                string elem = "";
                DateTime? colDate = null;

                if (rawLine.Contains("\t"))
                {
                    string[] rawCols = rawLine.Split('\t');
                    string[] cols = new string[rawCols.Length];
                    bool anyNonEmpty = false;
                    for (int c = 0; c < rawCols.Length; c++)
                    {
                        cols[c] = UnquoteCell(rawCols[c]);
                        if (!string.IsNullOrWhiteSpace(cols[c])) anyNonEmpty = true;
                    }

                    if (!anyNonEmpty)
                    {
                        rows.Add(new ElementRowRecord { IsBlankRow = true });
                        continue;
                    }

                    // Auto-locate columns regardless of whether user copied 2, 3, 4, or 5 columns (e.g. "日期\t人名\t产品\t方向\t要素" or "交易员G\t日日盈示例6号\t分销\t要素")
                    int dirIdx = -1;
                    for (int c = 0; c < Math.Min(cols.Length, 6); c++)
                    {
                        if (IsDirectionToken(cols[c]))
                        {
                            dirIdx = c;
                            break;
                        }
                    }

                    if (dirIdx >= 0)
                    {
                        dir = cols[dirIdx];
                        prod = dirIdx >= 1 ? cols[dirIdx - 1] : "";
                        if (dirIdx >= 2)
                        {
                            string cPrev2 = cols[dirIdx - 2];
                            DateTime? maybeDate = RiriyingExporter.ParseUserDate(cPrev2);
                            if (maybeDate.HasValue && cPrev2.Length <= 15)
                                colDate = maybeDate;
                            else
                                trader = cPrev2;
                        }
                        if (dirIdx >= 3)
                        {
                            string cPrev3 = cols[dirIdx - 3];
                            DateTime? maybeDate3 = RiriyingExporter.ParseUserDate(cPrev3);
                            if (maybeDate3.HasValue && cPrev3.Length <= 15)
                                colDate = maybeDate3;
                        }
                        // Also check Col 0 explicitly in case of extra columns
                        if (!colDate.HasValue && dirIdx >= 1 && !string.IsNullOrWhiteSpace(cols[0]))
                        {
                            DateTime? maybeDate0 = RiriyingExporter.ParseUserDate(cols[0]);
                            if (maybeDate0.HasValue && cols[0].Length <= 15)
                                colDate = maybeDate0;
                        }
                        if (colDate.HasValue) currentBlockDate = colDate;
                        // Element column: collect consecutive non-empty columns after direction until a blank separator / amount / time column
                        // (handles accidentally split elements like "232480037\t24交行二级资本债02A 1.625 3K 12.28+0 示例信托 to 平安证券")
                        List<string> elemParts = new List<string>();
                        for (int c = dirIdx + 1; c < cols.Length; c++)
                        {
                            string cell = cols[c];
                            if (string.IsNullOrWhiteSpace(cell))
                            {
                                if (elemParts.Count > 0) break;
                                continue;
                            }
                            if (elemParts.Count > 0 && (Regex.IsMatch(cell, @"^\d{1,3}(?:,\d{3})*\.\d{2}$") || Regex.IsMatch(cell, @"^\d{1,2}:\d{2}$")))
                                break;
                            elemParts.Add(cell);
                        }
                        elem = string.Join(" ", elemParts);
                    }
                    else
                    {
                        // No explicit direction column: locate the column containing a bond code
                        int elemIdx = -1;
                        for (int c = 0; c < cols.Length; c++)
                        {
                            if (!string.IsNullOrWhiteSpace(cols[c])
                                && (RxCodeWithSuffix.IsMatch(cols[c]) || RxCodePlain.IsMatch(cols[c])))
                            {
                                elemIdx = c;
                                break;
                            }
                        }

                        if (elemIdx >= 0)
                        {
                            elem = cols[elemIdx];
                            for (int c = elemIdx - 1; c >= 0; c--)
                            {
                                if (!string.IsNullOrWhiteSpace(cols[c]))
                                {
                                    prod = cols[c];
                                    break;
                                }
                            }
                        }
                        else
                        {
                            prod = cols.Length > 0 ? cols[0] : "";
                            dir = cols.Length > 1 ? cols[1] : "";
                            elem = cols.Length > 2 ? cols[2] : "";
                        }
                    }
                }
                else
                {
                    elem = rawLine.Trim();
                }

                ElementRowRecord rec = ParseSingleRow(prod, dir, elem);
                rec.TraderName = trader;
                // Date priority: explicit Col A date on this row > inherited block date from above > date inside element text
                if (colDate.HasValue)
                {
                    rec.TradeDate = colDate;
                }
                else if (currentBlockDate.HasValue)
                {
                    rec.TradeDate = currentBlockDate;
                }
                if (rec.TradeDate.HasValue)
                {
                    rec.SettlementDate = rec.TradeDate.Value.Date.AddDays(rec.ClearingSpeedRaw == "T+1" ? 1 : 0);
                }
                rows.Add(rec);
            }

            return rows;
        }

        private static bool IsHeaderLine(string line)
        {
            string t = line.Trim();
            return (t.Contains("产品") && t.Contains("交易方向") && t.Contains("要素"))
                || (t.Contains("产品") && t.Contains("要素") && t.Contains("结算金额"));
        }

        private static bool IsDirectionToken(string s)
        {
            string t = (s ?? "").Trim();
            return t == "买入" || t == "卖出" || t == "缴款" || t == "分销" || t == "回售" || t == "买" || t == "卖";
        }

        private static string UnquoteCell(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            string t = s.Trim();
            if (t.Length >= 2 && t.StartsWith("\"") && t.EndsWith("\""))
            {
                t = t.Substring(1, t.Length - 2).Replace("\"\"", "\"").Trim();
            }
            return t;
        }

        public ElementRowRecord ParseSingleRow(string product, string direction, string rawElement)
        {
            ElementRowRecord rec = new ElementRowRecord();
            rec.ProductName = (product ?? "").Trim();
            rec.Direction = (direction ?? "").Trim();
            rec.RawElement = (rawElement ?? "").Trim();

            if (string.IsNullOrWhiteSpace(rec.RawElement))
            {
                rec.HasWarning = true;
                rec.StatusNote = "要素列为空";
                return rec;
            }

            string work = rec.RawElement;

            // 1. Extract date & clearing speed BEFORE stripping them from work text
            string clearSpeed = "";
            DateTime? explicitDate = null;

            Match mDatePlus = RxDatePlusClear.Match(work);
            if (mDatePlus.Success)
            {
                int month = int.Parse(mDatePlus.Groups[2].Value);
                int day = int.Parse(mDatePlus.Groups[3].Value);
                if (!string.IsNullOrEmpty(mDatePlus.Groups[1].Value))
                    explicitDate = TryBuildDate(int.Parse(mDatePlus.Groups[1].Value), month, day);
                else
                    explicitDate = ResolveMonthDay(month, day);
                clearSpeed = "T+" + mDatePlus.Groups[4].Value;
                work = work.Remove(mDatePlus.Index, mDatePlus.Length).Insert(mDatePlus.Index, " ");
            }
            else
            {
                Match mDateEx = RxDateExchange.Match(work);
                if (mDateEx.Success)
                {
                    int month = int.Parse(mDateEx.Groups[2].Value);
                    int day = int.Parse(mDateEx.Groups[3].Value);
                    if (!string.IsNullOrEmpty(mDateEx.Groups[1].Value))
                        explicitDate = TryBuildDate(int.Parse(mDateEx.Groups[1].Value), month, day);
                    else
                        explicitDate = ResolveMonthDay(month, day);
                    work = work.Remove(mDateEx.Index, mDateEx.Length).Insert(mDateEx.Index, " ");
                }
                else
                {
                    Match mCn = RxCnDate.Match(work);
                    if (mCn.Success)
                    {
                        explicitDate = ResolveMonthDay(int.Parse(mCn.Groups[1].Value), int.Parse(mCn.Groups[2].Value));
                        if (!string.IsNullOrEmpty(mCn.Groups[3].Value))
                            clearSpeed = "T+" + mCn.Groups[3].Value;
                        work = work.Remove(mCn.Index, mCn.Length).Insert(mCn.Index, " ");
                    }
                    else
                    {
                        Match mIso = RxIsoDate.Match(work);
                        if (mIso.Success)
                        {
                            explicitDate = TryBuildDate(int.Parse(mIso.Groups[1].Value), int.Parse(mIso.Groups[2].Value), int.Parse(mIso.Groups[3].Value));
                            work = work.Remove(mIso.Index, mIso.Length).Insert(mIso.Index, " ");
                        }
                    }
                }
            }

            Match mClearOnly = RxClearingOnly.Match(work);
            if (mClearOnly.Success)
            {
                if (string.IsNullOrEmpty(clearSpeed))
                    clearSpeed = "T+" + mClearOnly.Groups[1].Value;
                work = work.Remove(mClearOnly.Index, mClearOnly.Length).Insert(mClearOnly.Index, " ");
            }

            if (string.IsNullOrEmpty(clearSpeed)) clearSpeed = "T+0";
            rec.ClearingSpeedRaw = clearSpeed;
            rec.TradeDate = explicitDate;
            DateTime baseDate = explicitDate.HasValue ? explicitDate.Value.Date : DateTime.Today;
            rec.SettlementDate = baseDate.AddDays(clearSpeed == "T+1" ? 1 : 0);

            // 2. Remove broker tags & leading serial markers like 【国利】, 【上田】, 1), 11), （1）, (2)
            work = Regex.Replace(work, @"【[^】]*】", " ");
            work = Regex.Replace(work, @"(?:^|\s)[（(]\s*\d{1,2}\s*[）)]", " ");
            work = Regex.Replace(work, @"(?:^|\s)\d{1,2}[)）]", " ");
            // Remove QQ / phone / agreement / fixed-income codes so their digits are never misread
            work = Regex.Replace(work, @"[（(]\s*QQ[^）)]*[）)]", " ", RegexOptions.IgnoreCase);
            work = Regex.Replace(work, @"QQ\s*[:：]?\s*\d+", " ", RegexOptions.IgnoreCase);
            work = Regex.Replace(work, @"(?<![A-Za-z0-9])(i02\d{5,7}|i\d{9}|Z\d{5})(?![A-Za-z0-9])", " ", RegexOptions.IgnoreCase);
            work = Regex.Replace(work, @"(?<!违)(?:约定号|约)\s*[:：#]?\s*\d{2,10}", " ");

            // 3. Remove tenors (18.25Y(休2), 4.32Y + 5Y, 2.67Y+NY, 242D+5Y, 34D, 1m, 1M, 6D)
            work = RxTenor.Replace(work, " ");

            // 4. Extract bond code (prefer with .IB/.SH/.SZ suffix; fall back to 6-9 digits)
            Match mCodeSuf = RxCodeWithSuffix.Match(work);
            if (mCodeSuf.Success)
            {
                rec.BondCode = mCodeSuf.Groups[1].Value.ToUpperInvariant();
                work = work.Remove(mCodeSuf.Index, mCodeSuf.Length).Insert(mCodeSuf.Index, " ");
            }
            else
            {
                foreach (Match mc in RxCodePlain.Matches(work))
                {
                    string cand = mc.Groups[1].Value;
                    if (RxCompactDate.IsMatch(cand)) continue;
                    rec.BondCode = cand;
                    work = work.Remove(mc.Index, mc.Length).Insert(mc.Index, " ");
                    break;
                }
            }

            // 5. Remove bond short names & ratings so digits inside names (25河北19, 26工行二级资本债04BC, GR28A1, 金采玖5A) don't interfere
            work = RxBondShortName.Replace(work, " ");
            work = Regex.Replace(work, @"(?<![A-Za-z0-9])(?:AAA|AA\+|AA-|AA|A\+|A-|A-1)(?![A-Za-z0-9])", " ");

            // 6. Extract explicit labeled Net Price:
            //    CRITICAL: ALWAYS try prefix "净价100.306" FIRST before suffix "100.306净价",
            //    and never let suffix match consume a preceding amount/yield like "1000 净价100.306"!
            Match mNetPrice = Regex.Match(work, @"(?:发行)?净价\s*[:：]?\s*(\d+(?:\.\d+)?)\s*元?");
            if (!mNetPrice.Success)
            {
                mNetPrice = Regex.Match(work, @"(\d+(?:\.\d+)?)\s*元?\s*净价(?!\s*[:：]?\s*\d)");
            }
            if (mNetPrice.Success)
            {
                string valStr = mNetPrice.Groups[1].Value;
                double np;
                if (TryParseNumber(valStr, out np))
                {
                    rec.NetPrice = np;
                }
                work = work.Remove(mNetPrice.Index, mNetPrice.Length).Insert(mNetPrice.Index, " ");
            }

            // 7. Extract explicit Exercise Yield (prefix-first or suffix without trailing digit)
            Match mExYield = Regex.Match(work, @"(\d+(?:\.\d+)?)\s*%?\s*行权");
            if (!mExYield.Success)
            {
                mExYield = Regex.Match(work, @"(?:行权收益率|行权)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%?");
            }
            if (mExYield.Success)
            {
                string valStr = mExYield.Groups[1].Value;
                double y;
                if (TryParseNumber(valStr, out y))
                {
                    rec.YieldValue = y;
                    rec.YieldDisplay = TradeParser.FormatNumberCompact(y) + "行权";
                    rec.IsExerciseYield = true;
                }
                work = work.Remove(mExYield.Index, mExYield.Length).Insert(mExYield.Index, " ");
            }

            // 8. Extract explicit labeled or % Yield (e.g. 收益率 1.36%, 1.9%, 1.8%, 2.8%, 1.35%, 1.37%, 1.73%到期)
            if (!rec.YieldValue.HasValue)
            {
                Match mPctYield = Regex.Match(work, @"(?:到期收益率|收益率|到期)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%?");
                if (!mPctYield.Success)
                {
                    mPctYield = Regex.Match(work, @"(\d+(?:\.\d+)?)\s*%(?:\s*到期)?");
                }
                if (mPctYield.Success)
                {
                    string valStr = mPctYield.Groups[1].Value;
                    double y;
                    if (TryParseNumber(valStr, out y))
                    {
                        rec.YieldValue = y;
                        rec.YieldDisplay = TradeParser.FormatNumberCompact(y);
                    }
                    work = work.Remove(mPctYield.Index, mPctYield.Length).Insert(mPctYield.Index, " ");
                }
            }

            // 9. Extract explicit unit Face Amount (2.5e, 2E, 5e, 1亿, 6000w, 1000万, 5K, 3K, 2kw, 3000千)
            Match mUnitAmt = Regex.Match(work, @"(?<![A-Za-z0-9.])(\d+(?:,\d{3})*(?:\.\d+)?)\s*(亿元|亿|e|E|kw|KW|kW|Kw|万元|万|w|W|k|K|千|张)(?![A-Za-z0-9])");
            if (mUnitAmt.Success)
            {
                double v;
                if (TryParseNumber(mUnitAmt.Groups[1].Value, out v))
                {
                    string u = mUnitAmt.Groups[2].Value;
                    if (u == "亿" || u == "亿元" || u == "e" || u == "E") v *= 10000.0;
                    else if (u.Equals("kw", StringComparison.OrdinalIgnoreCase) || u == "k" || u == "K" || u == "千") v *= 1000.0;
                    else if (u == "张") v /= 100.0;
                    rec.FaceAmount = v;
                }
                work = work.Remove(mUnitAmt.Index, mUnitAmt.Length).Insert(mUnitAmt.Index, " ");
            }

            // 10. Scan remaining truly standalone plain numbers (NOT glued to Chinese/English letters like 26国券S2 or GZ国保01!)
            //     < 25 -> Yield; 25..200 -> NetPrice; >= 200 -> FaceAmount
            foreach (Match mn in Regex.Matches(work, @"(?<![A-Za-z0-9.\u4e00-\u9fa5])(\d+(?:,\d{3})*(?:\.\d+)?)(?![A-Za-z0-9.\u4e00-\u9fa5])"))
            {
                double v;
                if (!TryParseNumber(mn.Groups[1].Value, out v)) continue;

                if (v >= 200.0)
                {
                    if (!rec.FaceAmount.HasValue) rec.FaceAmount = v;
                }
                else if (v >= 25.0 && v < 200.0)
                {
                    if (!rec.NetPrice.HasValue) rec.NetPrice = v;
                }
                else if (v > 0.0 && v < 25.0)
                {
                    if (!rec.YieldValue.HasValue)
                    {
                        rec.YieldValue = v;
                        rec.YieldDisplay = TradeParser.FormatNumberCompact(v);
                    }
                }
            }

            // 11. Clearing speed rule for L column:
            //     ONLY Interbank T+1 -> "(+1)"; everything else (T+0, Exchange .SH/.SZ T+1, 缴款/分销) -> "" (blank)!
            bool isExchange = !string.IsNullOrEmpty(rec.BondCode)
                && (rec.BondCode.EndsWith(".SH", StringComparison.OrdinalIgnoreCase)
                    || rec.BondCode.EndsWith(".SZ", StringComparison.OrdinalIgnoreCase));
            bool isInterbank = !string.IsNullOrEmpty(rec.BondCode) && !isExchange;

            if (isInterbank && rec.ClearingSpeedRaw == "T+1" && rec.Direction != "缴款" && rec.Direction != "分销")
            {
                rec.ClearingSpeedTag = "(+1)";
            }
            else
            {
                rec.ClearingSpeedTag = "";
            }

            // 12. Missing field warning check
            List<string> missing = new List<string>();
            if (string.IsNullOrEmpty(rec.BondCode)) missing.Add("代码");
            if (!rec.FaceAmount.HasValue) missing.Add("票面金额");
            if (!rec.YieldValue.HasValue && !rec.NetPrice.HasValue) missing.Add("收益率/净价");
            if (missing.Count > 0)
            {
                rec.HasWarning = true;
                rec.StatusNote = "缺:" + string.Join("/", missing);
            }

            return rec;
        }

        private static bool TryParseNumber(string s, out double value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(s)) return false;
            return double.TryParse(s.Trim().Replace(",", "").Replace("，", ""), NumberStyles.Float, CultureInfo.InvariantCulture, out value);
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
    }
}
