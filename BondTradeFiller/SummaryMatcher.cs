using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace BondTradeFiller
{
    public class SummaryMatchOptions
    {
        public bool StrictSection { get; set; }
        public bool StrictYield { get; set; }
        public bool StrictAuxFields { get; set; } // 简称 / 到期日

        public SummaryMatchOptions()
        {
            StrictSection = true;
            StrictYield = true;
            StrictAuxFields = false;
        }
    }

    public class SummaryRowItem
    {
        public int RowNum { get; set; }
        public string Section { get; set; } // NORMAL / AA+ / ABS / ABN
        public string BondCode { get; set; }
        public string BondCodeUpper { get; set; }
        public string BondCodeBase { get; set; }
        public string ShortName { get; set; }
        public DateTime? MaturityDate { get; set; }
        public string MaturityText { get; set; }
        public string RemainDays { get; set; }
        public decimal Amount { get; set; }
        public bool HasAmount { get; set; }
        public decimal? YieldVal { get; set; }
        public string YieldText { get; set; }
        public string Remark { get; set; }
        public string Account { get; set; }

        public string FormatShort()
        {
            string yPart = !string.IsNullOrEmpty(YieldText) ? (" 收益:" + YieldText) : "";
            return string.Format("[{0}] 账户:{1} | 代码:{2} | {3} | 金额:{4:N2}万{5}",
                Section, Account, BondCode, Remark, Amount, yPart);
        }
    }

    public class ParsedSummaryTable
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public string CanonicalKey { get; set; }
        public string LooseKey { get; set; }
        public string SheetName { get; set; }
        public bool HasYieldColumn { get; set; }
        public List<SummaryRowItem> Rows { get; set; }
        public decimal TotalAmount { get; set; }
        public string ReadError { get; set; }

        public ParsedSummaryTable()
        {
            Rows = new List<SummaryRowItem>();
        }
    }

    public enum FileMatchStatus
    {
        ExactMatch,
        DiffFound,
        OnlyInSystem,
        OnlyInManual,
        ReadError
    }

    public class RowDiffItem
    {
        public string Kind { get; set; } // "数值差异" / "辅助列差异" / "系统多出(手搓漏掉)" / "手搓多出(系统漏掉)" / "合并提示"
        public bool IsMinor { get; set; }
        public SummaryRowItem SystemRow { get; set; }
        public SummaryRowItem ManualRow { get; set; }
        public string Detail { get; set; }
    }

    public class FileMatchResult
    {
        public string DisplayName { get; set; }
        public FileMatchStatus Status { get; set; }
        public ParsedSummaryTable SystemTable { get; set; }
        public ParsedSummaryTable ManualTable { get; set; }
        public int SystemRowCount { get { return SystemTable != null ? SystemTable.Rows.Count : 0; } }
        public int ManualRowCount { get { return ManualTable != null ? ManualTable.Rows.Count : 0; } }
        public decimal SystemTotalAmount { get { return SystemTable != null ? SystemTable.TotalAmount : 0m; } }
        public decimal ManualTotalAmount { get { return ManualTable != null ? ManualTable.TotalAmount : 0m; } }
        public decimal AmountDiff { get { return SystemTotalAmount - ManualTotalAmount; } }
        public List<RowDiffItem> Diffs { get; set; }
        public List<string> Notes { get; set; }
        public string SummaryText { get; set; }

        public FileMatchResult()
        {
            Diffs = new List<RowDiffItem>();
            Notes = new List<string>();
        }
    }

    public class SummaryMatchReport
    {
        public List<FileMatchResult> FileResults { get; set; }
        public int TotalPaired { get; set; }
        public int ExactMatchCount { get; set; }
        public int DiffFileCount { get; set; }
        public int OnlyInSystemCount { get; set; }
        public int OnlyInManualCount { get; set; }
        public int ErrorFileCount { get; set; }
        public int TotalSystemRows { get; set; }
        public int TotalManualRows { get; set; }
        public decimal TotalSystemAmount { get; set; }
        public decimal TotalManualAmount { get; set; }

        public bool AllMatched
        {
            get
            {
                return FileResults.Count > 0
                    && DiffFileCount == 0
                    && OnlyInSystemCount == 0
                    && OnlyInManualCount == 0
                    && ErrorFileCount == 0;
            }
        }

        public SummaryMatchReport()
        {
            FileResults = new List<FileMatchResult>();
        }
    }

    public static class SummaryMatcher
    {
        private const decimal AmountTolerance = 0.0001m;
        private const decimal YieldTolerance = 0.0001m;

        public static List<string> CollectExcelFiles(IEnumerable<string> paths)
        {
            List<string> files = new List<string>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string raw in paths ?? Enumerable.Empty<string>())
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                string p = raw.Trim();
                if (Directory.Exists(p))
                {
                    foreach (string f in Directory.GetFiles(p, "*.xlsx", SearchOption.TopDirectoryOnly)
                        .Concat(Directory.GetFiles(p, "*.xlsm", SearchOption.TopDirectoryOnly)))
                    {
                        string fn = Path.GetFileName(f);
                        if (fn.StartsWith("~$")) continue;
                        if (seen.Add(f)) files.Add(f);
                    }
                }
                else if (File.Exists(p))
                {
                    string ext = Path.GetExtension(p).ToLowerInvariant();
                    string fn = Path.GetFileName(p);
                    if ((ext == ".xlsx" || ext == ".xlsm") && !fn.StartsWith("~$"))
                    {
                        if (seen.Add(p)) files.Add(p);
                    }
                }
            }

            files.Sort(StringComparer.OrdinalIgnoreCase);
            return files;
        }

        public static string NormalizeFileKey(string fileName, bool stripSummarySuffix)
        {
            string stem = Path.GetFileNameWithoutExtension(fileName ?? "").Trim();
            // Strip leading dates like "2026.12.29 ", "2026-12-29", "12.29 ", "12月29日"
            stem = Regex.Replace(stem, @"^\d{4}\s*[./年-]\s*\d{1,2}\s*[./月-]\s*\d{1,2}\s*[日号]?\s*", "");
            stem = Regex.Replace(stem, @"^\d{1,2}\s*[./月-]\s*\d{1,2}\s*[日号]?\s*", "");
            // Remove all whitespace and common separators
            stem = Regex.Replace(stem, @"[\s\u3000_\-—]+", "");
            if (stripSummarySuffix)
            {
                stem = Regex.Replace(stem, @"(委外汇总表|汇总表|委外汇总|汇总)$", "");
            }
            return stem.ToUpperInvariant();
        }

        public static ParsedSummaryTable ParseSummaryFile(string filePath)
        {
            ParsedSummaryTable tbl = new ParsedSummaryTable
            {
                FilePath = filePath,
                FileName = Path.GetFileName(filePath),
                CanonicalKey = NormalizeFileKey(Path.GetFileName(filePath), false),
                LooseKey = NormalizeFileKey(Path.GetFileName(filePath), true)
            };

            try
            {
                string sheetName;
                RiriyingExporter.SheetGrid grid = RiriyingExporter.LoadFirstSheetGrid(filePath, out sheetName);
                tbl.SheetName = sheetName;

                if (grid == null || grid.MaxRow == 0)
                {
                    return tbl;
                }

                // 1. Locate header row (scan rows 1..5)
                int headerRow = 1;
                int colCode = -1, colName = -1, colMat = -1, colRemain = -1, colAmt = -1, colYield = -1, colRemark = -1, colAcct = -1;

                int maxScan = Math.Min(grid.MaxRow, 5);
                for (int r = 1; r <= maxScan; r++)
                {
                    int hits = 0;
                    int cCode = -1, cName = -1, cMat = -1, cRem = -1, cAmt = -1, cYld = -1, cRmk = -1, cAct = -1;
                    for (int c = 1; c <= Math.Max(grid.MaxCol, 12); c++)
                    {
                        string h = RiriyingExporter.CleanText(grid.Get(r, c));
                        if (string.IsNullOrEmpty(h)) continue;
                        if (h.Contains("债券代码") || h == "代码") { cCode = c; hits++; }
                        else if (h.Contains("简称")) { cName = c; hits++; }
                        else if (h.Contains("到期日")) { cMat = c; hits++; }
                        else if (h.Contains("剩余天数") || h.Contains("剩余期限")) { cRem = c; hits++; }
                        else if (h.Contains("金额") || h.Contains("面额")) { cAmt = c; hits++; }
                        else if (h.Contains("收益率") || h == "收益") { cYld = c; hits++; }
                        else if (h.Contains("备注") || h.Contains("方向")) { cRmk = c; hits++; }
                        else if (h.Contains("账户") || h.Contains("产品") || h.Contains("户名")) { cAct = c; hits++; }
                    }
                    if (hits >= 3)
                    {
                        headerRow = r;
                        colCode = cCode; colName = cName; colMat = cMat; colRemain = cRem;
                        colAmt = cAmt; colYield = cYld; colRemark = cRmk; colAcct = cAct;
                        break;
                    }
                }

                // Fallback positional layout if header wasn't standard
                if (colCode < 0 && colAmt < 0)
                {
                    bool guess8 = grid.MaxCol >= 8;
                    colCode = 1; colName = 2; colMat = 3; colRemain = 4; colAmt = 5;
                    if (guess8) { colYield = 6; colRemark = 7; colAcct = 8; }
                    else { colYield = -1; colRemark = 6; colAcct = 7; }
                }

                tbl.HasYieldColumn = (colYield > 0);

                string currentSection = "NORMAL";
                for (int r = headerRow + 1; r <= grid.MaxRow; r++)
                {
                    // Collect non-empty cells in this row
                    string c1 = colCode > 0 ? RiriyingExporter.CleanText(grid.Get(r, colCode)) : RiriyingExporter.CleanText(grid.Get(r, 1));
                    string firstCell = RiriyingExporter.CleanText(grid.Get(r, 1));
                    int nonEmptyCount = 0;
                    for (int c = 1; c <= grid.MaxCol; c++)
                    {
                        if (!string.IsNullOrEmpty(RiriyingExporter.CleanText(grid.Get(r, c))))
                            nonEmptyCount++;
                    }
                    if (nonEmptyCount == 0) continue;

                    // Section header row? (e.g. "AA+", "ABS", "ABN" alone in column A)
                    string secProbe = !string.IsNullOrEmpty(firstCell) ? firstCell.ToUpperInvariant() : c1.ToUpperInvariant();
                    if (nonEmptyCount <= 2 && (secProbe == "AA+" || secProbe == "ABS" || secProbe == "ABN"))
                    {
                        currentSection = secProbe;
                        continue;
                    }

                    // Skip subtotal / total rows ("合计", "总计", "小计")
                    if (firstCell == "合计" || firstCell == "总计" || firstCell == "小计" || firstCell.StartsWith("合计") || firstCell.StartsWith("总计"))
                    {
                        continue;
                    }

                    string code = colCode > 0 ? RiriyingExporter.CleanText(grid.Get(r, colCode)) : "";
                    string shortName = colName > 0 ? RiriyingExporter.CleanText(grid.Get(r, colName)) : "";
                    object matRaw = colMat > 0 ? grid.Get(r, colMat) : null;
                    string remain = colRemain > 0 ? RiriyingExporter.CleanText(grid.Get(r, colRemain)) : "";
                    object amtRaw = colAmt > 0 ? grid.Get(r, colAmt) : null;
                    object yldRaw = colYield > 0 ? grid.Get(r, colYield) : null;
                    string remark = colRemark > 0 ? RiriyingExporter.CleanText(grid.Get(r, colRemark)) : "";
                    string acct = colAcct > 0 ? RiriyingExporter.CleanText(grid.Get(r, colAcct)) : "";

                    // Skip rows with no code and no account and no amount
                    if (string.IsNullOrEmpty(code) && string.IsNullOrEmpty(acct) && amtRaw == null)
                        continue;
                    // Skip accidental repeated header rows
                    if (code.Contains("债券代码") || acct == "账户")
                        continue;

                    decimal? amtDec = ParseDecimalValue(amtRaw);
                    decimal? yldDec = ParseYieldValue(yldRaw);
                    string yldText = FormatYieldDisplay(yldDec, yldRaw);

                    DateTime? matDate = RiriyingExporter.ParseUserDate(matRaw, DateTime.Today);
                    string matText = matDate.HasValue
                        ? matDate.Value.ToString("yyyy-MM-dd")
                        : RiriyingExporter.CleanText(matRaw);

                    string codeUpper = code.ToUpperInvariant();
                    string codeBase = Regex.Replace(codeUpper, @"\.(IB|SH|SZ)$", "");

                    SummaryRowItem item = new SummaryRowItem
                    {
                        RowNum = r,
                        Section = currentSection,
                        BondCode = code,
                        BondCodeUpper = codeUpper,
                        BondCodeBase = codeBase,
                        ShortName = shortName,
                        MaturityDate = matDate,
                        MaturityText = matText,
                        RemainDays = remain,
                        Amount = amtDec ?? 0m,
                        HasAmount = amtDec.HasValue,
                        YieldVal = yldDec,
                        YieldText = yldText,
                        Remark = remark,
                        Account = acct
                    };

                    tbl.Rows.Add(item);
                    tbl.TotalAmount += item.Amount;
                }
            }
            catch (Exception ex)
            {
                tbl.ReadError = ex.Message;
            }

            return tbl;
        }

        public static SummaryMatchReport CompareFiles(
            IEnumerable<string> systemPaths,
            IEnumerable<string> manualPaths,
            SummaryMatchOptions options = null)
        {
            SummaryMatchOptions opt = options ?? new SummaryMatchOptions();
            SummaryMatchReport report = new SummaryMatchReport();

            List<string> sysFiles = CollectExcelFiles(systemPaths);
            List<string> manFiles = CollectExcelFiles(manualPaths);

            List<ParsedSummaryTable> sysTables = sysFiles.Select(ParseSummaryFile).ToList();
            List<ParsedSummaryTable> manTables = manFiles.Select(ParseSummaryFile).ToList();

            foreach (var t in sysTables) { report.TotalSystemRows += t.Rows.Count; report.TotalSystemAmount += t.TotalAmount; }
            foreach (var t in manTables) { report.TotalManualRows += t.Rows.Count; report.TotalManualAmount += t.TotalAmount; }

            // Pair system tables and manual tables
            List<ParsedSummaryTable> unmatchedSys = new List<ParsedSummaryTable>(sysTables);
            List<ParsedSummaryTable> unmatchedMan = new List<ParsedSummaryTable>(manTables);
            List<Tuple<ParsedSummaryTable, ParsedSummaryTable>> pairs = new List<Tuple<ParsedSummaryTable, ParsedSummaryTable>>();

            // Pass 1: exact CanonicalKey
            PairByKey(unmatchedSys, unmatchedMan, pairs, t => t.CanonicalKey);
            // Pass 2: LooseKey (without 汇总表/委外汇总表 suffix)
            PairByKey(unmatchedSys, unmatchedMan, pairs, t => t.LooseKey);
            // Pass 3: unambiguous containment on LooseKey
            for (int i = unmatchedSys.Count - 1; i >= 0; i--)
            {
                ParsedSummaryTable st = unmatchedSys[i];
                if (string.IsNullOrEmpty(st.LooseKey)) continue;
                List<ParsedSummaryTable> cands = unmatchedMan.Where(mt =>
                    !string.IsNullOrEmpty(mt.LooseKey)
                    && (mt.LooseKey.Contains(st.LooseKey) || st.LooseKey.Contains(mt.LooseKey))).ToList();
                if (cands.Count == 1)
                {
                    pairs.Add(Tuple.Create(st, cands[0]));
                    unmatchedSys.RemoveAt(i);
                    unmatchedMan.Remove(cands[0]);
                }
            }

            // Evaluate paired tables
            foreach (var pair in pairs.OrderBy(p => p.Item1.FileName, StringComparer.OrdinalIgnoreCase))
            {
                FileMatchResult res = CompareSinglePair(pair.Item1, pair.Item2, opt);
                report.FileResults.Add(res);
                report.TotalPaired++;
                if (res.Status == FileMatchStatus.ExactMatch) report.ExactMatchCount++;
                else if (res.Status == FileMatchStatus.ReadError) report.ErrorFileCount++;
                else report.DiffFileCount++;
            }

            // System-only files
            foreach (var st in unmatchedSys.OrderBy(t => t.FileName, StringComparer.OrdinalIgnoreCase))
            {
                report.OnlyInSystemCount++;
                report.FileResults.Add(new FileMatchResult
                {
                    DisplayName = st.FileName,
                    Status = FileMatchStatus.OnlyInSystem,
                    SystemTable = st,
                    SummaryText = string.Format("仅系统生成有此表（手搓缺失），共 {0} 笔 / {1:N2} 万元", st.Rows.Count, st.TotalAmount)
                });
            }

            // Manual-only files
            foreach (var mt in unmatchedMan.OrderBy(t => t.FileName, StringComparer.OrdinalIgnoreCase))
            {
                report.OnlyInManualCount++;
                report.FileResults.Add(new FileMatchResult
                {
                    DisplayName = mt.FileName,
                    Status = FileMatchStatus.OnlyInManual,
                    ManualTable = mt,
                    SummaryText = string.Format("仅手搓有此表（系统未生成），共 {0} 笔 / {1:N2} 万元", mt.Rows.Count, mt.TotalAmount)
                });
            }

            return report;
        }

        private static void PairByKey(
            List<ParsedSummaryTable> sysList,
            List<ParsedSummaryTable> manList,
            List<Tuple<ParsedSummaryTable, ParsedSummaryTable>> pairs,
            Func<ParsedSummaryTable, string> keySelector)
        {
            for (int i = sysList.Count - 1; i >= 0; i--)
            {
                string sk = keySelector(sysList[i]);
                if (string.IsNullOrEmpty(sk)) continue;
                int idx = manList.FindIndex(m => string.Equals(keySelector(m), sk, StringComparison.OrdinalIgnoreCase));
                if (idx >= 0)
                {
                    pairs.Add(Tuple.Create(sysList[i], manList[idx]));
                    sysList.RemoveAt(i);
                    manList.RemoveAt(idx);
                }
            }
        }

        private static FileMatchResult CompareSinglePair(
            ParsedSummaryTable sys,
            ParsedSummaryTable man,
            SummaryMatchOptions opt)
        {
            string dispName = string.Equals(sys.FileName, man.FileName, StringComparison.OrdinalIgnoreCase)
                ? sys.FileName
                : (sys.FileName + "  ⇄  " + man.FileName);

            FileMatchResult res = new FileMatchResult
            {
                DisplayName = dispName,
                SystemTable = sys,
                ManualTable = man
            };

            if (!string.IsNullOrEmpty(sys.ReadError) || !string.IsNullOrEmpty(man.ReadError))
            {
                res.Status = FileMatchStatus.ReadError;
                res.SummaryText = "读取失败：" + (sys.ReadError ?? "") + " " + (man.ReadError ?? "");
                return res;
            }

            bool compareYield = opt.StrictYield && sys.HasYieldColumn && man.HasYieldColumn;
            if (sys.HasYieldColumn != man.HasYieldColumn)
            {
                res.Notes.Add(string.Format("提示：系统表{0}收益率列，手搓表{1}收益率列。",
                    sys.HasYieldColumn ? "含" : "不含", man.HasYieldColumn ? "含" : "不含"));
            }

            List<SummaryRowItem> remSys = new List<SummaryRowItem>(sys.Rows);
            List<SummaryRowItem> remMan = new List<SummaryRowItem>(man.Rows);

            // Stage 1: Exact match (Account + BondCodeUpper + Remark + Amount + [Section] + [Yield])
            for (int i = remSys.Count - 1; i >= 0; i--)
            {
                SummaryRowItem s = remSys[i];
                int hitIdx = -1;
                for (int j = 0; j < remMan.Count; j++)
                {
                    SummaryRowItem m = remMan[j];
                    if (IsCoreRowExactMatch(s, m, opt.StrictSection, compareYield))
                    {
                        hitIdx = j;
                        break;
                    }
                }
                if (hitIdx >= 0)
                {
                    SummaryRowItem m = remMan[hitIdx];
                    if (opt.StrictAuxFields)
                    {
                        List<string> auxDiffs = GetAuxDiffs(s, m);
                        if (auxDiffs.Count > 0)
                        {
                            res.Diffs.Add(new RowDiffItem
                            {
                                Kind = "辅助列差异",
                                IsMinor = false,
                                SystemRow = s,
                                ManualRow = m,
                                Detail = string.Format("系统第{0}行 vs 手搓第{1}行（{2} / {3}）：{4}",
                                    s.RowNum, m.RowNum, s.Account, s.BondCode, string.Join("；", auxDiffs))
                            });
                        }
                    }
                    remSys.RemoveAt(i);
                    remMan.RemoveAt(hitIdx);
                }
            }

            // Stage 1.5: Check unmerged duplicate rows (same Account + BondCodeBase + Remark whose summed amount matches!)
            if (remSys.Count > 0 && remMan.Count > 0)
            {
                DetectUnmergedMatches(remSys, remMan, opt.StrictSection, compareYield, res);
            }

            // Stage 2: Pair remaining rows by same trade identity (Account + BondCodeBase + Remark) to report field diffs
            for (int i = remSys.Count - 1; i >= 0; i--)
            {
                SummaryRowItem s = remSys[i];
                int hitIdx = remMan.FindIndex(m =>
                    string.Equals(s.Account, m.Account, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(s.BondCodeBase, m.BondCodeBase, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(s.Remark, m.Remark, StringComparison.OrdinalIgnoreCase));

                if (hitIdx < 0)
                {
                    // Fallback: same Account + BondCodeBase (even if Remark differs, e.g. 一级买入 vs 二级买入)
                    hitIdx = remMan.FindIndex(m =>
                        string.Equals(s.Account, m.Account, StringComparison.OrdinalIgnoreCase)
                        && string.Equals(s.BondCodeBase, m.BondCodeBase, StringComparison.OrdinalIgnoreCase));
                }

                if (hitIdx >= 0)
                {
                    SummaryRowItem m = remMan[hitIdx];
                    List<string> diffs = new List<string>();
                    if (Math.Abs(s.Amount - m.Amount) > AmountTolerance)
                    {
                        decimal d = s.Amount - m.Amount;
                        diffs.Add(string.Format("金额不一致（系统 {0:N2} vs 手搓 {1:N2}，差 {2:+0.##;-0.##;0}万）", s.Amount, m.Amount, d));
                    }
                    if (opt.StrictSection && !string.Equals(s.Section, m.Section, StringComparison.OrdinalIgnoreCase))
                    {
                        diffs.Add(string.Format("分区不一致（系统 {0} vs 手搓 {1}）", s.Section, m.Section));
                    }
                    if (!string.Equals(s.Remark, m.Remark, StringComparison.OrdinalIgnoreCase))
                    {
                        diffs.Add(string.Format("备注/方向不一致（系统 {0} vs 手搓 {1}）", s.Remark, m.Remark));
                    }
                    if (!string.Equals(s.BondCodeUpper, m.BondCodeUpper, StringComparison.OrdinalIgnoreCase))
                    {
                        diffs.Add(string.Format("代码格式不一致（系统 {0} vs 手搓 {1}）", s.BondCode, m.BondCode));
                    }
                    if (compareYield && !YieldEquals(s, m))
                    {
                        diffs.Add(string.Format("收益率不一致（系统 {0} vs 手搓 {1}）",
                            string.IsNullOrEmpty(s.YieldText) ? "空" : s.YieldText,
                            string.IsNullOrEmpty(m.YieldText) ? "空" : m.YieldText));
                    }
                    if (opt.StrictAuxFields)
                    {
                        diffs.AddRange(GetAuxDiffs(s, m));
                    }

                    res.Diffs.Add(new RowDiffItem
                    {
                        Kind = "数值差异",
                        IsMinor = false,
                        SystemRow = s,
                        ManualRow = m,
                        Detail = string.Format("系统第{0}行 vs 手搓第{1}行（{2} / {3}）：{4}",
                            s.RowNum, m.RowNum, s.Account, s.BondCode, string.Join("；", diffs))
                    });

                    remSys.RemoveAt(i);
                    remMan.RemoveAt(hitIdx);
                }
            }

            // Stage 2.5: Pair remaining rows with same Account + Remark + Amount + [Yield] (different BondCode => likely wrong bond code / 串码!)
            for (int i = remSys.Count - 1; i >= 0; i--)
            {
                SummaryRowItem s = remSys[i];
                int hitIdx = remMan.FindIndex(m =>
                    string.Equals(s.Account, m.Account, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(s.Remark, m.Remark, StringComparison.OrdinalIgnoreCase)
                    && Math.Abs(s.Amount - m.Amount) <= AmountTolerance
                    && (!compareYield || YieldEquals(s, m))
                    && (!opt.StrictSection || string.Equals(s.Section, m.Section, StringComparison.OrdinalIgnoreCase)));

                if (hitIdx >= 0)
                {
                    SummaryRowItem m = remMan[hitIdx];
                    string yStr = compareYield
                        ? (" | 收益率:" + (string.IsNullOrEmpty(m.YieldText) ? "-" : m.YieldText))
                        : "";
                    res.Diffs.Add(new RowDiffItem
                    {
                        Kind = "债券代码差异",
                        IsMinor = false,
                        SystemRow = s,
                        ManualRow = m,
                        Detail = string.Format(
                            "产品:{0} | 方向:{1} | 金额:{2:N2}万{3} — 债券代码不一致（手搓第{4}行:{5} {6} vs 系统第{7}行:{8} {9}）",
                            m.Account, m.Remark, m.Amount, yStr,
                            m.RowNum, m.BondCode, m.ShortName,
                            s.RowNum, s.BondCode, s.ShortName)
                    });
                    remSys.RemoveAt(i);
                    remMan.RemoveAt(hitIdx);
                }
            }

            // Stage 3: Remaining unmatched rows = Missing / Extra
            foreach (SummaryRowItem s in remSys.OrderBy(x => x.RowNum))
            {
                res.Diffs.Add(new RowDiffItem
                {
                    Kind = "系统多出(手搓漏掉)",
                    IsMinor = false,
                    SystemRow = s,
                    Detail = string.Format("系统第{0}行：{1}", s.RowNum, s.FormatShort())
                });
            }

            foreach (SummaryRowItem m in remMan.OrderBy(x => x.RowNum))
            {
                res.Diffs.Add(new RowDiffItem
                {
                    Kind = "手搓多出(系统漏掉)",
                    IsMinor = false,
                    ManualRow = m,
                    Detail = string.Format("手搓第{0}行：{1}", m.RowNum, m.FormatShort())
                });
            }

            int majorDiffs = res.Diffs.Count(d => !d.IsMinor);
            if (majorDiffs == 0 && Math.Abs(res.AmountDiff) <= AmountTolerance)
            {
                res.Status = FileMatchStatus.ExactMatch;
                res.SummaryText = res.Notes.Count > 0
                    ? ("完全一致（" + string.Join("；", res.Notes) + "）")
                    : string.Format("完全一致（{0} 笔 / {1:N2} 万元）", sys.Rows.Count, sys.TotalAmount);
            }
            else
            {
                res.Status = FileMatchStatus.DiffFound;
                List<string> parts = new List<string>();
                if (sys.Rows.Count != man.Rows.Count)
                    parts.Add(string.Format("笔数差 {0:+0;-0;0}", sys.Rows.Count - man.Rows.Count));
                if (Math.Abs(res.AmountDiff) > AmountTolerance)
                    parts.Add(string.Format("金额差 {0:+0.##;-0.##;0}万", res.AmountDiff));
                parts.Add(string.Format("{0} 处明细差异", majorDiffs));
                res.SummaryText = string.Join("，", parts);
            }

            return res;
        }

        private static void DetectUnmergedMatches(
            List<SummaryRowItem> remSys,
            List<SummaryRowItem> remMan,
            bool strictSection,
            bool compareYield,
            FileMatchResult res)
        {
            // Case A: 1 system row equals sum of 2+ manual rows with same (Account, BondCodeUpper, Remark, [Section], [Yield])
            for (int i = remSys.Count - 1; i >= 0; i--)
            {
                SummaryRowItem s = remSys[i];
                List<SummaryRowItem> manGroup = remMan.Where(m => SameTradeKeyNoAmount(s, m, strictSection, compareYield)).ToList();
                if (manGroup.Count >= 2 && Math.Abs(manGroup.Sum(x => x.Amount) - s.Amount) <= AmountTolerance)
                {
                    string rowsStr = string.Join("+", manGroup.Select(x => string.Format("第{0}行({1:N2}万)", x.RowNum, x.Amount)));
                    res.Diffs.Add(new RowDiffItem
                    {
                        Kind = "合并提示",
                        IsMinor = false,
                        SystemRow = s,
                        Detail = string.Format("手搓未合并：系统第{0}行({1} / {2}，{3:N2}万) = 手搓 {4}（总额一致）",
                            s.RowNum, s.Account, s.BondCode, s.Amount, rowsStr)
                    });
                    remSys.RemoveAt(i);
                    foreach (var m in manGroup) remMan.Remove(m);
                }
            }

            // Case B: 1 manual row equals sum of 2+ system rows
            for (int j = remMan.Count - 1; j >= 0; j--)
            {
                SummaryRowItem m = remMan[j];
                List<SummaryRowItem> sysGroup = remSys.Where(s => SameTradeKeyNoAmount(s, m, strictSection, compareYield)).ToList();
                if (sysGroup.Count >= 2 && Math.Abs(sysGroup.Sum(x => x.Amount) - m.Amount) <= AmountTolerance)
                {
                    string rowsStr = string.Join("+", sysGroup.Select(x => string.Format("第{0}行({1:N2}万)", x.RowNum, x.Amount)));
                    res.Diffs.Add(new RowDiffItem
                    {
                        Kind = "合并提示",
                        IsMinor = false,
                        ManualRow = m,
                        Detail = string.Format("系统未合并：手搓第{0}行({1} / {2}，{3:N2}万) = 系统 {4}（总额一致）",
                            m.RowNum, m.Account, m.BondCode, m.Amount, rowsStr)
                    });
                    remMan.RemoveAt(j);
                    foreach (var s in sysGroup) remSys.Remove(s);
                }
            }
        }

        private static bool SameTradeKeyNoAmount(SummaryRowItem s, SummaryRowItem m, bool strictSection, bool compareYield)
        {
            if (strictSection && !string.Equals(s.Section, m.Section, StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals(s.Account, m.Account, StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals(s.BondCodeUpper, m.BondCodeUpper, StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals(s.Remark, m.Remark, StringComparison.OrdinalIgnoreCase)) return false;
            if (compareYield && !YieldEquals(s, m)) return false;
            return true;
        }

        private static bool IsCoreRowExactMatch(SummaryRowItem s, SummaryRowItem m, bool strictSection, bool compareYield)
        {
            if (!SameTradeKeyNoAmount(s, m, strictSection, compareYield)) return false;
            return Math.Abs(s.Amount - m.Amount) <= AmountTolerance;
        }

        private static bool YieldEquals(SummaryRowItem s, SummaryRowItem m)
        {
            if (s.YieldVal.HasValue && m.YieldVal.HasValue)
            {
                return Math.Abs(s.YieldVal.Value - m.YieldVal.Value) <= YieldTolerance;
            }
            return string.Equals(s.YieldText ?? "", m.YieldText ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static List<string> GetAuxDiffs(SummaryRowItem s, SummaryRowItem m)
        {
            List<string> diffs = new List<string>();
            if (!string.Equals(s.ShortName ?? "", m.ShortName ?? "", StringComparison.OrdinalIgnoreCase))
            {
                diffs.Add(string.Format("简称不同（系统:{0} vs 手搓:{1}）", s.ShortName, m.ShortName));
            }
            bool matEq = (s.MaturityDate.HasValue && m.MaturityDate.HasValue)
                ? (s.MaturityDate.Value.Date == m.MaturityDate.Value.Date)
                : string.Equals(s.MaturityText ?? "", m.MaturityText ?? "", StringComparison.OrdinalIgnoreCase);
            if (!matEq)
            {
                diffs.Add(string.Format("到期日不同（系统:{0} vs 手搓:{1}）", s.MaturityText, m.MaturityText));
            }
            return diffs;
        }

        private static decimal? ParseDecimalValue(object raw)
        {
            if (raw == null || raw is bool) return null;
            if (raw is decimal) return (decimal)raw;
            if (raw is int) return (decimal)(int)raw;
            if (raw is long) return (decimal)(long)raw;
            if (raw is double)
            {
                try { return Convert.ToDecimal((double)raw); } catch { return null; }
            }
            string s = RiriyingExporter.CleanText(raw).Replace(",", "");
            if (string.IsNullOrEmpty(s)) return null;
            decimal d;
            if (decimal.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return d;
            return null;
        }

        private static decimal? ParseYieldValue(object raw)
        {
            if (raw == null) return null;
            if (raw is double || raw is decimal || raw is int || raw is long)
            {
                return ParseDecimalValue(raw);
            }
            string s = RiriyingExporter.CleanText(raw).Replace("%", "").Replace("％", "").Trim();
            if (string.IsNullOrEmpty(s)) return null;
            decimal d;
            if (decimal.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return d;
            return null;
        }

        private static string FormatYieldDisplay(decimal? val, object raw)
        {
            if (val.HasValue)
            {
                return val.Value.ToString("0.####", CultureInfo.InvariantCulture);
            }
            return RiriyingExporter.CleanText(raw);
        }

        public static string BuildPlainTextReport(SummaryMatchReport report)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("==================== 汇总表核对报告（Match） ====================");
            sb.AppendLine(string.Format("核对结论：{0}", report.AllMatched ? "✅ 全部一致（零差异）" : "❌ 发现差异，请核查以下明细"));
            sb.AppendLine(string.Format("配对表数：{0}（一致 {1} / 有差异 {2} / 仅系统有 {3} / 仅手搓有 {4}）",
                report.TotalPaired, report.ExactMatchCount, report.DiffFileCount, report.OnlyInSystemCount, report.OnlyInManualCount));
            sb.AppendLine(string.Format("总笔数：系统 {0} 笔 vs 手搓 {1} 笔（差 {2:+0;-0;0}）",
                report.TotalSystemRows, report.TotalManualRows, report.TotalSystemRows - report.TotalManualRows));
            sb.AppendLine(string.Format("总金额：系统 {0:N2} 万元 vs 手搓 {1:N2} 万元（差 {2:+0.##;-0.##;0} 万元）",
                report.TotalSystemAmount, report.TotalManualAmount, report.TotalSystemAmount - report.TotalManualAmount));
            sb.AppendLine();

            foreach (FileMatchResult fr in report.FileResults)
            {
                string tag = fr.Status == FileMatchStatus.ExactMatch ? "[✅ 一致]"
                    : (fr.Status == FileMatchStatus.OnlyInSystem ? "[⚠️ 仅系统有]"
                    : (fr.Status == FileMatchStatus.OnlyInManual ? "[⚠️ 仅手搓有]" : "[❌ 有差异]"));
                sb.AppendLine(string.Format("{0} {1} — {2}", tag, fr.DisplayName, fr.SummaryText));
                foreach (RowDiffItem d in fr.Diffs)
                {
                    sb.AppendLine(string.Format("    • [{0}] {1}", d.Kind, d.Detail));
                }
            }
            return sb.ToString();
        }

        private static string HtmlEsc(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        public static string SaveHtmlReport(SummaryMatchReport report, string targetDir, string sysSource, string manSource)
        {
            string outDir = targetDir;
            if (string.IsNullOrWhiteSpace(outDir) || !Directory.Exists(outDir))
            {
                outDir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }
            string fileName = string.Format("汇总表核对报告_{0:yyyyMMdd_HHmmss}.html", DateTime.Now);
            string fullPath = Path.Combine(outDir, fileName);
            string html = BuildHtmlReport(report, sysSource, manSource);
            File.WriteAllText(fullPath, html, new UTF8Encoding(false));
            return fullPath;
        }

        public static string BuildHtmlReport(SummaryMatchReport report, string sysSource, string manSource)
        {
            bool ok = report.AllMatched;
            decimal totalDiff = report.TotalSystemAmount - report.TotalManualAmount;
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<!DOCTYPE html><html lang=\"zh-CN\"><head><meta charset=\"UTF-8\">");
            sb.AppendLine("<title>汇总表核对报告（Match）</title>");
            sb.AppendLine("<style>");
            sb.AppendLine("body{font-family:'Microsoft YaHei UI','Microsoft YaHei',system-ui,sans-serif;background:#f7f7f8;color:#111827;margin:0;padding:28px;}");
            sb.AppendLine(".wrap{max-width:1180px;margin:0 auto;}");
            sb.AppendLine(".header{background:#fff;border:1px solid #e5e7eb;border-radius:10px;padding:18px 22px;margin-bottom:14px;}");
            sb.AppendLine(".header h1{margin:0 0 6px 0;font-size:19px;font-weight:600;letter-spacing:-0.01em;}");
            sb.AppendLine(".meta{color:#6b7280;font-size:13px;line-height:1.6;}");
            sb.AppendLine(".banner{border-radius:8px;padding:12px 16px;font-weight:600;font-size:14px;margin-bottom:14px;}");
            sb.AppendLine(".banner.ok{background:#ecfdf5;color:#047857;border:1px solid #a7f3d0;}");
            sb.AppendLine(".banner.err{background:#fef2f2;color:#b91c1c;border:1px solid #fecaca;}");
            sb.AppendLine(".kpis{display:flex;gap:12px;flex-wrap:wrap;margin-bottom:14px;}");
            sb.AppendLine(".kpi{flex:1;min-width:160px;background:#fff;border:1px solid #e5e7eb;border-radius:8px;padding:12px 16px;}");
            sb.AppendLine(".kpi .lb{font-size:12px;color:#6b7280;margin-bottom:4px;}");
            sb.AppendLine(".kpi .vl{font-size:18px;font-weight:600;color:#111827;}");
            sb.AppendLine(".card{background:#fff;border:1px solid #e5e7eb;border-radius:10px;padding:16px 20px;margin-bottom:14px;}");
            sb.AppendLine(".card h2{margin:0 0 12px 0;font-size:14px;font-weight:600;color:#111827;}");
            sb.AppendLine("table{width:100%;border-collapse:collapse;font-size:13px;}");
            sb.AppendLine("th,td{border-bottom:1px solid #e5e7eb;padding:8px 10px;text-align:left;vertical-align:top;}");
            sb.AppendLine("th{background:#f3f4f6;font-weight:600;color:#374151;border-top:1px solid #e5e7eb;}");
            sb.AppendLine("tr.ok td:first-child{color:#047857;font-weight:600;}");
            sb.AppendLine("tr.err{background:#fef2f2;}tr.err td:first-child{color:#b91c1c;font-weight:600;}");
            sb.AppendLine("tr.warn{background:#fffbeb;}tr.warn td:first-child{color:#b45309;font-weight:600;}");
            sb.AppendLine(".num{text-align:right;font-variant-numeric:tabular-nums;}");
            sb.AppendLine(".tag{display:inline-block;padding:2px 8px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}");
            sb.AppendLine(".tag-code,.tag-val{background:#fef2f2;color:#b91c1c;border:1px solid #fecaca;}");
            sb.AppendLine(".tag-sys,.tag-man{background:#f3f4f6;color:#374151;border:1px solid #e5e7eb;}");
            sb.AppendLine(".tag-merge{background:#fffbeb;color:#b45309;border:1px solid #fde68a;}");
            sb.AppendLine("</style></head><body><div class=\"wrap\">");

            sb.AppendLine("<div class=\"header\"><h1>汇总表核对报告（Match）</h1>");
            sb.AppendFormat("<div class=\"meta\">生成时间：{0:yyyy-MM-dd HH:mm:ss} ｜ 系统表来源：{1} ｜ 手搓表来源：{2}</div></div>",
                DateTime.Now, HtmlEsc(string.IsNullOrEmpty(sysSource) ? "已选系统文件" : sysSource),
                HtmlEsc(string.IsNullOrEmpty(manSource) ? "已选手搓文件" : manSource));

            sb.AppendFormat("<div class=\"banner {0}\">{1}</div>",
                ok ? "ok" : "err",
                ok
                    ? string.Format("✅ 全部一致！共核对 {0} 个汇总表，总笔数 {1} 笔，总金额 {2:N2} 万元，零差异。",
                        report.TotalPaired, report.TotalSystemRows, report.TotalSystemAmount)
                    : string.Format("❌ 发现差异！一致 {0} 个 / 有差异 {1} 个 / 仅系统有 {2} 个 / 仅手搓有 {3} 个 ｜ 总金额差：{4:+0.##;-0.##;0} 万元",
                        report.ExactMatchCount, report.DiffFileCount, report.OnlyInSystemCount, report.OnlyInManualCount, totalDiff));

            sb.AppendLine("<div class=\"kpis\">");
            sb.AppendFormat("<div class=\"kpi\"><div class=\"lb\">配对表数</div><div class=\"vl\">{0} 个</div></div>", report.TotalPaired);
            sb.AppendFormat("<div class=\"kpi\"><div class=\"lb\">一致 / 有差异</div><div class=\"vl\">{0} / {1}</div></div>", report.ExactMatchCount, report.DiffFileCount);
            sb.AppendFormat("<div class=\"kpi\"><div class=\"lb\">总笔数（系统 vs 手搓）</div><div class=\"vl\">{0} vs {1}</div></div>", report.TotalSystemRows, report.TotalManualRows);
            sb.AppendFormat("<div class=\"kpi\"><div class=\"lb\">总金额差（万元）</div><div class=\"vl\">{0:+0.##;-0.##;0}</div></div>", totalDiff);
            sb.AppendLine("</div>");

            // Overview table
            sb.AppendLine("<div class=\"card\"><h2>一、各表核对总览</h2><table><thead><tr>");
            sb.AppendLine("<th>状态</th><th>汇总表名</th><th class=\"num\">系统笔数</th><th class=\"num\">手搓笔数</th><th class=\"num\">系统金额(万)</th><th class=\"num\">手搓金额(万)</th><th class=\"num\">金额差(万)</th><th>差异说明</th>");
            sb.AppendLine("</tr></thead><tbody>");
            foreach (FileMatchResult fr in report.FileResults)
            {
                string rowCls = fr.Status == FileMatchStatus.ExactMatch ? "ok"
                    : (fr.Status == FileMatchStatus.OnlyInSystem || fr.Status == FileMatchStatus.OnlyInManual ? "warn" : "err");
                string stLabel = fr.Status == FileMatchStatus.ExactMatch ? "✅ 一致"
                    : (fr.Status == FileMatchStatus.OnlyInSystem ? "⚠️ 仅系统有"
                    : (fr.Status == FileMatchStatus.OnlyInManual ? "⚠️ 仅手搓有"
                    : (fr.Status == FileMatchStatus.ReadError ? "❌ 读取失败" : "❌ 有差异")));
                sb.AppendFormat("<tr class=\"{0}\"><td>{1}</td><td>{2}</td><td class=\"num\">{3}</td><td class=\"num\">{4}</td><td class=\"num\">{5}</td><td class=\"num\">{6}</td><td class=\"num\">{7}</td><td>{8}</td></tr>",
                    rowCls, stLabel, HtmlEsc(fr.DisplayName),
                    fr.SystemTable != null ? fr.SystemRowCount.ToString() : "-",
                    fr.ManualTable != null ? fr.ManualRowCount.ToString() : "-",
                    fr.SystemTable != null ? fr.SystemTotalAmount.ToString("N2") : "-",
                    fr.ManualTable != null ? fr.ManualTotalAmount.ToString("N2") : "-",
                    (fr.SystemTable != null && fr.ManualTable != null) ? fr.AmountDiff.ToString("+0.##;-0.##;0") : "-",
                    HtmlEsc(fr.SummaryText));
            }
            sb.AppendLine("</tbody></table></div>");

            // Detailed diffs table
            int totalDiffRows = report.FileResults.Sum(f => f.Diffs.Count);
            if (totalDiffRows > 0)
            {
                sb.AppendLine("<div class=\"card\"><h2>二、差异明细清单（含原始产品 / 方向 / 债券代码 / 金额 / 收益率）</h2><table><thead><tr>");
                sb.AppendLine("<th>差异类型</th><th>所在表</th><th>产品 / 账户</th><th>交易方向</th><th>债券代码</th><th class=\"num\">金额(万)</th><th class=\"num\">收益率</th><th>详细对比说明</th>");
                sb.AppendLine("</tr></thead><tbody>");
                foreach (FileMatchResult fr in report.FileResults)
                {
                    foreach (RowDiffItem d in fr.Diffs)
                    {
                        SummaryRowItem refRow = d.ManualRow ?? d.SystemRow;
                        string tagCls = d.Kind.Contains("债券代码") ? "tag-code"
                            : (d.Kind.Contains("合并") ? "tag-merge"
                            : (d.Kind.StartsWith("系统多出") ? "tag-sys"
                            : (d.Kind.StartsWith("手搓多出") ? "tag-man" : "tag-val")));
                        string codeCell = "";
                        if (d.ManualRow != null && d.SystemRow != null && !string.Equals(d.ManualRow.BondCodeUpper, d.SystemRow.BondCodeUpper, StringComparison.OrdinalIgnoreCase))
                        {
                            codeCell = string.Format("手搓:{0}<br/>系统:{1}", HtmlEsc(d.ManualRow.BondCode), HtmlEsc(d.SystemRow.BondCode));
                        }
                        else if (refRow != null)
                        {
                            codeCell = HtmlEsc(refRow.BondCode);
                        }
                        sb.AppendFormat("<tr><td><span class=\"tag {0}\">{1}</span></td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td><td class=\"num\">{6}</td><td class=\"num\">{7}</td><td>{8}</td></tr>",
                            tagCls, HtmlEsc(d.Kind), HtmlEsc(fr.DisplayName),
                            refRow != null ? HtmlEsc(refRow.Account) : "-",
                            refRow != null ? HtmlEsc(refRow.Remark) : "-",
                            codeCell,
                            refRow != null ? refRow.Amount.ToString("N2") : "-",
                            refRow != null && !string.IsNullOrEmpty(refRow.YieldText) ? HtmlEsc(refRow.YieldText) : "-",
                            HtmlEsc(d.Detail));
                    }
                }
                sb.AppendLine("</tbody></table></div>");
            }

            sb.AppendLine("</div></body></html>");
            return sb.ToString();
        }
    }
}
