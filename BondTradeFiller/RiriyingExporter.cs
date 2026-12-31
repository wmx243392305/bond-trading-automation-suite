using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;

namespace BondTradeFiller
{
    public class RiriyingTradeRow
    {
        public int RowNum { get; set; }
        public DateTime? TradeDate { get; set; }
        public string Product { get; set; }
        public string Direction { get; set; }
        public string ElementText { get; set; }
        public int SettleSpeed { get; set; } // 0 = T+0, 1 = T+1
        public string BondCode { get; set; }
        public string ShortName { get; set; }
        public DateTime? MaturityDate { get; set; }
        public string MaturityText { get; set; }
        public string RemainDays { get; set; }
        public decimal Amount { get; set; }
        public object YieldRaw { get; set; } // double/long/string
        public string YieldKey { get; set; }
        public string Remark { get; set; }
        public string BondType { get; set; }
        public string Rating { get; set; }
        public string Section { get; set; } // NORMAL / AA+ / ABS / ABN
        public bool IsCd { get; set; }

        public RiriyingTradeRow Clone()
        {
            return (RiriyingTradeRow)MemberwiseClone();
        }
    }

    public class RiriyingFilteredOutRow
    {
        public RiriyingTradeRow Row { get; set; }
        public string Reason { get; set; }
    }

    public class RiriyingFileSummary
    {
        public string TargetSheet { get; set; }
        public string FileName { get; set; }
        public string FilePath { get; set; }
        public bool HasYield { get; set; }
        public int RawCount { get; set; }
        public int MergedCount { get; set; }
        public decimal TotalAmount { get; set; }
        public Dictionary<string, int> SectionCounts { get; set; }

        public RiriyingFileSummary()
        {
            SectionCounts = new Dictionary<string, int>();
        }
    }

    public class RiriyingExportReport
    {
        public string SourceFile { get; set; }
        public string OutputDir { get; set; }
        public string DatePrefix { get; set; }
        public DateTime TDate { get; set; }
        public DateTime T1Date { get; set; }
        public bool FilterEnabled { get; set; }
        public int TotalReadRows { get; set; }
        public decimal TotalReadAmount { get; set; }
        public int TotalRawRows { get; set; }
        public decimal TotalRawAmount { get; set; }
        public List<RiriyingFilteredOutRow> FilteredOutRows { get; set; }
        public decimal FilteredOutAmount { get; set; }
        public int TotalOutputRows { get; set; }
        public decimal TotalOutputAmount { get; set; }
        public List<RiriyingTradeRow> UnmatchedRows { get; set; }
        public decimal UnmatchedAmount { get; set; }
        public List<string> Warnings { get; set; }
        public List<RiriyingFileSummary> GeneratedFiles { get; set; }

        public RiriyingExportReport()
        {
            FilteredOutRows = new List<RiriyingFilteredOutRow>();
            UnmatchedRows = new List<RiriyingTradeRow>();
            Warnings = new List<string>();
            GeneratedFiles = new List<RiriyingFileSummary>();
        }

        public bool AmountBalanced
        {
            get { return TotalRawAmount == (TotalOutputAmount + UnmatchedAmount); }
        }
    }

    public class RiriyingExporter
    {
        private static readonly HashSet<string> ExcelErrorTokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "#N/A", "#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NULL!", "Err:502", "Err:509"
        };

        private static readonly string[] PendingErrorMarkers = new[]
        {
            "#NAME?", "#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NULL!",
            "#GETTING_DATA", "ERR:", "正在提取", "提取中", "LOADING", "N/A"
        };

        private static readonly Dictionary<string, string> DirectionToRemark = new Dictionary<string, string>
        {
            { "卖出", "二级卖出" },
            { "买入", "二级买入" },
            { "分销示例", "一级买入" },
            { "分销", "一级买入" },
            { "缴款", "一级买入" }
        };

        private static readonly Dictionary<string, string> ExchangeToSuffix = new Dictionary<string, string>
        {
            { "银行间债券市场", ".IB" },
            { "上交所", ".SH" },
            { "深交所", ".SZ" }
        };

        private static readonly string[] SectionOrder = new[] { "NORMAL", "AA+", "ABS", "ABN" };

        private const int ComErrorIntMin = -2146827000;
        private const int ComErrorIntMax = -2146826000;

        public static DateTime NextWorkday(DateTime? baseDate = null)
        {
            DateTime d = (baseDate ?? DateTime.Today).Date;
            if (d.DayOfWeek == DayOfWeek.Friday) return d.AddDays(3);
            if (d.DayOfWeek == DayOfWeek.Saturday) return d.AddDays(2);
            return d.AddDays(1);
        }

        public static string FormatDatePrefix(DateTime d)
        {
            return string.Format("{0}.{1}", d.Month, d.Day);
        }

        public static string FormatParentFolderName(DateTime d)
        {
            return string.Format("{0}.{1}.{2}日日盈示例委外汇总表", d.Year, d.Month, d.Day);
        }

        public static string CleanText(object val)
        {
            if (val == null) return "";
            return Convert.ToString(val, CultureInfo.InvariantCulture)
                .Replace('\u3000', ' ')
                .Replace('\u00A0', ' ')
                .Trim();
        }

        private static bool IsEmptyOrZero(object val)
        {
            if (val == null) return true;
            if (val is double && Math.Abs((double)val) < 1e-12) return true;
            if (val is int && (int)val == 0) return true;
            if (val is decimal && (decimal)val == 0m) return true;
            string s = CleanText(val);
            return s.Length == 0 || s == "0";
        }

        private static bool IsExcelError(object val)
        {
            if (val == null) return false;
            if (val is int)
            {
                int iv = (int)val;
                if (iv >= ComErrorIntMin && iv <= ComErrorIntMax) return true;
            }
            string s = CleanText(val);
            return ExcelErrorTokens.Contains(s) || s.StartsWith("Err:", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsCellPendingOrError(object val)
        {
            if (val == null) return true;
            if (val is int)
            {
                int iv = (int)val;
                if (iv >= ComErrorIntMin && iv <= ComErrorIntMax) return true;
                if (iv == 0) return true;
            }
            if (val is double && Math.Abs((double)val) < 1e-12) return true;
            string s = CleanText(val);
            if (s.Length == 0 || s == "0") return true;
            string up = s.ToUpperInvariant();
            foreach (string m in PendingErrorMarkers)
            {
                if (up.Contains(m)) return true;
            }
            return false;
        }

        private static decimal? ToDecimal(object val)
        {
            if (val == null || val is bool) return null;
            if (val is decimal) return (decimal)val;
            if (val is int) return (decimal)(int)val;
            if (val is long) return (decimal)(long)val;
            if (val is double)
            {
                try { return Convert.ToDecimal((double)val); } catch { return null; }
            }
            string s = CleanText(val).Replace(",", "");
            if (string.IsNullOrEmpty(s)) return null;
            decimal d;
            if (decimal.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out d)) return d;
            return null;
        }

        public static DateTime? ParseUserDate(object val, DateTime? refDate = null)
        {
            if (val == null || IsExcelError(val)) return null;
            if (val is DateTime) return ((DateTime)val).Date;
            if (val is double || val is int || val is decimal)
            {
                double num = Convert.ToDouble(val, CultureInfo.InvariantCulture);
                if (num >= 20000 && num <= 100000)
                {
                    return new DateTime(1899, 12, 30).AddDays((int)Math.Round(num));
                }
                return null;
            }

            string s = CleanText(val);
            if (string.IsNullOrEmpty(s) || s == "0") return null;

            // Numeric string (Excel serial stored as string in XML)
            double ser;
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out ser) && ser >= 20000 && ser <= 100000)
            {
                return new DateTime(1899, 12, 30).AddDays((int)Math.Round(ser));
            }

            Match mFull = Regex.Match(s, @"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})");
            if (mFull.Success)
            {
                try
                {
                    return new DateTime(int.Parse(mFull.Groups[1].Value), int.Parse(mFull.Groups[2].Value), int.Parse(mFull.Groups[3].Value));
                }
                catch { return null; }
            }

            Match mMd = Regex.Match(s, @"(\d{1,2})\s*(?:月|[./-])\s*(\d{1,2})\s*[日号]?");
            if (mMd.Success)
            {
                int month = int.Parse(mMd.Groups[1].Value);
                int day = int.Parse(mMd.Groups[2].Value);
                DateTime r = (refDate ?? DateTime.Today).Date;
                DateTime? best = null;
                int bestDiff = int.MaxValue;
                for (int yr = r.Year - 1; yr <= r.Year + 1; yr++)
                {
                    try
                    {
                        DateTime cand = new DateTime(yr, month, day);
                        int diff = Math.Abs((cand - r).Days);
                        if (diff < bestDiff)
                        {
                            bestDiff = diff;
                            best = cand;
                        }
                    }
                    catch { }
                }
                return best;
            }
            return null;
        }

        private static void NormalizeYield(object val, out object displayVal, out string key)
        {
            if (val == null)
            {
                displayVal = "";
                key = "";
                return;
            }

            decimal? dec = ToDecimal(val);
            if (dec.HasValue)
            {
                decimal d = dec.Value;
                displayVal = (d == Math.Truncate(d)) ? (object)(long)d : (object)(double)d;
                key = d.ToString("0.0000", CultureInfo.InvariantCulture);
                return;
            }

            string s = CleanText(val);
            displayVal = s;
            key = s;
        }

        private static int ParseSettleSpeed(object speedVal, string elementText)
        {
            if (speedVal != null && !IsExcelError(speedVal))
            {
                decimal? num = ToDecimal(speedVal);
                if (num.HasValue)
                {
                    int iv = (int)Math.Round(num.Value);
                    if (iv == 0 || iv == 1) return iv;
                }
                string s = CleanText(speedVal).ToUpperInvariant();
                if (s.Length > 0)
                {
                    if (s == "0" || s == "+0" || s == "T+0" || s == "T0") return 0;
                    if (s == "1" || s == "+1" || s == "T+1" || s == "T1") return 1;
                    Match ms = Regex.Match(s, @"(?:T\s*)?\+\s*([01])");
                    if (ms.Success) return int.Parse(ms.Groups[1].Value);
                }
            }

            string elem = CleanText(elementText);
            if (elem.Length > 0)
            {
                Match m1 = Regex.Match(elem, @"(?:T|\d{1,2}[./月-]\d{1,2})\s*\+\s*([01])(?![YDM\d])", RegexOptions.IgnoreCase);
                if (m1.Success) return int.Parse(m1.Groups[1].Value);
                Match m2 = Regex.Match(elem, @"(?<!\S)\+([01])(?!\S)");
                if (m2.Success) return int.Parse(m2.Groups[1].Value);
            }

            return 0; // Default T+0
        }

        private static bool IsCdBond(string bondType, string shortName, string elementText)
        {
            if ((bondType ?? "").Contains("同业存单") || (bondType ?? "").Contains("存单")) return true;
            string sn = (shortName ?? "").ToUpperInvariant();
            if (sn.Contains("CD") || sn.Contains("存单")) return true;
            string el = (elementText ?? "").ToUpperInvariant();
            if (Regex.IsMatch(el, @"CD\d+") || el.Contains("同业存单") || el.Contains("存单")) return true;
            return false;
        }

        private static string NormalizeBondCode(object rawCode, object fullCode, object exchange)
        {
            if (fullCode != null && !IsEmptyOrZero(fullCode) && !IsExcelError(fullCode))
                return CleanText(fullCode);
            if (rawCode == null || IsEmptyOrZero(rawCode))
                return "";
            string code = CleanText(rawCode);
            string up = code.ToUpperInvariant();
            if (up.EndsWith(".IB") || up.EndsWith(".SH") || up.EndsWith(".SZ"))
                return code;
            string ex = CleanText(exchange);
            string suffix;
            if (ExchangeToSuffix.TryGetValue(ex, out suffix))
                return code + suffix;
            return code;
        }

        private static string ClassifySection(string bondType, string rating, out string warn)
        {
            warn = null;
            string bt = CleanText(bondType);
            string rt = CleanText(rating).ToUpperInvariant();
            bool isAbs = bt.Contains("资产支持证券");
            bool isAbn = bt.Contains("资产支持票据");
            bool isAaPlus = rt.Contains("AA+");

            if (isAbs)
            {
                if (isAaPlus) warn = "同时命中 ABS 与 AA+，已归入 ABS 分区（避免重复统计）";
                return "ABS";
            }
            if (isAbn)
            {
                if (isAaPlus) warn = "同时命中 ABN 与 AA+，已归入 ABN 分区（避免重复统计）";
                return "ABN";
            }
            if (isAaPlus) return "AA+";
            return "NORMAL";
        }

        // ==================== Fast OOXML Reader (No Excel Process Needed) ====================

        internal class SheetGrid
        {
            public Dictionary<int, Dictionary<int, object>> Cells = new Dictionary<int, Dictionary<int, object>>();
            public int MaxRow = 0;
            public int MaxCol = 0;

            public object Get(int row, int col)
            {
                Dictionary<int, object> rMap;
                if (Cells.TryGetValue(row, out rMap))
                {
                    object v;
                    if (rMap.TryGetValue(col, out v)) return v;
                }
                return null;
            }
        }

        internal static SheetGrid LoadFirstSheetGrid(string excelPath, out string sheetName)
        {
            sheetName = "";
            Dictionary<string, SheetGrid> all = LoadSheetsFromXlsx(excelPath, null);
            foreach (KeyValuePair<string, SheetGrid> kv in all)
            {
                sheetName = kv.Key;
                return kv.Value;
            }
            return new SheetGrid();
        }

        private static Dictionary<string, SheetGrid> LoadSheetsFromXlsx(string excelPath, HashSet<string> targetSheetNames)
        {
            Dictionary<string, SheetGrid> result = new Dictionary<string, SheetGrid>(StringComparer.Ordinal);
            string tmpCopy = null;
            try
            {
                // Copy with FileShare.ReadWrite so even an open Excel file can be inspected safely
                tmpCopy = Path.Combine(Path.GetTempPath(), "rr_read_" + Guid.NewGuid().ToString("N") + ".xlsx");
                using (FileStream inFs = new FileStream(excelPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (FileStream outFs = new FileStream(tmpCopy, FileMode.Create, FileAccess.Write))
                {
                    inFs.CopyTo(outFs);
                }

                using (ZipArchive zip = ZipFile.OpenRead(tmpCopy))
                {
                    // 1. Read shared strings
                    List<string> sharedStrings = new List<string>();
                    ZipArchiveEntry ssEntry = zip.GetEntry("xl/sharedStrings.xml");
                    if (ssEntry != null)
                    {
                        XmlDocument ssDoc = new XmlDocument();
                        using (Stream st = ssEntry.Open()) ssDoc.Load(st);
                        XmlNamespaceManager ns = new XmlNamespaceManager(ssDoc.NameTable);
                        ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                        foreach (XmlNode si in ssDoc.SelectNodes("//x:si", ns))
                        {
                            sharedStrings.Add(si.InnerText);
                        }
                    }

                    // 2. Map sheet name -> r:id -> target path
                    Dictionary<string, string> relIdToTarget = new Dictionary<string, string>();
                    ZipArchiveEntry relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                    if (relsEntry != null)
                    {
                        XmlDocument relDoc = new XmlDocument();
                        using (Stream st = relsEntry.Open()) relDoc.Load(st);
                        foreach (XmlNode rel in relDoc.DocumentElement.ChildNodes)
                        {
                            if (rel.Attributes == null) continue;
                            XmlAttribute idA = rel.Attributes["Id"];
                            XmlAttribute tgtA = rel.Attributes["Target"];
                            if (idA != null && tgtA != null)
                            {
                                string target = tgtA.Value.Replace('\\', '/').TrimStart('/');
                                if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                                    target = "xl/" + target;
                                relIdToTarget[idA.Value] = target;
                            }
                        }
                    }

                    ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
                    if (wbEntry == null) throw new InvalidOperationException("无效的 Excel 文件（缺少 xl/workbook.xml）。");
                    XmlDocument wbDoc = new XmlDocument();
                    using (Stream st = wbEntry.Open()) wbDoc.Load(st);
                    XmlNamespaceManager wbNs = new XmlNamespaceManager(wbDoc.NameTable);
                    wbNs.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                    wbNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

                    foreach (XmlNode sh in wbDoc.SelectNodes("//x:sheets/x:sheet", wbNs))
                    {
                        string name = sh.Attributes["name"].Value;
                        if (targetSheetNames != null && !targetSheetNames.Contains(name)) continue;
                        string rid = sh.Attributes["r:id"].Value;
                        string entryPath;
                        if (!relIdToTarget.TryGetValue(rid, out entryPath)) continue;

                        ZipArchiveEntry shEntry = zip.GetEntry(entryPath);
                        if (shEntry == null) continue;

                        SheetGrid grid = ParseWorksheetXml(shEntry, sharedStrings);
                        result[name] = grid;
                    }
                }
            }
            finally
            {
                if (!string.IsNullOrEmpty(tmpCopy))
                {
                    try { File.Delete(tmpCopy); } catch { }
                }
            }

            return result;
        }

        private static SheetGrid ParseWorksheetXml(ZipArchiveEntry entry, List<string> sharedStrings)
        {
            SheetGrid grid = new SheetGrid();
            using (Stream st = entry.Open())
            using (XmlReader xr = XmlReader.Create(st))
            {
                int curRow = 0;
                int curCol = 0;
                string cellType = "";
                bool inValue = false;
                bool inInlineStr = false;
                bool inInlineT = false;
                StringBuilder inlineBuf = new StringBuilder();

                while (xr.Read())
                {
                    if (xr.NodeType == XmlNodeType.Element)
                    {
                        if (xr.LocalName == "row")
                        {
                            string rAttr = xr.GetAttribute("r");
                            int rn;
                            curRow = int.TryParse(rAttr, out rn) ? rn : (curRow + 1);
                            curCol = 0;
                        }
                        else if (xr.LocalName == "c")
                        {
                            string rAttr = xr.GetAttribute("r");
                            cellType = xr.GetAttribute("t") ?? "";
                            if (!string.IsNullOrEmpty(rAttr))
                            {
                                curCol = ColumnIndexFromRef(rAttr);
                            }
                            else
                            {
                                curCol++;
                            }
                            inValue = false;
                            inInlineStr = false;
                            inInlineT = false;
                            inlineBuf.Length = 0;
                        }
                        else if (xr.LocalName == "v")
                        {
                            inValue = !xr.IsEmptyElement;
                        }
                        else if (xr.LocalName == "is")
                        {
                            inInlineStr = !xr.IsEmptyElement;
                            inInlineT = false;
                            inlineBuf.Length = 0;
                        }
                        else if (xr.LocalName == "t" && inInlineStr)
                        {
                            inInlineT = !xr.IsEmptyElement;
                        }
                    }
                    else if ((xr.NodeType == XmlNodeType.Text || xr.NodeType == XmlNodeType.Whitespace || xr.NodeType == XmlNodeType.SignificantWhitespace) && inInlineT)
                    {
                        inlineBuf.Append(xr.Value);
                    }
                    else if (xr.NodeType == XmlNodeType.Text && inValue)
                    {
                        string raw = xr.Value;
                        object parsedVal = raw;
                        if (cellType == "s")
                        {
                            int idx;
                            if (int.TryParse(raw, out idx) && idx >= 0 && idx < sharedStrings.Count)
                                parsedVal = sharedStrings[idx];
                        }
                        else if (cellType == "b")
                        {
                            parsedVal = (raw == "1");
                        }
                        else if (cellType == "str" || cellType == "e")
                        {
                            parsedVal = raw;
                        }
                        else
                        {
                            double dv;
                            if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out dv))
                                parsedVal = dv;
                        }
                        SetGridCell(grid, curRow, curCol, parsedVal);
                    }
                    else if (xr.NodeType == XmlNodeType.EndElement)
                    {
                        if (xr.LocalName == "v") inValue = false;
                        else if (xr.LocalName == "t") inInlineT = false;
                        else if (xr.LocalName == "is")
                        {
                            inInlineStr = false;
                            inInlineT = false;
                            SetGridCell(grid, curRow, curCol, inlineBuf.ToString());
                        }
                    }
                }
            }
            return grid;
        }

        private static void SetGridCell(SheetGrid grid, int row, int col, object val)
        {
            if (row <= 0 || col <= 0) return;
            Dictionary<int, object> rMap;
            if (!grid.Cells.TryGetValue(row, out rMap))
            {
                rMap = new Dictionary<int, object>();
                grid.Cells[row] = rMap;
            }
            rMap[col] = val;
            if (row > grid.MaxRow) grid.MaxRow = row;
            if (col > grid.MaxCol) grid.MaxCol = col;
        }

        private static int ColumnIndexFromRef(string cellRef)
        {
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 'A' + 1);
                else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 'a' + 1);
                else break;
            }
            return col;
        }

        private static string ColumnLetter(int colIndex)
        {
            string res = "";
            int n = colIndex;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                res = (char)('A' + rem) + res;
                n = (n - 1) / 26;
            }
            return res;
        }

        // ==================== iFinD Cache Pre-Check & Auto-Refresh ====================

        public bool CheckCachedDataReady(string excelPath, string sheetName, out int readyCount, out int totalCount)
        {
            readyCount = 0;
            totalCount = 0;

            HashSet<string> needed = new HashSet<string> { sheetName, "Sheet1" };
            Dictionary<string, SheetGrid> grids = LoadSheetsFromXlsx(excelPath, needed);
            SheetGrid ws;
            if (!grids.TryGetValue(sheetName, out ws)) return true;

            SheetGrid ws1;
            if (grids.TryGetValue("Sheet1", out ws1))
            {
                int maxCheck = Math.Min(Math.Max(ws1.MaxRow, ws.MaxRow), 300);
                for (int r = 2; r <= maxCheck; r++)
                {
                    object p1 = ws1.Get(r, 3);
                    object p2 = ws.Get(r, 2);
                    string s1 = IsEmptyOrZero(p1) ? "" : CleanText(p1);
                    string s2 = IsEmptyOrZero(p2) ? "" : CleanText(p2);
                    if (s1 == "公式行" || s1 == "不填不填" || s1 == "产品") s1 = "";
                    if (s2 == "公式行" || s2 == "不填不填" || s2 == "产品") s2 = "";
                    if (s1 != s2)
                    {
                        totalCount = 1;
                        return false;
                    }
                    object yVal = ws.Get(r, 25);
                    if (yVal != null && CleanText(yVal).Contains("#REF!"))
                    {
                        totalCount = 1;
                        return false;
                    }
                }
            }

            for (int r = 2; r <= ws.MaxRow; r++)
            {
                object prod = ws.Get(r, 2);
                if (IsEmptyOrZero(prod)) continue;
                string pStr = CleanText(prod);
                if (pStr == "公式行" || pStr == "不填不填" || pStr == "产品") continue;

                object dir = ws.Get(r, 3);
                object code = ws.Get(r, 5);
                object amt = ws.Get(r, 6);
                if (IsEmptyOrZero(dir) && IsEmptyOrZero(code) && IsEmptyOrZero(amt)) continue;

                totalCount++;
                if (!IsCellPendingOrError(ws.Get(r, 17))
                    && !IsCellPendingOrError(ws.Get(r, 18))
                    && !IsCellPendingOrError(ws.Get(r, 19)))
                {
                    readyCount++;
                }
            }

            return (totalCount == 0) || (readyCount == totalCount);
        }

        public string RefreshExcelWithIfind(
            string excelPath,
            string sheetName,
            int timeoutSec,
            Action<string> progressCb,
            Func<bool> isCancelled,
            out bool allReady,
            out string summaryMsg)
        {
            allReady = false;
            summaryMsg = "";

            Action<string> emit = m => { if (progressCb != null) progressCb(m); };

            if (isCancelled != null && isCancelled())
            {
                summaryMsg = "已取消";
                return excelPath;
            }

            int readyCnt, totalCnt;
            if (CheckCachedDataReady(excelPath, sheetName, out readyCnt, out totalCnt))
            {
                emit(string.Format("预检通过：【{0}】全部 {1} 条有效交易已有完整 iFinD 计算结果，无需等待刷新。", sheetName, totalCnt));
                allReady = true;
                summaryMsg = string.Format("缓存已就绪（{0}/{1}）", readyCnt, totalCnt);
                return excelPath;
            }

            emit(string.Format("检测到【{0}】有 {1}/{2} 条尚未完成 iFinD 计算，正在自动启动后台 Excel 加载 iFinD 插件并刷新...",
                sheetName, Math.Max(0, totalCnt - readyCnt), totalCnt));

            string tmpDir = Path.Combine(Path.GetTempPath(), "ririying_ifind_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tmpDir);
            string tmpFile = Path.Combine(tmpDir, Path.GetFileName(excelPath));
            using (FileStream inFs = new FileStream(excelPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (FileStream outFs = new FileStream(tmpFile, FileMode.Create, FileAccess.Write))
            {
                inFs.CopyTo(outFs);
            }

            dynamic excel = null;
            dynamic wb = null;

            try
            {
                Type xlType = Type.GetTypeFromProgID("Excel.Application");
                if (xlType == null)
                {
                    summaryMsg = "未检测到本机 Microsoft Excel，无法自动刷新 iFinD。";
                    return excelPath;
                }

                excel = Activator.CreateInstance(xlType);
                excel.Visible = false;
                excel.DisplayAlerts = false;
                excel.AskToUpdateLinks = false;
                excel.ScreenUpdating = false;

                LoadIfindPlugins(excel, emit);

                wb = excel.Workbooks.Open(tmpFile, 0, false);
                excel.Calculation = -4105; // xlCalculationAutomatic

                dynamic ws = FindSheetByName(wb, sheetName);
                if (ws == null)
                {
                    summaryMsg = string.Format("工作簿中不存在【{0}】Sheet。", sheetName);
                    return excelPath;
                }

                // Calibrate 原数据 INDEX formulas against Sheet1 to eliminate #REF! or row shifts
                dynamic ws1 = FindSheetByName(wb, "Sheet1");
                if (ws1 != null)
                {
                    int s1Rows = 120;
                    try { s1Rows = Math.Max((int)ws1.UsedRange.Rows.Count + 5, 120); } catch { }
                    s1Rows = Math.Min(s1Rows, 500);
                    emit(string.Format("正在校准【原数据】与【Sheet1】逐行引用（第 2~{0} 行），防止插删行错位...", s1Rows));

                    ws.Cells[1, 1].Value2 = "日期";
                    ws.Cells[1, 4].Value2 = "要素";
                    ws.Cells[1, 25].Value2 = "清算速度";

                    if (s1Rows > 120)
                    {
                        ws.Range["H120:W120"].Copy(ws.Range["H121:W" + s1Rows]);
                    }
                    ws.Range["A2:A" + s1Rows].Formula = "=IF(INDEX(Sheet1!$A:$A,ROW())=\"\",\"\",INDEX(Sheet1!$A:$A,ROW()))";
                    ws.Range["B2:B" + s1Rows].Formula = "=IF(INDEX(Sheet1!$C:$C,ROW())=\"\",\"\",INDEX(Sheet1!$C:$C,ROW()))";
                    ws.Range["C2:C" + s1Rows].Formula = "=IF(INDEX(Sheet1!$D:$D,ROW())=\"\",\"\",INDEX(Sheet1!$D:$D,ROW()))";
                    ws.Range["D2:D" + s1Rows].Formula = "=IF(INDEX(Sheet1!$E:$E,ROW())=\"\",\"\",INDEX(Sheet1!$E:$E,ROW()))";
                    ws.Range["E2:E" + s1Rows].Formula = "=IF(INDEX(Sheet1!$J:$J,ROW())=\"\",\"\",INDEX(Sheet1!$J:$J,ROW()))";
                    ws.Range["F2:F" + s1Rows].Formula = "=IF(INDEX(Sheet1!$K:$K,ROW())=\"\",\"\",INDEX(Sheet1!$K:$K,ROW()))";
                    ws.Range["G2:G" + s1Rows].Formula = "=IF(INDEX(Sheet1!$L:$L,ROW())=\"\",\"\",INDEX(Sheet1!$L:$L,ROW()))";
                    ws.Range["Y2:Y" + s1Rows].Formula = "=IF(INDEX(Sheet1!$N:$N,ROW())=\"\",\"\",INDEX(Sheet1!$N:$N,ROW()))";
                    ws.Range["X2"].Formula = "=R2-TODAY()";
                    try { ws.Range["A2:A" + s1Rows].NumberFormat = "m\"月\"d\"日\";@"; } catch { }
                    try { excel.Calculate(); } catch { }
                }

                // Collect valid rows
                List<int> validRows = new List<int>();
                int usedRows = 120;
                try { usedRows = Math.Min(Math.Max((int)ws.UsedRange.Rows.Count + 5, 120), 500); } catch { }
                for (int r = 2; r <= usedRows; r++)
                {
                    object prod = ws.Cells[r, 2].Value2;
                    if (IsEmptyOrZero(prod)) continue;
                    string pStr = CleanText(prod);
                    if (pStr == "公式行" || pStr == "不填不填" || pStr == "产品") continue;
                    object dir = ws.Cells[r, 3].Value2;
                    object code = ws.Cells[r, 5].Value2;
                    object amt = ws.Cells[r, 6].Value2;
                    if (IsEmptyOrZero(dir) && IsEmptyOrZero(code) && IsEmptyOrZero(amt)) continue;
                    validRows.Add(r);
                }

                if (validRows.Count == 0)
                {
                    allReady = true;
                    summaryMsg = "无有效交易行";
                    return excelPath;
                }

                emit(string.Format("已打开工作簿，共识别 {0} 条有效交易，正在触发 iFinD 全面重算...", validRows.Count));
                try { wb.RefreshAll(); } catch { }
                try { excel.CalculateFullRebuild(); }
                catch { try { excel.Calculate(); } catch { } }

                DateTime startTs = DateTime.UtcNow;
                DateTime lastRecalcTs = startTs;
                int lastReady = -1;

                while ((DateTime.UtcNow - startTs).TotalSeconds < timeoutSec)
                {
                    if (isCancelled != null && isCancelled())
                    {
                        emit("收到取消指令，正在安全关闭后台 Excel...");
                        summaryMsg = "已取消";
                        return excelPath;
                    }

                    int done = 0;
                    foreach (int r in validRows)
                    {
                        if (isCancelled != null && isCancelled())
                        {
                            emit("收到取消指令，正在安全关闭后台 Excel...");
                            summaryMsg = "已取消";
                            return excelPath;
                        }
                        if (!IsCellPendingOrError(ws.Cells[r, 17].Value2)
                            && !IsCellPendingOrError(ws.Cells[r, 18].Value2)
                            && !IsCellPendingOrError(ws.Cells[r, 19].Value2))
                        {
                            done++;
                        }
                    }

                    int elapsed = (int)(DateTime.UtcNow - startTs).TotalSeconds;
                    if (done != lastReady)
                    {
                        emit(string.Format("[iFinD 计算进度] {0} / {1} 条已完成（已耗时 {2} 秒）...", done, validRows.Count, elapsed));
                        lastReady = done;
                    }

                    if (done == validRows.Count)
                    {
                        allReady = true;
                        for (int k = 0; k < 4; k++)
                        {
                            if (isCancelled != null && isCancelled()) { summaryMsg = "已取消"; return excelPath; }
                            Thread.Sleep(250);
                        }
                        try { excel.Calculate(); } catch { }
                        break;
                    }

                    if ((DateTime.UtcNow - lastRecalcTs).TotalSeconds >= 4.0)
                    {
                        try { excel.Calculate(); } catch { }
                        lastRecalcTs = DateTime.UtcNow;
                    }

                    for (int k = 0; k < 4; k++)
                    {
                        if (isCancelled != null && isCancelled()) { summaryMsg = "已取消"; return excelPath; }
                        Thread.Sleep(250);
                    }
                }

                if (isCancelled != null && isCancelled())
                {
                    summaryMsg = "已取消";
                    return excelPath;
                }

                wb.Save();
                wb.Close(false);
                wb = null;

                string targetToRead = tmpFile;
                try
                {
                    File.Copy(tmpFile, excelPath, true);
                    targetToRead = excelPath;
                }
                catch { }

                if (allReady)
                {
                    summaryMsg = string.Format("iFinD 刷新完毕！全部 {0} 条数据已计算完成。", validRows.Count);
                    emit(summaryMsg);
                }
                else
                {
                    summaryMsg = string.Format("等待 {0} 秒后，仍有 {1}/{2} 条未刷出 iFinD 数据。请确认本机同花顺 iFinD 客户端已登录在线！",
                        timeoutSec, validRows.Count - Math.Max(0, lastReady), validRows.Count);
                    emit(summaryMsg);
                }
                return targetToRead;
            }
            catch (Exception ex)
            {
                emit("自动调用 Excel 刷新 iFinD 失败：" + ex.Message);
                summaryMsg = "自动刷新异常：" + ex.Message;
                return excelPath;
            }
            finally
            {
                if (wb != null)
                {
                    try { wb.Close(false); } catch { }
                }
                if (excel != null)
                {
                    try { excel.Quit(); } catch { }
                    try { Marshal.FinalReleaseComObject(excel); } catch { }
                }
            }
        }

        private static dynamic FindSheetByName(dynamic wb, string name)
        {
            try
            {
                int cnt = (int)wb.Sheets.Count;
                for (int i = 1; i <= cnt; i++)
                {
                    dynamic s = wb.Sheets.Item(i);
                    if (string.Equals(Convert.ToString(s.Name), name, StringComparison.Ordinal))
                        return s;
                }
            }
            catch { }
            return null;
        }

        private static void LoadIfindPlugins(dynamic excel, Action<string> logFn)
        {
            try
            {
                int cnt = (int)excel.AddIns.Count;
                for (int i = 1; i <= cnt; i++)
                {
                    dynamic addin = excel.AddIns.Item(i);
                    string name = (Convert.ToString(addin.Name) ?? "").ToLowerInvariant();
                    if (name.Contains("ifind") || name.Contains("ths"))
                    {
                        if (!(bool)addin.Installed) addin.Installed = true;
                        logFn("已确认加载项：" + Convert.ToString(addin.Name));
                    }
                }
            }
            catch { }

            try
            {
                int cnt = (int)excel.COMAddIns.Count;
                for (int i = 1; i <= cnt; i++)
                {
                    dynamic cAddin = excel.COMAddIns.Item(i);
                    string desc = (Convert.ToString(cAddin.Description) ?? "").ToLowerInvariant();
                    string prog = (Convert.ToString(cAddin.ProgId) ?? "").ToLowerInvariant();
                    if (desc.Contains("ifind") || prog.Contains("ifind") || desc.Contains("ths") || prog.Contains("ths"))
                    {
                        if (!(bool)cAddin.Connect) cAddin.Connect = true;
                        logFn("已连接 COM 插件：" + (Convert.ToString(cAddin.Description) ?? Convert.ToString(cAddin.ProgId)));
                    }
                }
            }
            catch { }

            string[] candidateDirs = new[]
            {
                @"D:\iFinD", @"C:\iFinD", @"E:\iFinD",
                @"C:\Program Files\iFinD", @"C:\Program Files (x86)\iFinD",
                @"D:\Program Files\iFinD", @"D:\THS", @"C:\THS"
            };
            string[] xllNames = new[] { "iFinDAddin.xll", "iFinDAddin64.xll", "ThsAddin.xll" };
            string[] xlaNames = new[] { "ThsFunc.xla", "ThsFunc.xlam", "iFinD.xla" };

            foreach (string dir in candidateDirs)
            {
                if (!Directory.Exists(dir)) continue;
                foreach (string fn in xllNames)
                {
                    string p = Path.Combine(dir, fn);
                    if (File.Exists(p))
                    {
                        try
                        {
                            bool ok = (bool)excel.RegisterXLL(p);
                            logFn(string.Format("加载 XLL：{0}（{1}）", p, ok ? "成功" : "已跳过"));
                        }
                        catch { }
                    }
                }
                foreach (string fn in xlaNames)
                {
                    string p = Path.Combine(dir, fn);
                    if (File.Exists(p))
                    {
                        try
                        {
                            excel.Workbooks.Open(p, 0, true);
                            logFn("加载 XLA：" + p);
                        }
                        catch { }
                    }
                }
            }
        }

        // ==================== Core Read, Filter, Merge, Export Pipeline ====================

        public RiriyingExportReport RunExport(
            string sourceExcel,
            string outputDir,
            string datePrefix = "",
            List<DispatchRule> rules = null,
            bool sortDescByAccount = true,
            string sheetName = "原数据",
            bool enableT1Filter = true,
            DateTime? tDate = null,
            DateTime? t1Date = null)
        {
            if (!File.Exists(sourceExcel))
                throw new FileNotFoundException("找不到输入文件：" + sourceExcel);

            List<DispatchRule> activeRules = rules ?? RiriyingRules.LoadRules();
            DateTime effT = (tDate ?? DateTime.Today).Date;
            DateTime effT1 = (t1Date ?? NextWorkday(effT)).Date;
            string effPrefix = string.IsNullOrWhiteSpace(datePrefix) ? FormatDatePrefix(effT1) : datePrefix.Trim();

            string parentFolderName = SanitizeFileName(FormatParentFolderName(effT1));
            string normOut = outputDir.TrimEnd('\\', '/');
            string finalOutputDir = string.Equals(Path.GetFileName(normOut), parentFolderName, StringComparison.OrdinalIgnoreCase)
                ? normOut
                : Path.Combine(normOut, parentFolderName);
            Directory.CreateDirectory(finalOutputDir);

            RiriyingExportReport report = new RiriyingExportReport
            {
                SourceFile = sourceExcel,
                OutputDir = finalOutputDir,
                DatePrefix = effPrefix,
                TDate = effT,
                T1Date = effT1,
                FilterEnabled = enableT1Filter
            };

            List<string> readWarnings;
            bool hasDateInfo;
            List<RiriyingTradeRow> allRows = ReadRawData(sourceExcel, sheetName, effT, out readWarnings, out hasDateInfo);
            report.Warnings.AddRange(readWarnings);
            report.TotalReadRows = allRows.Count;
            report.TotalReadAmount = allRows.Sum(r => r.Amount);

            List<RiriyingTradeRow> rawRows;
            if (enableT1Filter)
            {
                if (!hasDateInfo && allRows.Count > 0)
                {
                    report.Warnings.Add("未在【原数据】中检测到日期列数据（可能是旧版已手动筛选过的文件），已自动切换为【全部导出模式】。");
                    report.FilterEnabled = false;
                    rawRows = allRows;
                }
                else
                {
                    List<RiriyingFilteredOutRow> filteredOut;
                    List<string> filterWarnings;
                    rawRows = FilterTPlus1Positions(allRows, effT, effT1, out filteredOut, out filterWarnings);
                    report.FilteredOutRows = filteredOut;
                    report.FilteredOutAmount = filteredOut.Sum(f => f.Row.Amount);
                    report.Warnings.AddRange(filterWarnings);
                }
            }
            else
            {
                rawRows = allRows;
            }

            report.TotalRawRows = rawRows.Count;
            report.TotalRawAmount = rawRows.Sum(r => r.Amount);

            // Preserve insertion order of matched buckets
            List<string> bucketOrder = new List<string>();
            Dictionary<string, bool> bucketHasYield = new Dictionary<string, bool>();
            Dictionary<string, List<RiriyingTradeRow>> buckets = new Dictionary<string, List<RiriyingTradeRow>>();

            foreach (RiriyingTradeRow row in rawRows)
            {
                string targetSheet;
                bool hasYield;
                if (!RiriyingRules.MatchProduct(row.Product, activeRules, out targetSheet, out hasYield))
                {
                    report.UnmatchedRows.Add(row);
                    report.UnmatchedAmount += row.Amount;
                    continue;
                }
                if (!buckets.ContainsKey(targetSheet))
                {
                    bucketOrder.Add(targetSheet);
                    bucketHasYield[targetSheet] = hasYield;
                    buckets[targetSheet] = new List<RiriyingTradeRow>();
                }
                buckets[targetSheet].Add(row);
            }

            foreach (string targetSheet in bucketOrder)
            {
                List<RiriyingTradeRow> sheetRows = buckets[targetSheet];
                if (sheetRows.Count == 0) continue;
                bool hasYield = bucketHasYield[targetSheet];

                Dictionary<string, List<RiriyingTradeRow>> sectionsData = new Dictionary<string, List<RiriyingTradeRow>>();
                Dictionary<string, int> sectionCounts = new Dictionary<string, int>();
                int mergedTotalRows = 0;
                decimal sheetTotalAmount = 0m;

                foreach (string sec in SectionOrder)
                {
                    List<RiriyingTradeRow> secRaw = sheetRows.Where(r => r.Section == sec).ToList();
                    if (secRaw.Count == 0) continue;
                    List<RiriyingTradeRow> secMerged = MergeRows(secRaw, hasYield);
                    sectionsData[sec] = secMerged;
                    sectionCounts[sec] = secMerged.Count;
                    mergedTotalRows += secMerged.Count;
                    sheetTotalAmount += secMerged.Sum(m => m.Amount);
                }

                string fileName = SanitizeFileName(string.IsNullOrEmpty(report.DatePrefix)
                    ? (targetSheet + ".xlsx")
                    : (report.DatePrefix + " " + targetSheet + ".xlsx"));
                string filePath = Path.Combine(finalOutputDir, fileName);

                WriteSummaryWorkbook(filePath, sectionsData, hasYield, sortDescByAccount);

                report.TotalOutputRows += mergedTotalRows;
                report.TotalOutputAmount += sheetTotalAmount;
                report.GeneratedFiles.Add(new RiriyingFileSummary
                {
                    TargetSheet = targetSheet,
                    FileName = fileName,
                    FilePath = filePath,
                    HasYield = hasYield,
                    RawCount = sheetRows.Count,
                    MergedCount = mergedTotalRows,
                    TotalAmount = sheetTotalAmount,
                    SectionCounts = sectionCounts
                });
            }

            return report;
        }

        private List<RiriyingTradeRow> ReadRawData(string excelPath, string sheetName, DateTime refDate, out List<string> warnings, out bool hasDateInfo)
        {
            warnings = new List<string>();
            hasDateInfo = false;
            List<RiriyingTradeRow> rows = new List<RiriyingTradeRow>();

            Dictionary<string, SheetGrid> grids = LoadSheetsFromXlsx(excelPath, new HashSet<string> { sheetName });
            SheetGrid ws;
            if (!grids.TryGetValue(sheetName, out ws))
                throw new InvalidOperationException(string.Format("工作簿中未找到【{0}】Sheet。", sheetName));

            Dictionary<string, int> headerMap = new Dictionary<string, int>();
            for (int c = 1; c <= ws.MaxCol; c++)
            {
                string hv = CleanText(ws.Get(1, c));
                if (!string.IsNullOrEmpty(hv) && !headerMap.ContainsKey(hv))
                    headerMap[hv] = c;
            }

            int dateCol = 0;
            if (headerMap.ContainsKey("日期")) dateCol = headerMap["日期"];
            else if (headerMap.ContainsKey("交易日期")) dateCol = headerMap["交易日期"];

            int speedCol = headerMap.ContainsKey("清算速度") ? headerMap["清算速度"] : 0;

            DateTime? lastSeenDate = null;

            for (int r = 2; r <= ws.MaxRow; r++)
            {
                if (dateCol > 0)
                {
                    DateTime? parsedD = ParseUserDate(ws.Get(r, dateCol), refDate);
                    if (parsedD.HasValue)
                    {
                        lastSeenDate = parsedD.Value;
                        hasDateInfo = true;
                    }
                }

                object prodRaw = ws.Get(r, 2);
                if (IsEmptyOrZero(prodRaw)) continue;
                string product = CleanText(prodRaw);
                if (product == "公式行" || product == "不填不填" || product == "产品") continue;

                object acctRaw = ws.Get(r, 14);
                string account = !IsEmptyOrZero(acctRaw) ? CleanText(acctRaw) : product;

                string direction = CleanText(ws.Get(r, 3));
                string elementText = CleanText(ws.Get(r, 4));
                object rawCode = ws.Get(r, 5);
                object amountRaw = ws.Get(r, 6);

                if (IsEmptyOrZero(direction) && IsEmptyOrZero(rawCode) && IsEmptyOrZero(amountRaw))
                    continue;

                object yieldRawVal = ws.Get(r, 7);
                object remarkRaw = ws.Get(r, 8);
                object exchangeRaw = ws.Get(r, 9);
                object fullCodeRaw = ws.Get(r, 10);
                object bondTypeRaw = ws.Get(r, 15);
                object ratingRaw = ws.Get(r, 16);
                object shortNameRaw = ws.Get(r, 17);
                object maturityRaw = ws.Get(r, 18);
                object remainDaysRaw = ws.Get(r, 19);
                object speedRaw = speedCol > 0 ? ws.Get(r, speedCol) : null;

                decimal? amtDec = ToDecimal(amountRaw);
                decimal amount = amtDec ?? 0m;
                if (!amtDec.HasValue)
                {
                    warnings.Add(string.Format("原数据第 {0} 行（{1}）：票面金额缺失或非数字（{2}），已按 0 处理。", r, account, amountRaw));
                }

                string remark;
                if (IsEmptyOrZero(remarkRaw) || IsExcelError(remarkRaw))
                {
                    string mapped;
                    remark = DirectionToRemark.TryGetValue(direction, out mapped) ? mapped : direction;
                    if (string.IsNullOrEmpty(remark))
                        warnings.Add(string.Format("原数据第 {0} 行（{1}）：交易方向/备注为空。", r, account));
                }
                else
                {
                    remark = CleanText(remarkRaw);
                }

                string bondCode = NormalizeBondCode(rawCode, fullCodeRaw, exchangeRaw);
                if (string.IsNullOrEmpty(bondCode))
                    warnings.Add(string.Format("原数据第 {0} 行（{1}）：债券代码为空。", r, account));

                string shortName;
                if (IsExcelError(shortNameRaw) || IsEmptyOrZero(shortNameRaw))
                {
                    warnings.Add(string.Format("原数据第 {0} 行（{1} / {2}）：债券简称缺失或报错（{3}），请确认已在 Excel 中通过 iFinD 刷新并保存！",
                        r, account, bondCode, shortNameRaw));
                    shortName = IsEmptyOrZero(shortNameRaw) ? "" : CleanText(shortNameRaw);
                }
                else
                {
                    shortName = CleanText(shortNameRaw);
                }

                if (IsExcelError(maturityRaw))
                {
                    warnings.Add(string.Format("原数据第 {0} 行（{1} / {2}）：到期日计算报错（{3}），请检查 iFinD 刷新。", r, account, bondCode, maturityRaw));
                }
                DateTime? maturityDate = ParseUserDate(maturityRaw, refDate);
                string maturityText = maturityDate.HasValue ? "" : ((IsEmptyOrZero(maturityRaw) || IsExcelError(maturityRaw)) ? "" : CleanText(maturityRaw));

                string remainDays;
                if (IsExcelError(remainDaysRaw))
                {
                    warnings.Add(string.Format("原数据第 {0} 行（{1} / {2}）：剩余天数计算报错（{3}），请检查 iFinD 刷新。", r, account, bondCode, remainDaysRaw));
                    remainDays = "";
                }
                else
                {
                    remainDays = IsEmptyOrZero(remainDaysRaw) ? "" : CleanText(remainDaysRaw);
                }

                if ((string.IsNullOrEmpty(remainDays) || remainDays == "0D" || remainDays == "0Y") && maturityDate.HasValue)
                {
                    int diffDays = (maturityDate.Value - refDate).Days;
                    if (diffDays > 365) remainDays = (diffDays / 365.0).ToString("0.0000", CultureInfo.InvariantCulture) + "Y";
                    else if (diffDays > 0) remainDays = diffDays + "D";
                }

                string bondType = (IsEmptyOrZero(bondTypeRaw) || IsExcelError(bondTypeRaw)) ? "" : CleanText(bondTypeRaw);
                string rating = (IsEmptyOrZero(ratingRaw) || IsExcelError(ratingRaw)) ? "" : CleanText(ratingRaw);

                string secWarn;
                string section = ClassifySection(bondType, rating, out secWarn);
                if (!string.IsNullOrEmpty(secWarn))
                    warnings.Add(string.Format("原数据第 {0} 行（{1} / {2}）：{3}", r, account, bondCode, secWarn));

                object yDisplay;
                string yKey;
                NormalizeYield(yieldRawVal, out yDisplay, out yKey);

                int settleSpeed = ParseSettleSpeed(speedRaw, elementText);
                bool isCd = IsCdBond(bondType, shortName, elementText);

                rows.Add(new RiriyingTradeRow
                {
                    RowNum = r,
                    TradeDate = dateCol > 0 ? lastSeenDate : null,
                    Product = account,
                    Direction = direction,
                    ElementText = elementText,
                    SettleSpeed = settleSpeed,
                    BondCode = bondCode,
                    ShortName = shortName,
                    MaturityDate = maturityDate,
                    MaturityText = maturityText,
                    RemainDays = remainDays,
                    Amount = amount,
                    YieldRaw = yDisplay,
                    YieldKey = yKey,
                    Remark = remark,
                    BondType = bondType,
                    Rating = rating,
                    Section = section,
                    IsCd = isCd
                });
            }

            return rows;
        }

        private static bool IsPrimaryMarket(string direction, string remark)
        {
            return (direction ?? "").Contains("分销") || (direction ?? "").Contains("缴款") || remark == "一级买入";
        }

        private static bool IsSecondaryTrade(string direction, string remark)
        {
            return direction == "买入" || direction == "卖出" || remark == "二级买入" || remark == "二级卖出";
        }

        private static List<RiriyingTradeRow> FilterTPlus1Positions(
            List<RiriyingTradeRow> rows,
            DateTime tDate,
            DateTime t1Date,
            out List<RiriyingFilteredOutRow> filteredOut,
            out List<string> warnings)
        {
            List<RiriyingTradeRow> kept = new List<RiriyingTradeRow>();
            filteredOut = new List<RiriyingFilteredOutRow>();
            warnings = new List<string>();

            foreach (RiriyingTradeRow row in rows)
            {
                if (!row.TradeDate.HasValue)
                {
                    warnings.Add(string.Format("原数据第 {0} 行（{1} / {2}）：缺少交易日期，无法判定属于 T日 还是 T+1日，已跳过！",
                        row.RowNum, row.Product, row.BondCode));
                    filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "缺少交易日期" });
                    continue;
                }

                bool isPrimary = IsPrimaryMarket(row.Direction, row.Remark);
                bool isSecondary = IsSecondaryTrade(row.Direction, row.Remark);
                DateTime rd = row.TradeDate.Value.Date;

                if (rd == tDate.Date)
                {
                    if (isPrimary)
                    {
                        if ((row.Direction ?? "").Contains("分销") && row.IsCd)
                            kept.Add(row);
                        else
                            filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "T日非存单分销/缴款（属T日头寸，非T+1）" });
                    }
                    else if (isSecondary)
                    {
                        if (row.SettleSpeed == 1)
                            kept.Add(row);
                        else
                            filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "T日 T+0 买卖（属T日头寸，非T+1）" });
                    }
                    else
                    {
                        warnings.Add(string.Format("原数据第 {0} 行（{1}）：未知交易方向【{2}】，已跳过。", row.RowNum, row.Product, row.Direction));
                        filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "未知交易方向：" + row.Direction });
                    }
                }
                else if (rd == t1Date.Date)
                {
                    if (isPrimary)
                    {
                        if ((row.Direction ?? "").Contains("分销") && row.IsCd)
                            filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "T+1日银行存单分销（属T+2头寸，非T+1）" });
                        else
                            kept.Add(row);
                    }
                    else if (isSecondary)
                    {
                        if (row.SettleSpeed == 0)
                            kept.Add(row);
                        else
                            filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "T+1日 T+1 买卖（属T+2头寸，非T+1）" });
                    }
                    else
                    {
                        warnings.Add(string.Format("原数据第 {0} 行（{1}）：未知交易方向【{2}】，已跳过。", row.RowNum, row.Product, row.Direction));
                        filteredOut.Add(new RiriyingFilteredOutRow { Row = row, Reason = "未知交易方向：" + row.Direction });
                    }
                }
                else
                {
                    filteredOut.Add(new RiriyingFilteredOutRow
                    {
                        Row = row,
                        Reason = string.Format("交易日 {0:yyyy-MM-dd} 不在 T日({1:MM.dd}) / T+1日({2:MM.dd}) 范围内", rd, tDate, t1Date)
                    });
                }
            }

            return kept;
        }

        private static List<RiriyingTradeRow> MergeRows(List<RiriyingTradeRow> rows, bool hasYield)
        {
            List<string> order = new List<string>();
            Dictionary<string, RiriyingTradeRow> grouped = new Dictionary<string, RiriyingTradeRow>(StringComparer.Ordinal);

            foreach (RiriyingTradeRow row in rows)
            {
                string acct = CleanText(row.Product);
                string code = CleanText(row.BondCode);
                string codeKey = code.ToUpperInvariant();
                string rem = CleanText(row.Remark);
                string key = hasYield
                    ? string.Join("\u001F", new[] { acct, codeKey, rem, row.YieldKey ?? "" })
                    : string.Join("\u001F", new[] { acct, codeKey, rem });

                RiriyingTradeRow existing;
                if (!grouped.TryGetValue(key, out existing))
                {
                    RiriyingTradeRow copy = row.Clone();
                    copy.Product = acct;
                    copy.BondCode = code;
                    copy.Remark = rem;
                    order.Add(key);
                    grouped[key] = copy;
                }
                else
                {
                    existing.Amount += row.Amount;
                }
            }

            return order.Select(k => grouped[k]).ToList();
        }

        // ==================== Fast Native OOXML .xlsx Writer (Zero Dependencies) ====================

        private static int CalcDisplayWidth(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            int w = 0;
            foreach (char ch in text) w += (ch > 127 ? 2 : 1);
            return w;
        }

        private static string XmlEsc(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
        }

        private static void WriteSummaryWorkbook(
            string outputPath,
            Dictionary<string, List<RiriyingTradeRow>> sectionsData,
            bool hasYield,
            bool sortDescByAccount)
        {
            string[] headers = hasYield
                ? new[] { "债券代码", "简称", "到期日", "剩余天数", "金额（万元）", "收益率", "备注", "账户" }
                : new[] { "债券代码", "简称", "到期日", "剩余天数", "金额（万元）", "备注", "账户" };

            double[] colWidths = hasYield
                ? new[] { 18.5, 30.4, 15.5, 24.4, 12.4, 11.0, 10.0, 20.5 }
                : new[] { 18.5, 30.4, 15.5, 24.4, 12.4, 10.0, 20.5 };

            // Style indices in styles.xml:
            // 0: default (宋体 11)
            // 1: center + border + general
            // 2: center + border + text '@' (Col 1 债券代码)
            // 3: center + border + date 'mm-dd-yy' (Col 3 到期日)
            // 4: left + no border + general (Section label AA+/ABS/ABN)

            StringBuilder rowsXml = new StringBuilder();

            // Row 1: Header
            rowsXml.Append("<row r=\"1\">");
            for (int c = 1; c <= headers.Length; c++)
            {
                int styleIdx = (c == 1) ? 2 : (c == 3 ? 3 : 1);
                string cellRef = ColumnLetter(c) + "1";
                rowsXml.AppendFormat("<c r=\"{0}\" s=\"{1}\" t=\"inlineStr\"><is><t>{2}</t></is></c>",
                    cellRef, styleIdx, XmlEsc(headers[c - 1]));
            }
            rowsXml.Append("</row>");

            int curRow = 2;
            foreach (string sec in SectionOrder)
            {
                List<RiriyingTradeRow> secRows;
                if (!sectionsData.TryGetValue(sec, out secRows) || secRows.Count == 0) continue;

                List<RiriyingTradeRow> ordered = sortDescByAccount
                    ? secRows.OrderByDescending(x => x.Product, StringComparer.Ordinal).ToList()
                    : secRows;

                if (sec != "NORMAL")
                {
                    curRow++; // 1 blank separator row
                    rowsXml.AppendFormat("<row r=\"{0}\"><c r=\"A{0}\" s=\"4\" t=\"inlineStr\"><is><t>{1}</t></is></c></row>",
                        curRow, XmlEsc(sec));
                    curRow++;
                }

                foreach (RiriyingTradeRow item in ordered)
                {
                    string acctClean = CleanText(item.Product);
                    object[] vals = hasYield
                        ? new object[] { item.BondCode, item.ShortName, (object)item.MaturityDate ?? item.MaturityText, item.RemainDays, item.Amount, item.YieldRaw, item.Remark, acctClean }
                        : new object[] { item.BondCode, item.ShortName, (object)item.MaturityDate ?? item.MaturityText, item.RemainDays, item.Amount, item.Remark, acctClean };

                    rowsXml.AppendFormat("<row r=\"{0}\">", curRow);
                    for (int c = 1; c <= vals.Length; c++)
                    {
                        object v = vals[c - 1];
                        string cellRef = ColumnLetter(c) + curRow;
                        int styleIdx = (c == 1) ? 2 : (c == 3 && v is DateTime ? 3 : 1);
                        string dispForWidth = "";

                        if (v == null || (v is string && ((string)v).Length == 0))
                        {
                            rowsXml.AppendFormat("<c r=\"{0}\" s=\"{1}\"/>", cellRef, styleIdx);
                        }
                        else if (v is DateTime)
                        {
                            DateTime dt = (DateTime)v;
                            int serial = (dt.Date - new DateTime(1899, 12, 30)).Days;
                            rowsXml.AppendFormat("<c r=\"{0}\" s=\"3\"><v>{1}</v></c>", cellRef, serial);
                            dispForWidth = dt.ToString("yyyy/MM/dd");
                        }
                        else if (v is decimal || v is double || v is int || v is long)
                        {
                            string numStr;
                            if (v is decimal)
                            {
                                decimal dec = (decimal)v;
                                numStr = (dec == Math.Truncate(dec))
                                    ? ((long)dec).ToString(CultureInfo.InvariantCulture)
                                    : dec.ToString("0.######", CultureInfo.InvariantCulture);
                            }
                            else
                            {
                                numStr = Convert.ToString(v, CultureInfo.InvariantCulture);
                            }
                            rowsXml.AppendFormat("<c r=\"{0}\" s=\"{1}\"><v>{2}</v></c>", cellRef, styleIdx, numStr);
                            dispForWidth = numStr;
                        }
                        else
                        {
                            string s = Convert.ToString(v, CultureInfo.InvariantCulture);
                            rowsXml.AppendFormat("<c r=\"{0}\" s=\"{1}\" t=\"inlineStr\"><is><t>{2}</t></is></c>",
                                cellRef, styleIdx, XmlEsc(s));
                            dispForWidth = s;
                        }

                        int w = CalcDisplayWidth(dispForWidth) + 3;
                        if (w > colWidths[c - 1]) colWidths[c - 1] = w;
                    }
                    rowsXml.Append("</row>");
                    curRow++;
                }
            }

            StringBuilder colsXml = new StringBuilder("<cols>");
            for (int c = 1; c <= colWidths.Length; c++)
            {
                colsXml.AppendFormat("<col min=\"{0}\" max=\"{0}\" width=\"{1}\" customWidth=\"1\"/>",
                    c, colWidths[c - 1].ToString("0.##", CultureInfo.InvariantCulture));
            }
            colsXml.Append("</cols>");

            string sheet1Xml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"100\" topLeftCell=\"A1\" workbookViewId=\"0\">"
                + "<selection activeCell=\"A1\" sqref=\"A1\"/>"
                + "</sheetView></sheetViews>"
                + "<sheetFormatPr defaultRowHeight=\"13.9\"/>"
                + colsXml.ToString()
                + "<sheetData>" + rowsXml.ToString() + "</sheetData>"
                + "</worksheet>";

            string stylesXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
                + "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"宋体\"/></font></fonts>"
                + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
                + "<borders count=\"2\">"
                + "<border><left/><right/><top/><bottom/><diagonal/></border>"
                + "<border>"
                + "<left style=\"thin\"><color rgb=\"FF000000\"/></left>"
                + "<right style=\"thin\"><color rgb=\"FF000000\"/></right>"
                + "<top style=\"thin\"><color rgb=\"FF000000\"/></top>"
                + "<bottom style=\"thin\"><color rgb=\"FF000000\"/></bottom>"
                + "<diagonal/>"
                + "</border>"
                + "</borders>"
                + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
                + "<cellXfs count=\"5\">"
                + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
                + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"
                + "<xf numFmtId=\"49\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"
                + "<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyNumberFormat=\"1\" applyFont=\"1\" applyBorder=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\" vertical=\"center\"/></xf>"
                + "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"left\" vertical=\"center\"/></xf>"
                + "</cellXfs>"
                + "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
                + "</styleSheet>";

            string workbookXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                + "<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>"
                + "</workbook>";

            string wbRelsXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>"
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>"
                + "</Relationships>";

            string rootRelsXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>"
                + "</Relationships>";

            string contentTypesXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>"
                + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"
                + "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>"
                + "</Types>";

            if (File.Exists(outputPath)) File.Delete(outputPath);
            using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipEntry(zip, "[Content_Types].xml", contentTypesXml);
                WriteZipEntry(zip, "_rels/.rels", rootRelsXml);
                WriteZipEntry(zip, "xl/workbook.xml", workbookXml);
                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", wbRelsXml);
                WriteZipEntry(zip, "xl/styles.xml", stylesXml);
                WriteZipEntry(zip, "xl/worksheets/sheet1.xml", sheet1Xml);
            }
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry e = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (StreamWriter sw = new StreamWriter(e.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        private static string SanitizeFileName(string name)
        {
            return Regex.Replace(name ?? "", @"[\\/:*?""<>|]", "_").Trim();
        }
    }
}
