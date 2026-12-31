using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace BondTradeFiller
{
    public class ExcelConnectionInfo
    {
        public bool IsConnectedToLiveExcel { get; set; }
        public string WorkbookName { get; set; }
        public string WorkbookFullPath { get; set; }
        public string StatusMessage { get; set; }
    }

    public class ExcelService
    {
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindowEx(IntPtr parentHandle, IntPtr childAfter, string className, string windowTitle);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder lpClassName, int nMaxCount);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(
            IntPtr hwnd,
            uint id,
            ref Guid iid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);

        private const uint OBJID_NATIVEOM = 0xFFFFFFF0;
        private static Guid IID_IDispatch = new Guid("00020400-0000-0000-C000-000000000046");

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        private const int SW_RESTORE = 9;
        private const int xlUp = -4162;

        // Formula columns in each sheet (1-based column indices) - NEVER overwrite these!
        private static readonly int[] Sheet1FormulaCols = new[] { 4, 13, 14, 15, 16 };       // D, M, N, O, P
        private static readonly int[] Sheet2FormulaCols = new[] { 4, 6, 13, 14, 15, 16, 17 }; // D, F, M, N, O, P, Q
        private static readonly int[] Sheet3FormulaCols = new[] { 4, 6, 13, 14, 16, 17, 18 }; // D, F, M, N, P, Q, R

        private const int xlCalculationManual = -4135;
        private const int xlCalculationAutomatic = -4105;

        private static void RetryCom(Action action, int maxWaitMs = 8000)
        {
            DateTime deadline = DateTime.UtcNow.AddMilliseconds(maxWaitMs);
            while (true)
            {
                try
                {
                    action();
                    return;
                }
                catch (COMException ex)
                {
                    if (IsCallRejected(ex) && DateTime.UtcNow < deadline)
                    {
                        Thread.Sleep(150);
                        continue;
                    }
                    throw;
                }
            }
        }

        private static void SetCellValueSafe(dynamic cell, object value)
        {
            RetryCom(() => cell.Value2 = value);
        }

        private static void SetCellFormulaSafe(dynamic cell, string formula)
        {
            RetryCom(() => cell.Formula = formula);
        }

        public ElementWriteResult WriteElementRowsToRiriyingTemplate(
            string ririyingTemplatePath,
            List<ElementRowRecord> rows,
            DateTime defaultTradeDate,
            bool clearBeforeWrite,
            bool saveAfterWrite,
            Action<string> progressCallback = null)
        {
            if (string.IsNullOrEmpty(ririyingTemplatePath) || !File.Exists(ririyingTemplatePath))
                throw new InvalidOperationException("未找到【每日数据录入模板.xlsx】，请先在标签③选择模板文件。");
            if (rows == null || rows.Count == 0)
                throw new InvalidOperationException("没有可同步的要素记录。");

            // Filter out blank separator rows so 原数据 INDEX formulas stay compact and clean
            List<ElementRowRecord> dataRows = new List<ElementRowRecord>();
            foreach (ElementRowRecord r in rows)
            {
                if (!r.IsBlankRow) dataRows.Add(r);
            }
            if (dataRows.Count == 0)
                throw new InvalidOperationException("没有有效的非空要素记录。");

            dynamic excelApp;
            dynamic wb;
            bool openedByUs;
            EnsureExactWorkbookOpen(ririyingTemplatePath, progressCallback, out excelApp, out wb, out openedByUs);

            dynamic ws1 = GetSheetOrThrow(wb, "Sheet1");
            ElementWriteResult result = new ElementWriteResult();
            result.WorkbookName = (string)wb.Name;
            result.SheetName = "Sheet1";

            bool prevScreenUpdating = true;
            int prevCalc = xlCalculationAutomatic;
            try { prevScreenUpdating = (bool)excelApp.ScreenUpdating; } catch { }
            try { prevCalc = (int)excelApp.Calculation; } catch { }

            try
            {
                RetryCom(() => excelApp.ScreenUpdating = false);
                try { RetryCom(() => excelApp.Calculation = xlCalculationManual); } catch { }

                int startRow = 2;
                if (clearBeforeWrite)
                {
                    int maxR = 200;
                    try
                    {
                        dynamic ur = ws1.UsedRange;
                        int urLast = (int)ur.Row + (int)ur.Rows.Count - 1;
                        maxR = Math.Min(Math.Max(urLast, 200), 1000);
                    }
                    catch { }
                    if (maxR >= 2)
                    {
                        ws1.Range[ws1.Cells[2, 1], ws1.Cells[maxR, 14]].ClearContents();
                    }
                    startRow = 2;
                }
                else
                {
                    // Find next empty row after last row with C (产品) or E (要素) or J (代码)
                    int scanMax = 300;
                    try
                    {
                        dynamic ur = ws1.UsedRange;
                        int urLast = (int)ur.Row + (int)ur.Rows.Count - 1;
                        scanMax = Math.Min(Math.Max(urLast, 300), 1000);
                    }
                    catch { }
                    int lastUsed = 1;
                    object[,] vals = ws1.Range[ws1.Cells[2, 1], ws1.Cells[scanMax, 10]].Value2 as object[,];
                    if (vals != null)
                    {
                        int lowR = vals.GetLowerBound(0);
                        int highR = vals.GetUpperBound(0);
                        int lowC = vals.GetLowerBound(1);
                        for (int i = highR; i >= lowR; i--)
                        {
                            object cVal = vals[i, lowC + 2];
                            object eVal = vals[i, lowC + 4];
                            object jVal = vals[i, lowC + 9];
                            if ((cVal != null && !string.IsNullOrWhiteSpace(cVal.ToString()))
                                || (eVal != null && !string.IsNullOrWhiteSpace(eVal.ToString()))
                                || (jVal != null && !string.IsNullOrWhiteSpace(jVal.ToString())))
                            {
                                lastUsed = 2 + (i - lowR);
                                break;
                            }
                        }
                    }
                    startRow = lastUsed + 1;
                }

                int r = startRow;
                foreach (ElementRowRecord rec in dataRows)
                {
                    DateTime rowDate = rec.TradeDate.HasValue ? rec.TradeDate.Value.Date : defaultTradeDate.Date;

                    // A: 日期
                    TrySetNumberFormat(ws1.Cells[r, 1], "yyyy/mm/dd");
                    ws1.Cells[r, 1].Value2 = rowDate.ToOADate();

                    // B: 交易员
                    ws1.Cells[r, 2].Value2 = rec.TraderName ?? "";

                    // C: 产品
                    ws1.Cells[r, 3].Value2 = rec.ProductName ?? "";

                    // D: 交易方向
                    ws1.Cells[r, 4].Value2 = rec.Direction ?? "";

                    // E: 要素
                    ws1.Cells[r, 5].Value2 = rec.RawElement ?? "";

                    // G: 结算金额 (if cached or primary issue netPrice*amt*100)
                    if (rec.CachedSettlementAmount.HasValue)
                    {
                        TrySetNumberFormat(ws1.Cells[r, 7], "#,##0.00");
                        ws1.Cells[r, 7].Value2 = rec.CachedSettlementAmount.Value;
                    }
                    else if ((rec.Direction == "缴款" || rec.Direction == "分销") && rec.NetPrice.HasValue && rec.FaceAmount.HasValue)
                    {
                        TrySetNumberFormat(ws1.Cells[r, 7], "#,##0.00");
                        ws1.Cells[r, 7].Value2 = rec.NetPrice.Value * rec.FaceAmount.Value * 100.0;
                    }

                    // J: 代码 (text format to preserve leading zeros)
                    TrySetNumberFormat(ws1.Cells[r, 10], "@");
                    ws1.Cells[r, 10].Value2 = rec.BondCode ?? "";

                    // K: 票面金额
                    if (rec.FaceAmount.HasValue)
                    {
                        TryResetGeneralFormat(ws1.Cells[r, 11]);
                        ws1.Cells[r, 11].Value2 = rec.FaceAmount.Value;
                    }

                    // L: 收益率
                    if (rec.IsExerciseYield && !string.IsNullOrEmpty(rec.YieldDisplay))
                    {
                        TrySetNumberFormat(ws1.Cells[r, 12], "@");
                        ws1.Cells[r, 12].Value2 = rec.YieldDisplay;
                    }
                    else if (rec.YieldValue.HasValue)
                    {
                        TryResetGeneralFormat(ws1.Cells[r, 12]);
                        ws1.Cells[r, 12].Value2 = rec.YieldValue.Value;
                    }
                    else if (!string.IsNullOrEmpty(rec.YieldDisplay))
                    {
                        ws1.Cells[r, 12].Value2 = rec.YieldDisplay;
                    }

                    // M: 净价
                    if (rec.NetPrice.HasValue)
                    {
                        TryResetGeneralFormat(ws1.Cells[r, 13]);
                        ws1.Cells[r, 13].Value2 = rec.NetPrice.Value;
                    }

                    // N: 清算速度 (only interbank T+1 -> "(+1)", else blank)
                    TrySetNumberFormat(ws1.Cells[r, 14], "@");
                    ws1.Cells[r, 14].Value2 = rec.ClearingSpeedTag ?? "";

                    result.DataRowCount++;
                    r++;
                }

                result.StartRow = startRow;
                result.EndRow = r - 1;
                result.TotalRowCount = dataRows.Count;
            }
            catch (COMException ex)
            {
                if (IsCallRejected(ex))
                    throw new InvalidOperationException("Excel 正忙（可能是同花顺 iFinD 正在刷新或单元格处于编辑状态），已自动重试 8 秒仍未就绪，请稍等几秒再试。");
                throw;
            }
            finally
            {
                try { excelApp.Calculation = prevCalc; } catch { }
                try { excelApp.ScreenUpdating = prevScreenUpdating; } catch { }
            }

            try { excelApp.Calculate(); } catch { }

            if (saveAfterWrite)
            {
                try
                {
                    wb.Save();
                    result.Saved = true;
                }
                catch
                {
                    result.Saved = false;
                }
            }

            // Close workbook ONLY if we silently opened it (so Tab 3 can read/refresh it cleanly without locking issues)
            if (openedByUs)
            {
                try { wb.Close(false); } catch { }
            }

            return result;
        }

        public ElementWriteResult WriteElementSummaryToLastSheet(string preferredPath, List<ElementRowRecord> rows, bool clearBeforeWrite, bool saveAfterWrite, Action<string> progressCallback = null)
        {
            if (rows == null || rows.Count == 0)
                throw new InvalidOperationException("没有可写入的要素记录。");

            dynamic excelApp;
            dynamic wb;
            bool openedByUs;
            EnsureWorkbookOpen(preferredPath, progressCallback, out excelApp, out wb, out openedByUs);

            int sheetCount = (int)wb.Worksheets.Count;
            if (sheetCount < 1)
                throw new InvalidOperationException("目标工作簿中没有工作表。");

            dynamic wsLast = wb.Worksheets.Item(sheetCount);
            string ifindFunc = DetectIfindFuncName(wb);

            ElementWriteResult result = new ElementWriteResult();
            result.WorkbookName = (string)wb.Name;
            result.SheetName = (string)wsLast.Name;

            bool prevScreenUpdating = true;
            int prevCalc = xlCalculationAutomatic;
            try { prevScreenUpdating = (bool)excelApp.ScreenUpdating; } catch { }
            try { prevCalc = (int)excelApp.Calculation; } catch { }

            int startRow = 2;
            int endRow = 2;

            try
            {
                RetryCom(() => excelApp.ScreenUpdating = false);
                try { RetryCom(() => excelApp.Calculation = xlCalculationManual); } catch { }

                // Ensure Row 1 headers match the exact target layout (A:L + helper N:Q)
                SetupLastSheetHeaders(wsLast);

                if (clearBeforeWrite)
                {
                    ClearLastSheetDataArea(wsLast);
                    startRow = 2;
                }
                else
                {
                    startRow = GetNextAppendRowForLastSheet(wsLast);
                }

                endRow = startRow + rows.Count - 1;
                DateTime today = DateTime.Today;

                for (int idx = 0; idx < rows.Count; idx++)
                {
                    int r = startRow + idx;
                    ElementRowRecord rec = rows[idx];

                    if (rec.IsBlankRow)
                    {
                        // Leave blank separator row completely clean for 1-to-1 row alignment
                        continue;
                    }

                    SetCellValueSafe(wsLast.Cells[r, 1], rec.ProductName ?? "");
                    SetCellValueSafe(wsLast.Cells[r, 2], rec.Direction ?? "");
                    SetCellValueSafe(wsLast.Cells[r, 3], rec.RawElement ?? "");
                    SetCellValueSafe(wsLast.Cells[r, 4], "");
                    SetCellValueSafe(wsLast.Cells[r, 6], "");
                    SetCellValueSafe(wsLast.Cells[r, 7], "");

                    TrySetNumberFormat(wsLast.Cells[r, 8], "@");
                    SetCellValueSafe(wsLast.Cells[r, 8], rec.BondCode ?? "");

                    if (rec.FaceAmount.HasValue)
                    {
                        TryResetGeneralFormat(wsLast.Cells[r, 9]);
                        SetCellValueSafe(wsLast.Cells[r, 9], rec.FaceAmount.Value);
                    }

                    if (rec.IsExerciseYield && !string.IsNullOrEmpty(rec.YieldDisplay))
                    {
                        TrySetNumberFormat(wsLast.Cells[r, 10], "@");
                        SetCellValueSafe(wsLast.Cells[r, 10], rec.YieldDisplay);
                    }
                    else if (rec.YieldValue.HasValue)
                    {
                        TryResetGeneralFormat(wsLast.Cells[r, 10]);
                        SetCellValueSafe(wsLast.Cells[r, 10], rec.YieldValue.Value);
                    }
                    else if (!string.IsNullOrEmpty(rec.YieldDisplay))
                    {
                        SetCellValueSafe(wsLast.Cells[r, 10], rec.YieldDisplay);
                    }

                    if (rec.NetPrice.HasValue)
                    {
                        TryResetGeneralFormat(wsLast.Cells[r, 11]);
                        SetCellValueSafe(wsLast.Cells[r, 11], rec.NetPrice.Value);
                    }

                    TrySetNumberFormat(wsLast.Cells[r, 12], "@");
                    SetCellValueSafe(wsLast.Cells[r, 12], rec.ClearingSpeedTag ?? "");

                    // Helper Col N (14): Settlement date
                    DateTime defaultDate = today.AddDays(rec.ClearingSpeedTag == "(+1)" ? 1 : 0);
                    TrySetNumberFormat(wsLast.Cells[r, 14], "yyyy/mm/dd");
                    if (rec.SettlementDate.HasValue && rec.SettlementDate.Value.Date != defaultDate)
                    {
                        SetCellValueSafe(wsLast.Cells[r, 14], rec.SettlementDate.Value.Date.ToOADate());
                    }
                    else
                    {
                        SetCellFormulaSafe(wsLast.Cells[r, 14], string.Format("=IF(L{0}=\"(+1)\",TODAY()+1,TODAY())", r));
                    }

                    // Helper Col O (15): numeric yield (strips "行权")
                    SetCellFormulaSafe(wsLast.Cells[r, 15], string.Format("=IF(J{0}=\"\",\"\",VALUE(SUBSTITUTE(J{0},\"行权\",\"\")))", r));

                    // Helper Col P (16): Net price (use K if explicitly provided; else calculate via iFinD with flag 101 for 行权 / 100 for 到期)
                    SetCellFormulaSafe(wsLast.Cells[r, 16], string.Format(
                        "=IF(H{0}=\"\",\"\",IF(K{0}<>\"\",K{0},IF(O{0}=\"\",\"\",{1}(\"ths_calc_price_bond\",H{0},N{0},O{0},IF(ISNUMBER(SEARCH(\"行权\",J{0})),101,100),100,\"\",0,\"\",\"\",\"\",\"\"))))",
                        r, ifindFunc));

                    // Helper Col Q (17): Full price (for 缴款/分销 issue price = net price with 0 accrued; for secondary trades call iFinD full price, rounding .SH net price to 3 decimals)
                    SetCellFormulaSafe(wsLast.Cells[r, 17], string.Format(
                        "=IF(OR(H{0}=\"\",P{0}=\"\"),\"\",IF(OR(B{0}=\"缴款\",B{0}=\"分销\"),IF(RIGHT(TRIM(H{0}),3)=\".SH\",ROUND(P{0},3),P{0}),{1}(\"ths_full_price_by_net_price_bond\",H{0},N{0},IF(RIGHT(TRIM(H{0}),3)=\".SH\",ROUND(P{0},3),P{0}),\"\",0,\"\",\"\",\"\",\"\")))",
                        r, ifindFunc));

                    // Output Col E (5): 结算金额 = FullPrice * FaceAmount(万) * 100
                    TrySetNumberFormat(wsLast.Cells[r, 5], "#,##0.00");
                    SetCellFormulaSafe(wsLast.Cells[r, 5], string.Format("=IF(OR(Q{0}=\"\",I{0}=\"\"),\"\",Q{0}*I{0}*100)", r));

                    result.DataRowCount++;
                    string dateInfo = (rec.SettlementDate.HasValue && rec.SettlementDate.Value.Date != defaultDate)
                        ? string.Format(" [交割日:{0:MM/dd}]", rec.SettlementDate.Value.Date)
                        : "";
                    string csInfo = string.IsNullOrEmpty(rec.ClearingSpeedTag) ? "" : (" " + rec.ClearingSpeedTag);
                    string warnInfo = rec.HasWarning ? (" [需核对:" + rec.StatusNote + "]") : "";

                    result.Details.Add(string.Format("第{0}行 | {1} {2} 代码:{3} 面额:{4} 收益率:{5} 净价:{6}{7}{8}{9}",
                        r, rec.ProductName, rec.Direction, rec.BondCode,
                        rec.FaceAmount.HasValue ? TradeParser.FormatNumberCompact(rec.FaceAmount.Value) : "-",
                        string.IsNullOrEmpty(rec.YieldDisplay) ? "-" : rec.YieldDisplay,
                        rec.NetPrice.HasValue ? TradeParser.FormatNumberCompact(rec.NetPrice.Value) : "-",
                        csInfo, dateInfo, warnInfo));
                }

                // Apply 微软雅黑 10号 font uniformly to A1:Q{endRow}
                dynamic allRng = wsLast.Range[wsLast.Cells[1, 1], wsLast.Cells[Math.Max(endRow, 2), 17]];
                allRng.Font.Name = "微软雅黑";
                allRng.Font.Size = 10;

                // Ensure crisp column widths for output columns E:L
                try
                {
                    wsLast.Columns[5].ColumnWidth = 16;   // E: 结算金额
                    wsLast.Columns[6].ColumnWidth = 4;    // F: 空列
                    wsLast.Columns[7].ColumnWidth = 11;   // G: 要素已更新
                    wsLast.Columns[8].ColumnWidth = 15;   // H: 代码
                    wsLast.Columns[9].ColumnWidth = 11;   // I: 票面金额
                    wsLast.Columns[10].ColumnWidth = 12;  // J: 收益率
                    wsLast.Columns[11].ColumnWidth = 10;  // K: 净价
                    wsLast.Columns[12].ColumnWidth = 10;  // L: 清算速度
                }
                catch { }

                result.StartRow = startRow;
                result.EndRow = endRow;
                result.TotalRowCount = rows.Count;
            }
            catch (COMException ex)
            {
                if (IsCallRejected(ex))
                {
                    throw new InvalidOperationException("Excel 正忙（可能是同花顺 iFinD 正在刷新或单元格处于编辑状态），已自动重试 8 秒仍未就绪，请稍等几秒再点写入。");
                }
                throw;
            }
            finally
            {
                try { excelApp.Calculation = prevCalc; } catch { }
                try { excelApp.ScreenUpdating = prevScreenUpdating; } catch { }
            }

            try { excelApp.Calculate(); } catch { }

            if (saveAfterWrite)
            {
                try
                {
                    wb.Save();
                    result.Saved = true;
                }
                catch
                {
                    result.Saved = false;
                }
            }

            // Activate last sheet and select E{startRow}:L{endRow} so user can immediately Ctrl+C!
            try
            {
                wb.Activate();
                wsLast.Activate();
                wsLast.Range[wsLast.Cells[startRow, 5], wsLast.Cells[Math.Max(endRow, startRow), 12]].Select();
                BringExcelToFront(excelApp);
            }
            catch { }

            return result;
        }

        public string ClearLastSheet(string preferredPath, bool saveAfterClear, bool bringExcelToFront, Action<string> progressCallback = null)
        {
            dynamic excelApp;
            dynamic wb;
            bool openedByUs;
            EnsureWorkbookOpen(preferredPath, progressCallback, out excelApp, out wb, out openedByUs);

            int sheetCount = (int)wb.Worksheets.Count;
            dynamic wsLast = wb.Worksheets.Item(sheetCount);
            string sheetName = (string)wsLast.Name;

            bool prevScreenUpdating = true;
            int prevCalc = xlCalculationAutomatic;
            try { prevScreenUpdating = (bool)excelApp.ScreenUpdating; } catch { }
            try { prevCalc = (int)excelApp.Calculation; } catch { }

            try
            {
                RetryCom(() => excelApp.ScreenUpdating = false);
                try { RetryCom(() => excelApp.Calculation = xlCalculationManual); } catch { }
                SetupLastSheetHeaders(wsLast);
                ClearLastSheetDataArea(wsLast);
            }
            catch (COMException ex)
            {
                if (IsCallRejected(ex))
                {
                    throw new InvalidOperationException("Excel 当前正处于单元格编辑状态，请先在 Excel 里按 Esc 或回车退出编辑再试。");
                }
                throw;
            }
            finally
            {
                try { RetryCom(() => excelApp.Calculation = prevCalc); } catch { }
                try { excelApp.ScreenUpdating = prevScreenUpdating; } catch { }
            }

            if (saveAfterClear)
            {
                try { wb.Save(); } catch { }
            }

            if (bringExcelToFront)
            {
                try
                {
                    wb.Activate();
                    wsLast.Activate();
                    wsLast.Cells[2, 1].Select();
                    BringExcelToFront(excelApp);
                }
                catch { }
            }

            return sheetName;
        }

        private static void TrySetNumberFormat(dynamic cell, string fmt)
        {
            try { cell.NumberFormat = fmt; }
            catch { }
        }

        private static void TryResetGeneralFormat(dynamic cell)
        {
            try { cell.NumberFormat = "General"; }
            catch
            {
                try { cell.NumberFormatLocal = "G/通用格式"; }
                catch { }
            }
        }

        private static string DetectIfindFuncName(dynamic wb)
        {
            // Inspect Sheet 2 ("收益率算净价-总额") D2 formula to reuse the exact local iFinD function prefix
            try
            {
                dynamic wsYtm = GetSheetOrThrow(wb, SheetNames.YieldToMaturity);
                if ((bool)wsYtm.Cells[2, 4].HasFormula)
                {
                    string f = Convert.ToString(wsYtm.Cells[2, 4].Formula);
                    if (!string.IsNullOrEmpty(f))
                    {
                        System.Text.RegularExpressions.Match m = System.Text.RegularExpressions.Regex.Match(f, @"^=?([^,()]*?thsiFinD)\s*\(", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                        if (m.Success && !string.IsNullOrWhiteSpace(m.Groups[1].Value))
                        {
                            return m.Groups[1].Value.Trim();
                        }
                    }
                }
            }
            catch { }
            return "thsiFinD";
        }

        private static void SetupLastSheetHeaders(dynamic ws)
        {
            string[] headers = new[]
            {
                "产品", "交易方向", "要素", "复核",
                "结算金额", "", "要素已更新",
                "代码", "票面金额", "收益率", "净价", "清算速度",
                "", "交割日期", "收益率数值", "测算净价", "全价"
            };
            for (int c = 1; c <= headers.Length; c++)
            {
                ws.Cells[1, c].Value2 = headers[c - 1];
            }
            dynamic hdrRng = ws.Range[ws.Cells[1, 1], ws.Cells[1, headers.Length]];
            hdrRng.Font.Name = "微软雅黑";
            hdrRng.Font.Size = 10;
        }

        private static void ClearLastSheetDataArea(dynamic ws)
        {
            int maxR = 200;
            try
            {
                dynamic ur = ws.UsedRange;
                int urLast = (int)ur.Row + (int)ur.Rows.Count - 1;
                maxR = Math.Min(Math.Max(urLast, 200), 5000);
            }
            catch { }

            if (maxR >= 2)
            {
                ws.Range[ws.Cells[2, 1], ws.Cells[maxR, 18]].ClearContents();
            }
        }

        private static int GetNextAppendRowForLastSheet(dynamic ws)
        {
            int scanMax = 200;
            try
            {
                dynamic ur = ws.UsedRange;
                int urLast = (int)ur.Row + (int)ur.Rows.Count - 1;
                scanMax = Math.Min(Math.Max(urLast, 200), 5000);
            }
            catch { }

            int lastUsed = 1;
            object[,] vals = ws.Range[ws.Cells[2, 1], ws.Cells[scanMax, 8]].Value2 as object[,];
            if (vals != null)
            {
                int lowR = vals.GetLowerBound(0);
                int highR = vals.GetUpperBound(0);
                int lowC = vals.GetLowerBound(1);
                for (int i = highR; i >= lowR; i--)
                {
                    object a = vals[i, lowC];
                    object c = vals[i, lowC + 2];
                    object h = vals[i, lowC + 7];
                    if ((a != null && !string.IsNullOrWhiteSpace(a.ToString()))
                        || (c != null && !string.IsNullOrWhiteSpace(c.ToString()))
                        || (h != null && !string.IsNullOrWhiteSpace(h.ToString())))
                    {
                        lastUsed = 2 + (i - lowR);
                        break;
                    }
                }
            }
            return lastUsed + 1;
        }

        public ClearResult ClearFirstThreeSheets(string preferredPath, bool saveAfterClear, bool bringExcelToFront, Action<string> progressCallback = null)
        {
            dynamic excelApp;
            dynamic wb;
            bool openedByUs;
            EnsureWorkbookOpen(preferredPath, progressCallback, out excelApp, out wb, out openedByUs);

            ClearResult result = new ClearResult();
            result.WorkbookName = (string)wb.Name;

            dynamic wsNet = GetSheetOrThrow(wb, SheetNames.NetPrice);
            dynamic wsYtm = GetSheetOrThrow(wb, SheetNames.YieldToMaturity);
            dynamic wsYte = GetSheetOrThrow(wb, SheetNames.YieldToExercise);

            bool prevScreenUpdating = true;
            int prevCalc = xlCalculationAutomatic;
            try { prevScreenUpdating = (bool)excelApp.ScreenUpdating; } catch { }
            try { prevCalc = (int)excelApp.Calculation; } catch { }

            try
            {
                RetryCom(() => excelApp.ScreenUpdating = false);
                try { RetryCom(() => excelApp.Calculation = xlCalculationManual); } catch { }

                int r1, f1;
                ClearSheetInputColumns(wsNet, true, out r1, out f1);
                result.NetPriceClearedRows = r1;

                int r2, f2;
                ClearSheetInputColumns(wsYtm, false, out r2, out f2);
                result.YieldClearedRows = r2;

                int r3, f3;
                ClearSheetInputColumns(wsYte, false, out r3, out f3);
                result.ExerciseYieldClearedRows = r3;

                result.RestoredDateFormulas = f1 + f2 + f3;
            }
            catch (COMException ex)
            {
                if (IsCallRejected(ex))
                {
                    throw new InvalidOperationException("Excel 当前正处于单元格编辑状态（光标停在单元格内），请先在 Excel 里按 Esc 或回车退出编辑，再执行清空。");
                }
                throw;
            }
            finally
            {
                try { RetryCom(() => excelApp.Calculation = prevCalc); } catch { }
                try { excelApp.ScreenUpdating = prevScreenUpdating; } catch { }
            }

            try { excelApp.Calculate(); } catch { }

            if (saveAfterClear)
            {
                try
                {
                    wb.Save();
                    result.Saved = true;
                }
                catch
                {
                    result.Saved = false;
                }
            }

            if (bringExcelToFront)
            {
                try
                {
                    wb.Activate();
                    wsNet.Activate();
                    wsNet.Cells[2, 1].Select();
                    BringExcelToFront(excelApp);
                }
                catch { }
            }

            return result;
        }

        private static void ClearSheetInputColumns(dynamic ws, bool clearColF, out int clearedRows, out int restoredDateFormulas)
        {
            clearedRows = 0;
            restoredDateFormulas = 0;

            int scanMax = 30;
            try
            {
                dynamic ur = ws.UsedRange;
                int urLast = (int)ur.Row + (int)ur.Rows.Count - 1;
                scanMax = Math.Min(Math.Max(urLast, 30), 5000);
            }
            catch { }

            int lastDataRow = 1;
            if (scanMax >= 2)
            {
                object[,] vals = ws.Range[ws.Cells[2, 1], ws.Cells[scanMax, 12]].Value2 as object[,];
                if (vals != null)
                {
                    int lowR = vals.GetLowerBound(0);
                    int highR = vals.GetUpperBound(0);
                    int lowC = vals.GetLowerBound(1);

                    // Input columns within 1..12 (0-based offsets from lowC):
                    // Sheet 1: A(0), B(1), C(2), E(4), F(5), G(6), H(7), I(8), J(9), K(10), L(11)
                    // Sheet 2/3: skip D(3) and F(5) because both are formula columns!
                    int[] inputOffsets = clearColF
                        ? new[] { 0, 1, 2, 4, 5, 6, 7, 8, 9, 10, 11 }
                        : new[] { 0, 1, 2, 4, 6, 7, 8, 9, 10, 11 };

                    for (int i = lowR; i <= highR; i++)
                    {
                        bool hasAny = false;
                        foreach (int off in inputOffsets)
                        {
                            object v = vals[i, lowC + off];
                            if (v != null && !string.IsNullOrWhiteSpace(v.ToString()))
                            {
                                hasAny = true;
                                break;
                            }
                        }
                        if (hasAny)
                        {
                            clearedRows++;
                            lastDataRow = 2 + (i - lowR);
                        }
                    }
                }
            }

            // Clear ONLY input columns so D, (F on Sheet2/3), M, N, O, P, Q, R formulas are 100% preserved!
            if (lastDataRow >= 2)
            {
                ws.Range[ws.Cells[2, 1], ws.Cells[lastDataRow, 3]].ClearContents();
                if (clearColF)
                {
                    ws.Range[ws.Cells[2, 5], ws.Cells[lastDataRow, 12]].ClearContents();
                }
                else
                {
                    ws.Range[ws.Cells[2, 5], ws.Cells[lastDataRow, 5]].ClearContents();
                    ws.Range[ws.Cells[2, 7], ws.Cells[lastDataRow, 12]].ClearContents();
                }
            }

            // Restore Column N (14) back to =IF(H{r}="T+1",TODAY()+1,TODAY()) on formula rows where yesterday had a fixed custom date
            // Also reset Column F (6) NumberFormat back to 0.0000 so stale 3-decimal formats left by prior .SH rows don't carry over to .IB rows
            int restoreMax = Math.Max(lastDataRow, 30);
            try { ws.Range[ws.Cells[2, 6], ws.Cells[restoreMax, 6]].NumberFormat = "0.0000"; } catch { }
            for (int r = 2; r <= restoreMax; r++)
            {
                try
                {
                    bool isFormulaRow = (r <= 30) || (bool)ws.Cells[r, 4].HasFormula;
                    if (!isFormulaRow) continue;
                    if (!(bool)ws.Cells[r, 14].HasFormula)
                    {
                        ws.Cells[r, 14].Formula = string.Format("=IF(H{0}=\"T+1\",TODAY()+1,TODAY())", r);
                        ws.Cells[r, 14].NumberFormat = "yyyy/mm/dd";
                        restoredDateFormulas++;
                    }
                }
                catch { }
            }
        }

        public void OpenWorkbookNormally(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
                throw new InvalidOperationException("请先选择有效的 Excel 文件路径。");

            // 1. If already open in a visible Excel, simply bring it to front instead of opening a duplicate locked copy!
            List<dynamic> apps = GetAllRunningExcels();
            foreach (dynamic app in apps)
            {
                try
                {
                    dynamic wb = FindMatchingOpenWorkbook(app, filePath);
                    if (wb != null)
                    {
                        wb.Activate();
                        BringExcelToFront(app);
                        return;
                    }
                }
                catch { }
            }

            // 2. If a visible Excel (with iFinD already loaded) is running, open the file inside it
            foreach (dynamic app in apps)
            {
                try
                {
                    dynamic wb = app.Workbooks.Open(filePath);
                    wb.Activate();
                    BringExcelToFront(app);
                    return;
                }
                catch { }
            }

            // 3. If Excel is already in the middle of starting up and locking this file, don't launch a second copy!
            if (IsWorkbookAlreadyLockedByRunningExcel(filePath))
            {
                return;
            }

            // 4. Clean up any invisible ghost Excel process (Visible=False, Workbooks=0) that could hijack the launch and break iFinD Ribbon
            CleanupHiddenZombieExcels();

            // 5. Launch via explorer.exe so it is 100% identical to manually double-clicking the file in Windows Explorer
            LaunchViaExplorer(filePath);
        }

        public ExcelConnectionInfo DetectConnectionAndLoadLookup(string preferredPath, CounterpartyLookup lookup)
        {
            ExcelConnectionInfo info = new ExcelConnectionInfo();

            // 1. Try attaching to any already-open Excel/WPS instance
            bool hitCallRejected = false;
            List<dynamic> apps = GetAllRunningExcels();
            foreach (dynamic excelApp in apps)
            {
                try
                {
                    dynamic wb = FindMatchingOpenWorkbook(excelApp, preferredPath);
                    if (wb != null)
                    {
                        info.IsConnectedToLiveExcel = true;
                        info.WorkbookName = (string)wb.Name;
                        info.WorkbookFullPath = (string)wb.FullName;
                        LoadLookupFromLiveWorkbook(wb, lookup);
                        info.StatusMessage = string.Format("已连接打开的 Excel：{0}（固收平台 {1} 家机构 / {2} 个代码）",
                            info.WorkbookName, lookup.InstitutionCount, lookup.TraderCodeCount + lookup.DealerCodeCount);
                        return info;
                    }
                }
                catch (COMException ex)
                {
                    if (IsCallRejected(ex)) hitCallRejected = true;
                }
                catch { }
            }

            if (hitCallRejected)
            {
                info.StatusMessage = "检测到 Excel 正在忙碌或编辑单元格，请先完成加载/按 Esc 退出编辑后点「刷新连接」";
                return info;
            }

            // 2. Fallback: read 固收平台 directly from selected file on disk (no need to launch Excel yet)
            if (!string.IsNullOrEmpty(preferredPath) && File.Exists(preferredPath))
            {
                info.IsConnectedToLiveExcel = false;
                info.WorkbookName = Path.GetFileName(preferredPath);
                info.WorkbookFullPath = preferredPath;
                bool ok = lookup.LoadFromWorkbookFile(preferredPath);
                if (ok)
                {
                    info.StatusMessage = string.Format("未检测到打开的 Excel，写入时将以正常模式自动打开（加载同花顺插件）：{0}（固收平台 {1} 家机构）",
                        info.WorkbookName, lookup.InstitutionCount);
                }
                else
                {
                    info.StatusMessage = string.Format("已选择文件：{0}（未能读取「固收平台」表，请确认模板正确）", info.WorkbookName);
                }
                return info;
            }

            info.IsConnectedToLiveExcel = false;
            info.StatusMessage = "请先打开你的 Excel（如 start6.xlsm），或点击右侧「选择Excel」";
            return info;
        }

        public WriteResult AppendTrades(string preferredPath, List<TradeRecord> records, bool saveAfterWrite, CounterpartyLookup lookup, Action<string> progressCallback = null)
        {
            if (records == null || records.Count == 0)
                throw new InvalidOperationException("没有可写入的交易记录。");

            dynamic excelApp;
            dynamic wb;
            bool openedByUs;
            EnsureWorkbookOpen(preferredPath, progressCallback, out excelApp, out wb, out openedByUs);

            // Refresh lookup if it was empty
            if (lookup != null && lookup.InstitutionCount == 0)
            {
                try { LoadLookupFromLiveWorkbook(wb, lookup); } catch { }
            }

            WriteResult result = new WriteResult();
            result.WorkbookName = (string)wb.Name;

            dynamic wsNet = GetSheetOrThrow(wb, SheetNames.NetPrice);
            dynamic wsYtm = GetSheetOrThrow(wb, SheetNames.YieldToMaturity);
            dynamic wsYte = GetSheetOrThrow(wb, SheetNames.YieldToExercise);

            int nextRowNet = GetNextAppendRow(wsNet);
            int nextRowYtm = GetNextAppendRow(wsYtm);
            int nextRowYte = GetNextAppendRow(wsYte);
            int firstRowNet = nextRowNet;
            int firstRowYtm = nextRowYtm;
            int firstRowYte = nextRowYte;

            bool prevScreenUpdating = true;
            int prevCalc = xlCalculationAutomatic;
            try { prevScreenUpdating = (bool)excelApp.ScreenUpdating; } catch { }
            try { prevCalc = (int)excelApp.Calculation; } catch { }

            try
            {
                RetryCom(() => excelApp.ScreenUpdating = false);
                try { RetryCom(() => excelApp.Calculation = xlCalculationManual); } catch { }

                foreach (TradeRecord rec in records)
                {
                    string noteTag = "";
                    if (rec.HasWarning)
                        noteTag = " [需核对: " + rec.StatusNote + "]";
                    else if (!string.IsNullOrEmpty(rec.StatusNote) && (rec.StatusNote.StartsWith("合单") || rec.StatusNote.StartsWith("拆单")))
                        noteTag = " [" + rec.StatusNote + "]";

                    bool isShBond = !string.IsNullOrEmpty(rec.BondCode)
                        && rec.BondCode.Trim().EndsWith(".SH", StringComparison.OrdinalIgnoreCase);

                    if (rec.TargetSheet == SheetTarget.NetPrice)
                    {
                        EnsureFormulasForRow(wsNet, nextRowNet, Sheet1FormulaCols);
                        WriteCommonColumns(wsNet, nextRowNet, rec);
                        if (rec.NetPrice.HasValue)
                        {
                            double npVal = isShBond
                                ? Math.Round(rec.NetPrice.Value, 3, MidpointRounding.AwayFromZero)
                                : rec.NetPrice.Value;
                            wsNet.Cells[nextRowNet, 6].Value2 = npVal;
                        }
                        try { wsNet.Cells[nextRowNet, 6].NumberFormat = isShBond ? "0.000" : "0.0000"; } catch { }
                        if (!string.IsNullOrWhiteSpace(rec.YieldDisplay))
                        {
                            wsNet.Cells[nextRowNet, 7].Value2 = rec.YieldDisplay;
                        }
                        if (isShBond) EnsureShRoundFormulaSheet1(wsNet, nextRowNet);
                        string dateTag1 = ApplySettlementDateColumn(wsNet, nextRowNet, rec);
                        result.Details.Add(string.Format("[{0}] 第{1}行 | {2} {3} {4} 面额{5} 净价{6} 对手:{7}{8}{9}{10}",
                            SheetNames.NetPrice, nextRowNet, rec.ProductName, rec.Direction, rec.BondCode,
                            rec.FaceAmount.HasValue ? TradeParser.FormatNumberCompact(rec.FaceAmount.Value) : "-",
                            rec.NetPrice.HasValue ? TradeParser.FormatNumberCompact(isShBond ? Math.Round(rec.NetPrice.Value, 3, MidpointRounding.AwayFromZero) : rec.NetPrice.Value) : "-",
                            rec.Counterparty,
                            string.IsNullOrEmpty(rec.TraderOrSeatCode) ? "" : (" " + rec.TraderOrSeatCode),
                            dateTag1,
                            noteTag));
                        nextRowNet++;
                        result.NetPriceCount++;
                    }
                    else if (rec.TargetSheet == SheetTarget.YieldToMaturity)
                    {
                        EnsureFormulasForRow(wsYtm, nextRowYtm, Sheet2FormulaCols);
                        WriteCommonColumns(wsYtm, nextRowYtm, rec);
                        if (rec.YieldValue.HasValue)
                        {
                            wsYtm.Cells[nextRowYtm, 7].Value2 = rec.YieldValue.Value;
                        }
                        else if (!string.IsNullOrWhiteSpace(rec.YieldDisplay))
                        {
                            wsYtm.Cells[nextRowYtm, 7].Value2 = rec.YieldDisplay;
                        }
                        if (isShBond)
                        {
                            EnsureShRoundFormulaYieldSheet(wsYtm, nextRowYtm);
                        }
                        try { wsYtm.Cells[nextRowYtm, 6].NumberFormat = isShBond ? "0.000" : "0.0000"; } catch { }
                        string dateTag2 = ApplySettlementDateColumn(wsYtm, nextRowYtm, rec);
                        result.Details.Add(string.Format("[{0}] 第{1}行 | {2} {3} {4} 面额{5} 收益率{6} 对手:{7}{8}{9}",
                            SheetNames.YieldToMaturity, nextRowYtm, rec.ProductName, rec.Direction, rec.BondCode,
                            rec.FaceAmount.HasValue ? TradeParser.FormatNumberCompact(rec.FaceAmount.Value) : "-",
                            rec.YieldDisplay,
                            rec.Counterparty,
                            dateTag2,
                            noteTag));
                        nextRowYtm++;
                        result.YieldCount++;
                    }
                    else // YieldToExercise
                    {
                        EnsureFormulasForRow(wsYte, nextRowYte, Sheet3FormulaCols);
                        WriteCommonColumns(wsYte, nextRowYte, rec);
                        if (!string.IsNullOrWhiteSpace(rec.YieldDisplay))
                        {
                            string yd = rec.YieldDisplay.Contains("行权") ? rec.YieldDisplay : (rec.YieldDisplay + "行权");
                            wsYte.Cells[nextRowYte, 7].Value2 = yd;
                        }
                        else if (rec.YieldValue.HasValue)
                        {
                            wsYte.Cells[nextRowYte, 7].Value2 = TradeParser.FormatNumberCompact(rec.YieldValue.Value) + "行权";
                        }
                        if (isShBond)
                        {
                            EnsureShRoundFormulaYieldSheet(wsYte, nextRowYte);
                        }
                        try { wsYte.Cells[nextRowYte, 6].NumberFormat = isShBond ? "0.000" : "0.0000"; } catch { }
                        string dateTag3 = ApplySettlementDateColumn(wsYte, nextRowYte, rec);
                        result.Details.Add(string.Format("[{0}] 第{1}行 | {2} {3} {4} 面额{5} 行权{6} 对手:{7}{8}{9}",
                            SheetNames.YieldToExercise, nextRowYte, rec.ProductName, rec.Direction, rec.BondCode,
                            rec.FaceAmount.HasValue ? TradeParser.FormatNumberCompact(rec.FaceAmount.Value) : "-",
                            rec.YieldDisplay,
                            rec.Counterparty,
                            dateTag3,
                            noteTag));
                        nextRowYte++;
                        result.ExerciseYieldCount++;
                    }
                }
            }
            catch (COMException ex)
            {
                if (IsCallRejected(ex))
                {
                    throw new InvalidOperationException("Excel 当前正处于单元格编辑状态（光标停在单元格内），请先在 Excel 里按 Esc 或回车退出编辑，再点「一键写入 Excel」。");
                }
                throw;
            }
            finally
            {
                try { RetryCom(() => excelApp.Calculation = prevCalc); } catch { }
                try { excelApp.ScreenUpdating = prevScreenUpdating; } catch { }
            }

            // Trigger calculation so Excel/iFinD picks up the newly written cells
            try { excelApp.Calculate(); } catch { }

            if (saveAfterWrite)
            {
                try
                {
                    wb.Save();
                    result.Saved = true;
                }
                catch
                {
                    result.Saved = false;
                }
            }

            // Activate the first sheet that received new rows and bring Excel to the front
            try
            {
                wb.Activate();
                if (result.NetPriceCount > 0)
                {
                    wsNet.Activate();
                    wsNet.Cells[firstRowNet, 1].Select();
                }
                else if (result.YieldCount > 0)
                {
                    wsYtm.Activate();
                    wsYtm.Cells[firstRowYtm, 1].Select();
                }
                else if (result.ExerciseYieldCount > 0)
                {
                    wsYte.Activate();
                    wsYte.Cells[firstRowYte, 1].Select();
                }
                BringExcelToFront(excelApp);
            }
            catch { }

            return result;
        }

        private static void WriteCommonColumns(dynamic ws, int row, TradeRecord rec)
        {
            ws.Cells[row, 1].Value2 = rec.ProductName ?? "";
            ws.Cells[row, 2].Value2 = rec.Direction ?? "";
            ws.Cells[row, 3].NumberFormat = "@";
            ws.Cells[row, 3].Value2 = rec.BondCode ?? "";
            if (rec.FaceAmount.HasValue)
            {
                ws.Cells[row, 5].Value2 = rec.FaceAmount.Value;
            }
            if (!string.IsNullOrWhiteSpace(rec.ClearingSpeed))
            {
                ws.Cells[row, 8].Value2 = rec.ClearingSpeed;
            }
            if (!string.IsNullOrWhiteSpace(rec.Counterparty))
            {
                ws.Cells[row, 9].Value2 = rec.Counterparty;
            }
            if (!string.IsNullOrWhiteSpace(rec.TraderOrSeatCode))
            {
                ws.Cells[row, 10].NumberFormat = "@";
                ws.Cells[row, 10].Value2 = rec.TraderOrSeatCode;
            }
            if (!string.IsNullOrWhiteSpace(rec.AgreementNo))
            {
                ws.Cells[row, 11].NumberFormat = "@";
                ws.Cells[row, 11].Value2 = rec.AgreementNo;
            }
            if (!string.IsNullOrWhiteSpace(rec.AccountNo))
            {
                ws.Cells[row, 12].NumberFormat = "@";
                ws.Cells[row, 12].Value2 = rec.AccountNo;
            }
        }

        private static int GetNextAppendRow(dynamic ws)
        {
            const int startRow = 2;
            const int blockSize = 500;
            int offset = 0;
            int lastOccupied = 1;
            int consecutiveBlanks = 0;

            while (offset < 5000)
            {
                int r1 = startRow + offset;
                int r2 = r1 + blockSize - 1;
                object[,] vals = ws.Range[ws.Cells[r1, 1], ws.Cells[r2, 3]].Value2 as object[,];
                if (vals == null) break;

                int lowR = vals.GetLowerBound(0);
                int highR = vals.GetUpperBound(0);
                int lowC = vals.GetLowerBound(1);

                for (int i = lowR; i <= highR; i++)
                {
                    int sheetRow = r1 + (i - lowR);
                    object a = vals[i, lowC];
                    object c = vals[i, lowC + 2];
                    bool hasA = a != null && !string.IsNullOrWhiteSpace(a.ToString());
                    bool hasC = c != null && !string.IsNullOrWhiteSpace(c.ToString());

                    if (hasA || hasC)
                    {
                        lastOccupied = sheetRow;
                        consecutiveBlanks = 0;
                    }
                    else
                    {
                        consecutiveBlanks++;
                        if (consecutiveBlanks >= 3)
                        {
                            return lastOccupied + 1;
                        }
                    }
                }
                offset += blockSize;
            }

            return lastOccupied + 1;
        }

        private static string ApplySettlementDateColumn(dynamic ws, int row, TradeRecord rec)
        {
            DateTime today = DateTime.Today;
            bool isT1 = string.Equals(rec.ClearingSpeed, "T+1", StringComparison.OrdinalIgnoreCase);
            DateTime defaultFormulaDate = today.AddDays(isT1 ? 1 : 0);

            if (rec.SettlementDate.HasValue && rec.SettlementDate.Value.Date != defaultFormulaDate)
            {
                // Instruction date differs from today's T+0/T+1 default (e.g. today is 12.25 and instruction says "12.26 T+0" -> 12.26):
                // Write exact settlement date into Col N so iFinD calculates Full Price / Net Price on that exact date!
                try
                {
                    ws.Cells[row, 14].Value2 = rec.SettlementDate.Value.Date.ToOADate();
                    ws.Cells[row, 14].NumberFormat = "yyyy/mm/dd";
                }
                catch { }
                return string.Format(" [交割日:{0:yyyy/MM/dd}]", rec.SettlementDate.Value.Date);
            }
            else
            {
                // Matches today's T+0/T+1 default: ensure Col N has =IF(H{r}="T+1",TODAY()+1,TODAY())
                try
                {
                    ws.Cells[row, 14].Formula = string.Format("=IF(H{0}=\"T+1\",TODAY()+1,TODAY())", row);
                    ws.Cells[row, 14].NumberFormat = "yyyy/mm/dd";
                }
                catch { }
                return isT1 ? string.Format(" [交割日:{0:yyyy/MM/dd}]", defaultFormulaDate) : "";
            }
        }

        private static void EnsureShRoundFormulaSheet1(dynamic ws, int row)
        {
            try
            {
                if (!(bool)ws.Cells[row, 15].HasFormula) return;
                string f = Convert.ToString(ws.Cells[row, 15].Formula);
                if (string.IsNullOrEmpty(f) || f.IndexOf("ROUND(", StringComparison.OrdinalIgnoreCase) >= 0) return;
                string target = ",F" + row + ",";
                if (f.IndexOf(target, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string repl = string.Format(",IF(RIGHT(TRIM(C{0}),3)=\".SH\",ROUND(F{0},3),F{0}),", row);
                    ws.Cells[row, 15].Formula = f.Replace(target, repl);
                }
            }
            catch { }
        }

        private static void EnsureShRoundFormulaYieldSheet(dynamic ws, int row)
        {
            try
            {
                if (!(bool)ws.Cells[row, 6].HasFormula) return;
                string f = Convert.ToString(ws.Cells[row, 6].Formula);
                if (string.IsNullOrEmpty(f) || f.IndexOf("ROUND(", StringComparison.OrdinalIgnoreCase) >= 0) return;
                if (f.IndexOf("ths_calc_price_bond", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string expr = f.TrimStart('=');
                    ws.Cells[row, 6].Formula = string.Format("=IF(RIGHT(TRIM(C{0}),3)=\".SH\",ROUND({1},3),{1})", row, expr);
                }
            }
            catch { }
        }

        private static void EnsureFormulasForRow(dynamic ws, int targetRow, int[] formulaCols)
        {
            if (targetRow <= 2) return;

            foreach (int col in formulaCols)
            {
                try
                {
                    bool hasFormula = (bool)ws.Cells[targetRow, col].HasFormula;
                    if (!hasFormula)
                    {
                        int srcRow = -1;
                        for (int r = targetRow - 1; r >= 2; r--)
                        {
                            if ((bool)ws.Cells[r, col].HasFormula)
                            {
                                srcRow = r;
                                break;
                            }
                        }

                        if (srcRow >= 2)
                        {
                            string r1c1 = (string)ws.Cells[srcRow, col].FormulaR1C1;
                            if (!string.IsNullOrEmpty(r1c1))
                            {
                                ws.Cells[targetRow, col].FormulaR1C1 = r1c1;
                                try
                                {
                                    ws.Cells[targetRow, col].NumberFormat = ws.Cells[srcRow, col].NumberFormat;
                                }
                                catch { }
                            }
                        }
                    }
                }
                catch { }
            }
        }

        private static void EnsureExactWorkbookOpen(string filePath, Action<string> progressCallback, out dynamic excelApp, out dynamic wb, out bool openedByUs)
        {
            openedByUs = false;
            excelApp = null;
            wb = null;
            string normFull = Path.GetFullPath(filePath);
            string normName = Path.GetFileName(filePath);

            // 1. Check only EXACT path/filename match across visible Excel instances
            List<dynamic> runningApps = GetAllRunningExcels();
            foreach (dynamic app in runningApps)
            {
                try
                {
                    int cnt = (int)app.Workbooks.Count;
                    for (int i = 1; i <= cnt; i++)
                    {
                        dynamic cand = app.Workbooks[i];
                        string full = Convert.ToString(cand.FullName);
                        string name = Convert.ToString(cand.Name);
                        if (string.Equals(full, normFull, StringComparison.OrdinalIgnoreCase)
                            || string.Equals(name, normName, StringComparison.OrdinalIgnoreCase))
                        {
                            excelApp = app;
                            wb = cand;
                            return;
                        }
                    }
                }
                catch { }
            }

            // 2. If Excel is already visible & running, open exact workbook inside it
            if (runningApps.Count > 0)
            {
                foreach (dynamic app in runningApps)
                {
                    try
                    {
                        if (progressCallback != null) progressCallback("正在打开【" + normName + "】...");
                        wb = app.Workbooks.Open(filePath);
                        excelApp = app;
                        openedByUs = true;
                        return;
                    }
                    catch { }
                }
            }

            // 3. Otherwise launch via explorer.exe and wait for exact workbook match
            if (progressCallback != null) progressCallback("正在启动 Excel 打开【" + normName + "】...");
            CleanupHiddenZombieExcels();
            LaunchViaExplorer(filePath);

            for (int i = 0; i < 120; i++)
            {
                Thread.Sleep(500);
                List<dynamic> apps = GetAllRunningExcels();
                foreach (dynamic app in apps)
                {
                    try
                    {
                        int cnt = (int)app.Workbooks.Count;
                        for (int w = 1; w <= cnt; w++)
                        {
                            dynamic cand = app.Workbooks[w];
                            string full = Convert.ToString(cand.FullName);
                            string name = Convert.ToString(cand.Name);
                            if (string.Equals(full, normFull, StringComparison.OrdinalIgnoreCase)
                                || string.Equals(name, normName, StringComparison.OrdinalIgnoreCase))
                            {
                                excelApp = app;
                                wb = cand;
                                openedByUs = true;
                                return;
                            }
                        }
                    }
                    catch { }
                }
            }

            throw new InvalidOperationException("等待打开【" + normName + "】超时，请先手动打开该文件再重试。");
        }

        private static void EnsureWorkbookOpen(string preferredPath, Action<string> progressCallback, out dynamic excelApp, out dynamic wb, out bool openedByUs)
        {
            openedByUs = false;
            excelApp = null;
            wb = null;

            // 1. Check all currently running Excel/WPS instances (preserving user's loaded iFinD add-in!)
            List<dynamic> runningApps = GetAllRunningExcels();
            foreach (dynamic app in runningApps)
            {
                try
                {
                    dynamic found = FindMatchingOpenWorkbook(app, preferredPath);
                    if (found != null)
                    {
                        excelApp = app;
                        wb = found;
                        return;
                    }
                }
                catch { }
            }

            if (string.IsNullOrEmpty(preferredPath) || !File.Exists(preferredPath))
            {
                throw new InvalidOperationException("未找到已打开的目标 Excel，且尚未选择有效的 Excel 文件路径。请先打开 Excel 或点击「选择Excel」。");
            }

            // 2. If Excel is already running (so iFinD add-in is already loaded in that Excel!), open the file inside it
            if (runningApps.Count > 0)
            {
                foreach (dynamic app in runningApps)
                {
                    try
                    {
                        if (progressCallback != null) progressCallback("正在已打开的 Excel 中加载工作簿...");
                        wb = app.Workbooks.Open(preferredPath);
                        excelApp = app;
                        openedByUs = true;
                        return;
                    }
                    catch { }
                }
            }

            // 3. No visible Excel is attached yet:
            //    Check if Excel is ALREADY starting up and locking this workbook (e.g. user just clicked "打开 Excel" a moment ago).
            //    Only launch a new Excel if it is NOT already being opened — prevents "文件正在使用/只读" lock popups!
            if (IsWorkbookAlreadyLockedByRunningExcel(preferredPath))
            {
                if (progressCallback != null)
                    progressCallback("检测到 Excel 正在打开工作簿，等待加载完成...");
            }
            else
            {
                if (progressCallback != null)
                    progressCallback("正在正常启动 Excel 并加载同花顺 iFinD 插件，请稍候...");

                CleanupHiddenZombieExcels();
                LaunchViaExplorer(preferredPath);
            }

            // Poll up to 60 seconds using passive EXCEL7 window handle & ROT only (NEVER BindToMoniker, which spawns a 2nd Excel!)
            for (int i = 0; i < 120; i++)
            {
                Thread.Sleep(500);
                if (progressCallback != null && i > 0 && i % 4 == 0)
                {
                    progressCallback(string.Format("正在等待 Excel 及同花顺插件完成加载（已等待 {0} 秒）...", (i + 1) / 2));
                }

                List<dynamic> apps = GetAllRunningExcels();
                foreach (dynamic app in apps)
                {
                    try
                    {
                        dynamic found = FindMatchingOpenWorkbook(app, preferredPath);
                        if (found != null)
                        {
                            // Brief extra pause so iFinD add-in finishes ribbon/UDF initialization
                            Thread.Sleep(800);
                            EnsureIfindAddinConnected(app);
                            excelApp = app;
                            wb = found;
                            openedByUs = true;
                            return;
                        }
                    }
                    catch { }
                }
            }

            throw new InvalidOperationException(
                "已以正常模式启动 Excel，但等待工作簿加载超时（可能是 Excel 弹出提示框、受保护视图或同花顺插件正在登录）。\n" +
                "请先在 Excel 窗口完成打开/登录，然后再次点击「一键写入 Excel」。");
        }

        private static void EnsureIfindAddinConnected(dynamic excelApp)
        {
            try
            {
                dynamic comAddIns = excelApp.COMAddIns;
                int count = (int)comAddIns.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic addin = comAddIns.Item(i);
                    string progId = Convert.ToString(addin.ProgId);
                    if (progId != null && progId.IndexOf("Ths", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        bool connected = false;
                        try { connected = (bool)addin.Connect; } catch { }
                        if (!connected)
                        {
                            try { addin.Connect = true; } catch { }
                        }
                    }
                }
            }
            catch { }
        }

        private static bool IsSpreadsheetProcessRunning()
        {
            try
            {
                if (Process.GetProcessesByName("EXCEL").Length > 0) return true;
                if (Process.GetProcessesByName("et").Length > 0) return true;
            }
            catch { }
            return false;
        }

        private static List<dynamic> GetAllRunningExcels()
        {
            List<dynamic> result = new List<dynamic>();
            HashSet<int> seenHwnds = new HashSet<int>();

            // 1. Enumerate all XLMAIN -> XLDESK -> EXCEL7 windows via AccessibleObjectFromWindow (works even before ROT!)
            try
            {
                List<IntPtr> xlMains = new List<IntPtr>();
                EnumWindows((hWnd, lParam) =>
                {
                    System.Text.StringBuilder sb = new System.Text.StringBuilder(64);
                    if (GetClassName(hWnd, sb, sb.Capacity) > 0 && sb.ToString() == "XLMAIN")
                    {
                        xlMains.Add(hWnd);
                    }
                    return true;
                }, IntPtr.Zero);

                foreach (IntPtr xlMain in xlMains)
                {
                    IntPtr desk = FindWindowEx(xlMain, IntPtr.Zero, "XLDESK", null);
                    if (desk == IntPtr.Zero) continue;
                    IntPtr excel7 = FindWindowEx(desk, IntPtr.Zero, "EXCEL7", null);
                    if (excel7 == IntPtr.Zero) continue;

                    object obj;
                    Guid iid = IID_IDispatch;
                    int hr = AccessibleObjectFromWindow(excel7, OBJID_NATIVEOM, ref iid, out obj);
                    if (hr >= 0 && obj != null)
                    {
                        try
                        {
                            dynamic win = obj;
                            dynamic app = win.Application;
                            bool isVisible = true;
                            try { isVisible = (bool)app.Visible; } catch { }
                            if (!isVisible) continue;
                            int hwnd = (int)app.Hwnd;
                            if (seenHwnds.Add(hwnd))
                            {
                                result.Add(app);
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }

            // 2. Also check ROT for visible Excel / WPS Spreadsheets (skip hidden ghost instances!)
            string[] progIds = new[] { "Excel.Application", "Ket.Application", "ET.Application" };
            foreach (string progId in progIds)
            {
                try
                {
                    object appObj = Marshal.GetActiveObject(progId);
                    if (appObj != null)
                    {
                        dynamic app = appObj;
                        bool isVisible = false;
                        try { isVisible = (bool)app.Visible; } catch { }
                        if (!isVisible) continue;
                        int hwnd = 0;
                        try { hwnd = (int)app.Hwnd; } catch { }
                        if (hwnd == 0 || seenHwnds.Add(hwnd))
                        {
                            result.Add(app);
                        }
                    }
                }
                catch { }
            }

            return result;
        }

        private static void BringExcelToFront(dynamic excelApp)
        {
            try
            {
                IntPtr hwnd = new IntPtr((int)excelApp.Hwnd);
                if (hwnd != IntPtr.Zero)
                {
                    // Only restore if minimized! Calling SW_RESTORE on a maximized window un-maximizes it!
                    if (IsIconic(hwnd))
                    {
                        ShowWindowAsync(hwnd, SW_RESTORE);
                    }
                    SetForegroundWindow(hwnd);
                }
            }
            catch { }
        }

        private static bool IsWorkbookAlreadyLockedByRunningExcel(string filePath)
        {
            if (!IsSpreadsheetProcessRunning()) return false;
            try
            {
                string dir = Path.GetDirectoryName(filePath);
                string name = Path.GetFileName(filePath);
                string lockFile = Path.Combine(dir, "~$" + name);
                if (File.Exists(lockFile)) return true;

                // Also test if file is currently write-locked by an active Excel process
                using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    return false;
                }
            }
            catch (IOException)
            {
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static void LaunchViaExplorer(string filePath)
        {
            try
            {
                Process.Start(new ProcessStartInfo("explorer.exe", "\"" + filePath + "\"")
                {
                    UseShellExecute = false
                });
            }
            catch
            {
                Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }

        private static void CleanupHiddenZombieExcels()
        {
            // Only remove completely hidden Excel processes that have 0 open workbooks and no visible window
            // (prevents leftover iFinD/COM ghost Excel from hijacking a fresh launch without Ribbon UI)
            try
            {
                object appObj = null;
                try { appObj = Marshal.GetActiveObject("Excel.Application"); } catch { }
                if (appObj != null)
                {
                    dynamic app = appObj;
                    bool visible = true;
                    int wbCount = 1;
                    try { visible = (bool)app.Visible; } catch { }
                    try { wbCount = (int)app.Workbooks.Count; } catch { }

                    if (!visible && wbCount == 0)
                    {
                        try { app.Quit(); } catch { }
                        Thread.Sleep(500);
                    }
                }
            }
            catch { }

            try
            {
                Process[] procs = Process.GetProcessesByName("EXCEL");
                foreach (Process p in procs)
                {
                    try
                    {
                        // Only touch headless processes with no main window AND no XLMAIN window
                        if (p.MainWindowHandle == IntPtr.Zero && !HasVisibleXlMainForPid(p.Id))
                        {
                            // Double check we have no visible Excel at all before killing a headless ghost
                            if (GetAllRunningExcels().Count == 0)
                            {
                                p.Kill();
                                p.WaitForExit(1500);
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        private static bool HasVisibleXlMainForPid(int pid)
        {
            bool found = false;
            try
            {
                EnumWindows((hWnd, lParam) =>
                {
                    if (!IsWindowVisible(hWnd)) return true;
                    uint winPid;
                    GetWindowThreadProcessId(hWnd, out winPid);
                    if ((int)winPid == pid)
                    {
                        System.Text.StringBuilder sb = new System.Text.StringBuilder(64);
                        if (GetClassName(hWnd, sb, sb.Capacity) > 0 && sb.ToString() == "XLMAIN")
                        {
                            found = true;
                            return false;
                        }
                    }
                    return true;
                }, IntPtr.Zero);
            }
            catch { }
            return found;
        }

        private static dynamic FindMatchingOpenWorkbook(dynamic excelApp, string preferredPath)
        {
            int count = (int)excelApp.Workbooks.Count;
            if (count <= 0) return null;

            string prefFull = !string.IsNullOrEmpty(preferredPath) ? Path.GetFullPath(preferredPath) : "";
            string prefName = !string.IsNullOrEmpty(preferredPath) ? Path.GetFileName(preferredPath) : "";

            // Pass 1: exact path or file name match
            if (!string.IsNullOrEmpty(prefName))
            {
                for (int i = 1; i <= count; i++)
                {
                    dynamic wb = excelApp.Workbooks[i];
                    string full = (string)wb.FullName;
                    string name = (string)wb.Name;
                    if (string.Equals(full, prefFull, StringComparison.OrdinalIgnoreCase)
                        || string.Equals(name, prefName, StringComparison.OrdinalIgnoreCase))
                    {
                        return wb;
                    }
                }
            }

            // Pass 2: auto-match any open workbook containing our 3 target sheets
            for (int i = 1; i <= count; i++)
            {
                dynamic wb = excelApp.Workbooks[i];
                if (HasTargetSheets(wb))
                {
                    return wb;
                }
            }

            return null;
        }

        private static bool HasTargetSheets(dynamic wb)
        {
            bool has1 = false, has2 = false, has3 = false;
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                string name = (string)wb.Worksheets[i].Name;
                if (name == SheetNames.NetPrice) has1 = true;
                else if (name == SheetNames.YieldToMaturity) has2 = true;
                else if (name == SheetNames.YieldToExercise) has3 = true;
            }
            return has1 && has2 && has3;
        }

        private static dynamic GetSheetOrThrow(dynamic wb, string sheetName)
        {
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic ws = wb.Worksheets[i];
                if (string.Equals((string)ws.Name, sheetName, StringComparison.Ordinal))
                {
                    return ws;
                }
            }
            throw new InvalidOperationException(string.Format("当前工作簿中未找到名为「{0}」的工作表。", sheetName));
        }

        private static void LoadLookupFromLiveWorkbook(dynamic wb, CounterpartyLookup lookup)
        {
            if (lookup == null) return;
            dynamic ws = null;
            int count = (int)wb.Worksheets.Count;
            for (int i = 1; i <= count; i++)
            {
                if (string.Equals((string)wb.Worksheets[i].Name, SheetNames.FixedIncomePlatform, StringComparison.Ordinal))
                {
                    ws = wb.Worksheets[i];
                    break;
                }
            }
            if (ws == null) return;

            int lastA = (int)ws.Cells[ws.Rows.Count, 1].End(xlUp).Row;
            int lastB = (int)ws.Cells[ws.Rows.Count, 2].End(xlUp).Row;
            int lastRow = Math.Max(lastA, lastB);
            if (lastRow < 3) lastRow = 3;
            if (lastRow > 5000) lastRow = 5000;

            object[,] values = ws.Range[ws.Cells[1, 1], ws.Cells[lastRow, 14]].Value2 as object[,];
            lookup.LoadFrom2DArray(values, (string)wb.Name + " (实时Excel)");
        }

        private static bool IsCallRejected(COMException ex)
        {
            return ex != null && (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x800AC472));
        }
    }
}
