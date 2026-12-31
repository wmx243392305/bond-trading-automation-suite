"""
Excel + 同花顺 iFinD 加载项自动刷新与计算完毕检测模块
- 在生成 T+1 子表前，先检测【原数据】有效行是否已全部完成 iFinD 计算
- 若存在 #NAME? / #N/A / 空值 / 正在提取，则自动唤起本机 Excel、加载 iFinD 插件（XLL + XLA + COM AddIn）、
  触发公式重算，并实时轮询等待直到所有有效行计算完毕后保存
"""
from __future__ import annotations

import os
import shutil
import tempfile
import time
from typing import Callable, List, Optional, Tuple

import openpyxl

ERROR_MARKERS = (
    "#NAME?", "#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NULL!",
    "#GETTING_DATA", "ERR:", "正在提取", "提取中", "LOADING", "N/A",
)

# COM Variant 错误码（Excel 返回给 win32com 的错误整型，如 -2146826259 对应 #NAME?）
COM_ERROR_INT_MIN = -2146827000
COM_ERROR_INT_MAX = -2146826000


def _is_cell_pending_or_error(val) -> bool:
    if val is None:
        return True
    if isinstance(val, int) and COM_ERROR_INT_MIN <= val <= COM_ERROR_INT_MAX:
        return True
    if isinstance(val, (int, float)) and val == 0:
        return True
    s = str(val).strip()
    if not s or s == "0":
        return True
    up = s.upper()
    for m in ERROR_MARKERS:
        if m in up:
            return True
    return False


def _is_empty_or_zero(val) -> bool:
    if val is None:
        return True
    if isinstance(val, (int, float)) and val == 0:
        return True
    s = str(val).strip()
    return s == "" or s == "0"


def check_cached_data_ready(excel_path: str, sheet_name: str = "原数据") -> Tuple[bool, int, int]:
    """
    快速预检（不启动 Excel）：
    1. 检查【原数据】中有效行是否都已有缓存计算结果；
    2. 若存在 Sheet1，同时核对 Sheet1 与 原数据 的有效交易行是否一致、有无 #REF! 错行，
       若发现错行/重复引用/漏行则强制触发自动修复与刷新！
    返回 (is_all_ready, ready_count, total_valid_rows)
    """
    wb_val = openpyxl.load_workbook(excel_path, data_only=True)
    if sheet_name not in wb_val.sheetnames:
        wb_val.close()
        return True, 0, 0

    ws = wb_val[sheet_name]

    # 若存在 Sheet1，检查是否发生过插入/删除行导致的错位或 #REF!
    if "Sheet1" in wb_val.sheetnames:
        ws1 = wb_val["Sheet1"]
        max_check = max(ws1.max_row, ws.max_row)
        for r in range(2, min(max_check + 1, 300)):
            p1 = ws1.cell(r, 3).value
            p2 = ws.cell(r, 2).value
            s1 = "" if _is_empty_or_zero(p1) else str(p1).strip()
            s2 = "" if _is_empty_or_zero(p2) else str(p2).strip()
            if s1 in ("公式行", "不填不填", "产品"):
                s1 = ""
            if s2 in ("公式行", "不填不填", "产品"):
                s2 = ""
            if s1 != s2:
                wb_val.close()
                return False, 0, 1
            y_val = ws.cell(r, 25).value
            if isinstance(y_val, str) and "#REF!" in y_val:
                wb_val.close()
                return False, 0, 1

    total = 0
    ready = 0
    for r in range(2, ws.max_row + 1):
        prod = ws.cell(r, 2).value
        direction = ws.cell(r, 3).value
        code = ws.cell(r, 5).value
        amt = ws.cell(r, 6).value
        if _is_empty_or_zero(prod):
            continue
        p_str = str(prod).strip()
        if p_str in ("公式行", "不填不填", "产品"):
            continue
        if _is_empty_or_zero(direction) and _is_empty_or_zero(code) and _is_empty_or_zero(amt):
            continue

        total += 1
        short_name = ws.cell(r, 17).value   # Q列 债券简称
        maturity = ws.cell(r, 18).value     # R列 到期日
        remain = ws.cell(r, 19).value       # S列 剩余天数
        if (
            not _is_cell_pending_or_error(short_name)
            and not _is_cell_pending_or_error(maturity)
            and not _is_cell_pending_or_error(remain)
        ):
            ready += 1

    wb_val.close()
    return (total > 0 and ready == total) or (total == 0), ready, total


def _find_ifind_addon_files() -> Tuple[List[str], List[str]]:
    """搜索本机常见的同花顺 iFinD Excel 插件文件（.xll 与 .xla/.xlam）"""
    xll_list: List[str] = []
    xla_list: List[str] = []

    candidate_dirs = [
        r"D:\iFinD",
        r"C:\iFinD",
        r"E:\iFinD",
        r"C:\Program Files\iFinD",
        r"C:\Program Files (x86)\iFinD",
        r"D:\Program Files\iFinD",
        r"D:\THS",
        r"C:\THS",
    ]

    for base in candidate_dirs:
        if not os.path.isdir(base):
            continue
        for fname in ("iFinDAddin.xll", "iFinDAddin64.xll", "ThsAddin.xll"):
            p = os.path.join(base, fname)
            if os.path.isfile(p) and p not in xll_list:
                xll_list.append(p)
        for fname in ("ThsFunc.xla", "ThsFunc.xlam", "iFinD.xla"):
            p = os.path.join(base, fname)
            if os.path.isfile(p) and p not in xla_list:
                xla_list.append(p)

    return xll_list, xla_list


def _load_ifind_plugins(excel, log_fn: Callable[[str], None]):
    """在 COM 启动的 Excel 实例中加载 iFinD 加载项（XLL + XLA + COM AddIns）"""
    # 1. 激活已注册的 Excel AddIns 中包含 iFinD / Ths 的加载项
    try:
        for addin in excel.AddIns:
            name = str(getattr(addin, "Name", "") or "").lower()
            if "ifind" in name or "ths" in name:
                if not addin.Installed:
                    addin.Installed = True
                log_fn(f"已确认加载项：{addin.Name}")
    except Exception:
        pass

    # 2. 激活 COM AddIns 中包含 iFinD / Ths 的插件
    try:
        for c_addin in excel.COMAddIns:
            desc = str(getattr(c_addin, "Description", "") or "").lower()
            prog = str(getattr(c_addin, "ProgId", "") or "").lower()
            if "ifind" in desc or "ifind" in prog or "ths" in desc or "ths" in prog:
                if not c_addin.Connect:
                    c_addin.Connect = True
                log_fn(f"已连接 COM 插件：{c_addin.Description or c_addin.ProgId}")
    except Exception:
        pass

    # 3. 显式注册本机 XLL 和打开 XLA
    xll_list, xla_list = _find_ifind_addon_files()
    for xll in xll_list:
        try:
            ok = excel.RegisterXLL(xll)
            log_fn(f"加载 XLL：{xll}（{'成功' if ok else '已跳过'}）")
        except Exception as e:
            log_fn(f"加载 XLL 失败（{xll}）：{e}")

    for xla in xla_list:
        try:
            excel.Workbooks.Open(xla, 0, True)
            log_fn(f"加载 XLA：{xla}")
        except Exception as e:
            log_fn(f"加载 XLA 失败（{xla}）：{e}")


def refresh_excel_with_ifind(
    excel_path: str,
    sheet_name: str = "原数据",
    timeout_sec: int = 60,
    progress_cb: Optional[Callable[[str], None]] = None,
    cancel_event=None,
) -> Tuple[str, bool, str]:
    """
    通过本机 Excel + iFinD 插件打开工作簿并等待全部有效行计算完毕。
    支持通过 cancel_event 随时安全中断并干净关闭后台 Excel。
    返回 (refreshed_file_path, all_ready, summary_message)
    """
    def emit(msg: str):
        if progress_cb:
            progress_cb(msg)

    def is_cancelled() -> bool:
        return cancel_event is not None and cancel_event.is_set()

    if is_cancelled():
        return excel_path, False, "已取消"

    # 先快速预检：如果缓存里已经全部算好且无任何报错，直接秒过！
    is_ready, ready_cnt, total_cnt = check_cached_data_ready(excel_path, sheet_name=sheet_name)
    if is_ready:
        emit(f"预检通过：【{sheet_name}】全部 {total_cnt} 条有效交易已有完整 iFinD 计算结果，无需等待刷新。")
        return excel_path, True, f"缓存已就绪（{ready_cnt}/{total_cnt}）"

    emit(f"检测到【{sheet_name}】有 {total_cnt - ready_cnt}/{total_cnt} 条尚未完成 iFinD 计算，正在自动启动 Excel 加载 iFinD 插件并刷新...")

    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return excel_path, False, "未安装 pywin32，无法自动调用 Excel 刷新 iFinD。"

    # 拷贝到临时目录刷新，彻底规避用户正在打开原文件导致的占用冲突
    tmp_dir = tempfile.mkdtemp(prefix="ririying_ifind_")
    tmp_file = os.path.join(tmp_dir, os.path.basename(excel_path))
    shutil.copy2(excel_path, tmp_file)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AskToUpdateLinks = False
        excel.ScreenUpdating = False

        _load_ifind_plugins(excel, emit)

        # Open(Filename, UpdateLinks=0)
        wb = excel.Workbooks.Open(tmp_file, 0, False)
        excel.Calculation = -4105  # xlCalculationAutomatic

        if sheet_name not in [s.Name for s in wb.Sheets]:
            return excel_path, False, f"工作簿中不存在【{sheet_name}】Sheet。"

        ws = wb.Sheets(sheet_name)

        # 防错行自动修复：若存在 Sheet1，强制将【原数据】A/B/C/D/E/F/G/Y 列校准为与 Sheet1 逐行严格对齐的 INDEX 公式，
        # 彻底杜绝在 Sheet1 插入/删除行导致的重复引用、漏行或 #REF!
        if "Sheet1" in [s.Name for s in wb.Sheets]:
            ws1 = wb.Sheets("Sheet1")
            s1_rows = max(int(ws1.UsedRange.Rows.Count) + 5, 120)
            s1_rows = min(s1_rows, 500)
            emit(f"正在校准【原数据】与【Sheet1】逐行引用（第 2~{s1_rows} 行），防止插删行错位...")
            ws.Cells(1, 1).Value = "日期"
            ws.Cells(1, 4).Value = "要素"
            ws.Cells(1, 25).Value = "清算速度"
            # 若 Sheet1 行数超过原公式区（原表仅到120行），先向下填充 H:W 的 iFinD 公式
            if s1_rows > 120:
                ws.Range("H120:W120").Copy(ws.Range(f"H121:W{s1_rows}"))
            ws.Range(f"A2:A{s1_rows}").Formula = '=IF(INDEX(Sheet1!$A:$A,ROW())="","",INDEX(Sheet1!$A:$A,ROW()))'
            ws.Range(f"B2:B{s1_rows}").Formula = '=IF(INDEX(Sheet1!$C:$C,ROW())="","",INDEX(Sheet1!$C:$C,ROW()))'
            ws.Range(f"C2:C{s1_rows}").Formula = '=IF(INDEX(Sheet1!$D:$D,ROW())="","",INDEX(Sheet1!$D:$D,ROW()))'
            ws.Range(f"D2:D{s1_rows}").Formula = '=IF(INDEX(Sheet1!$E:$E,ROW())="","",INDEX(Sheet1!$E:$E,ROW()))'
            ws.Range(f"E2:E{s1_rows}").Formula = '=IF(INDEX(Sheet1!$J:$J,ROW())="","",INDEX(Sheet1!$J:$J,ROW()))'
            ws.Range(f"F2:F{s1_rows}").Formula = '=IF(INDEX(Sheet1!$K:$K,ROW())="","",INDEX(Sheet1!$K:$K,ROW()))'
            ws.Range(f"G2:G{s1_rows}").Formula = '=IF(INDEX(Sheet1!$L:$L,ROW())="","",INDEX(Sheet1!$L:$L,ROW()))'
            ws.Range(f"Y2:Y{s1_rows}").Formula = '=IF(INDEX(Sheet1!$N:$N,ROW())="","",INDEX(Sheet1!$N:$N,ROW()))'
            ws.Range("X2").Formula = "=R2-TODAY()"
            ws.Range(f"A2:A{s1_rows}").NumberFormat = 'm"月"d"日";@'
            try:
                excel.Calculate()
            except Exception:
                pass

        # 收集所有有效行号
        valid_rows: List[int] = []
        used_rows = min(max(ws.UsedRange.Rows.Count + 5, 120), 500)
        for r in range(2, used_rows + 1):
            prod = ws.Cells(r, 2).Value
            direction = ws.Cells(r, 3).Value
            code = ws.Cells(r, 5).Value
            amt = ws.Cells(r, 6).Value
            if _is_empty_or_zero(prod):
                continue
            p_str = str(prod).strip()
            if p_str in ("公式行", "不填不填", "产品"):
                continue
            if _is_empty_or_zero(direction) and _is_empty_or_zero(code) and _is_empty_or_zero(amt):
                continue
            valid_rows.append(r)

        if not valid_rows:
            wb.Close(False)
            return excel_path, True, "无有效交易行"

        emit(f"已打开工作簿，共识别 {len(valid_rows)} 条有效交易，正在触发 iFinD 全面重算...")
        try:
            wb.RefreshAll()
        except Exception:
            pass
        try:
            excel.CalculateFullRebuild()
        except Exception:
            try:
                excel.Calculate()
            except Exception:
                pass

        # 轮询检测直到所有有效行的 Q(简称)、R(到期日)、S(剩余天数) 全部算出
        start_ts = time.time()
        last_ready = -1
        all_ready = False
        last_recalc_ts = start_ts

        while time.time() - start_ts < timeout_sec:
            if is_cancelled():
                emit("收到取消指令，正在安全关闭后台 Excel...")
                return excel_path, False, "已取消"

            pythoncom.PumpWaitingMessages()
            done = 0
            for r in valid_rows:
                if is_cancelled():
                    emit("收到取消指令，正在安全关闭后台 Excel...")
                    return excel_path, False, "已取消"
                q_val = ws.Cells(r, 17).Value
                r_val = ws.Cells(r, 18).Value
                s_val = ws.Cells(r, 19).Value
                if (
                    not _is_cell_pending_or_error(q_val)
                    and not _is_cell_pending_or_error(r_val)
                    and not _is_cell_pending_or_error(s_val)
                ):
                    done += 1

            elapsed = int(time.time() - start_ts)
            if done != last_ready:
                emit(f"[iFinD 计算进度] {done} / {len(valid_rows)} 条已完成（已耗时 {elapsed} 秒）...")
                last_ready = done

            if done == len(valid_rows):
                all_ready = True
                for _ in range(4):
                    if is_cancelled():
                        return excel_path, False, "已取消"
                    time.sleep(0.25)
                try:
                    excel.Calculate()
                except Exception:
                    pass
                break

            if time.time() - last_recalc_ts >= 4.0:
                try:
                    excel.Calculate()
                except Exception:
                    pass
                last_recalc_ts = time.time()

            # 分片 sleep，保证点击【取消】后 0.25 秒内立即响应
            for _ in range(4):
                if is_cancelled():
                    emit("收到取消指令，正在安全关闭后台 Excel...")
                    return excel_path, False, "已取消"
                time.sleep(0.25)

        if is_cancelled():
            return excel_path, False, "已取消"

        wb.Save()
        wb.Close(False)
        wb = None

        # 如果原文件未被锁，顺手把刷新后的缓存也同步回原文件
        try:
            shutil.copy2(tmp_file, excel_path)
            target_to_read = excel_path
        except Exception:
            target_to_read = tmp_file

        if all_ready:
            msg = f"iFinD 刷新完毕！全部 {len(valid_rows)} 条数据已计算完成。"
            emit(msg)
            return target_to_read, True, msg
        else:
            msg = (
                f"等待 {timeout_sec} 秒后，仍有 {len(valid_rows) - last_ready}/{len(valid_rows)} 条未刷出 iFinD 数据。"
                f"请确认本机同花顺 iFinD 客户端已登录在线！"
            )
            emit(msg)
            return target_to_read, False, msg

    except Exception as e:
        emit(f"自动调用 Excel 刷新 iFinD 失败：{e}")
        return excel_path, False, f"自动刷新异常：{e}"
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
