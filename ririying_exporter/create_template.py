"""
生成配套的【每日数据录入模板.xlsx】v2.1
- Sheet 1【Sheet1】：列位 A~N、格式、列宽 100% 向用户每日提供的腾讯文档表格靠齐！
  每天直接把 T日 + T+1日 全部数据一整块贴入 Sheet1 的 A2 起即可。
  （N列为清算速度，只填银行间 T+1 即可，没填默认 T+0）
- Sheet 2【原数据】：全自动引用 Sheet1 + 预置 300 行 iFinD 自动计算公式
- Sheet 3【填写说明】：简明操作指南
"""
from __future__ import annotations

import os
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def create_input_template(output_path: str, max_formula_rows: int = 300) -> str:
    wb = openpyxl.Workbook()

    font_header = Font(name="微软雅黑", size=10, bold=True, color="000000")
    font_data = Font(name="宋体", size=10)
    fill_paste = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_auto = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    thin = Side(style="thin", color="BFBFBF")
    border_thin = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_center = Alignment(horizontal="center", vertical="center")

    # ==================== Sheet 1: Sheet1（100% 对齐腾讯文档 A~N 列） ====================
    ws_paste = wb.active
    ws_paste.title = "Sheet1"

    paste_headers = {
        1: "日期",
        2: "交易员",
        3: "产品",
        4: "交易方向",
        5: "要素",
        6: "复核",
        7: "结算金额",
        8: "",
        9: "要素已更新",
        10: "代码",
        11: "票面金额",
        12: "收益率",
        13: "净价",
        14: "清算速度",
    }

    ws_paste.row_dimensions[1].height = 24
    for col_idx, title in paste_headers.items():
        c = ws_paste.cell(1, col_idx, title)
        c.font = font_header
        c.alignment = align_center
        c.border = border_thin
        c.fill = fill_paste

    for r in range(2, max_formula_rows + 2):
        ws_paste.row_dimensions[r].height = 19
        ws_paste.cell(r, 1).number_format = 'm"月"d"日";@'
        ws_paste.cell(r, 7).number_format = '#,##0.00'
        ws_paste.cell(r, 10).number_format = "@"  # 代码列设文本，防前导零丢失
        for col_idx in range(1, 15):
            c = ws_paste.cell(r, col_idx)
            c.font = font_data
            c.border = border_thin
            if col_idx in (1, 2, 4, 14):
                c.alignment = align_center

    paste_widths = {
        1: 11, 2: 9, 3: 18, 4: 9, 5: 46, 6: 8, 7: 15,
        8: 4, 9: 11, 10: 15, 11: 11, 12: 12, 13: 10, 14: 10,
    }
    for col_idx, w in paste_widths.items():
        ws_paste.column_dimensions[get_column_letter(col_idx)].width = w

    ws_paste.freeze_panes = "A2"
    ws_paste.sheet_view.zoomScale = 100
    ws_paste.sheet_view.topLeftCell = "A1"

    # ==================== Sheet 2: 原数据（全自动引用 Sheet1 + iFinD 公式） ====================
    ws = wb.create_sheet("原数据")

    headers = {
        1: "日期",
        2: "产品",
        3: "方向",
        4: "要素",
        5: "代码",
        6: "金额",
        7: "收益率",
        8: "备注",
        9: "上市地点",
        10: "债券代码",
        11: "金额(映射)",
        12: "收益率(映射)",
        13: "备注(映射)",
        14: "账户",
        15: "债券类型",
        16: "评级",
        17: "债券简称",
        18: "到期日",
        19: "剩余天数",
        20: "剩余年数(显)",
        21: "剩余年数(原)",
        22: "剩余日数(原)",
        23: "剩余日数(显)",
        24: "清算速度",
    }

    ws.row_dimensions[1].height = 24
    for col_idx, title in headers.items():
        cell = ws.cell(1, col_idx, title)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = border_thin
        cell.fill = fill_auto

    for r in range(2, max_formula_rows + 2):
        ws.row_dimensions[r].height = 19

        # 引用 Sheet1 对应列
        ws.cell(r, 1, f'=IF(Sheet1!A{r}="","",Sheet1!A{r})')
        ws.cell(r, 1).number_format = 'm"月"d"日";@'
        ws.cell(r, 2, f'=IF(Sheet1!C{r}="","",TRIM(Sheet1!C{r}))')
        ws.cell(r, 3, f'=IF(Sheet1!D{r}="","",TRIM(Sheet1!D{r}))')
        ws.cell(r, 4, f'=IF(Sheet1!E{r}="","",Sheet1!E{r})')
        ws.cell(r, 5, f'=IF(Sheet1!J{r}="","",TRIM(Sheet1!J{r}))')
        ws.cell(r, 5).number_format = "@"
        ws.cell(r, 6, f'=IF(Sheet1!K{r}="","",Sheet1!K{r})')
        ws.cell(r, 7, f'=IF(Sheet1!L{r}="","",Sheet1!L{r})')

        # H列：备注
        ws.cell(
            r,
            8,
            f'=IF($C{r}="","",IF($C{r}="卖出","二级卖出",IF($C{r}="买入","二级买入",'
            f'IF(OR($C{r}="分销",$C{r}="分销示例",$C{r}="缴款"),"一级买入",$C{r}))))',
        )

        # I列：上市地点（iFinD）
        ws.cell(r, 9, f'=IF($E{r}="","",thsiFinD("ths_listed_exchange_bond",$E{r}))')

        # J列：债券代码（补后缀 .IB/.SH/.SZ）
        ws.cell(
            r,
            10,
            f'=IF($E{r}="","",IF(OR(RIGHT($E{r},3)=".IB",RIGHT($E{r},3)=".SH",RIGHT($E{r},3)=".SZ"),'
            f'$E{r},$E{r}&IF($I{r}="银行间债券市场",".IB",IF($I{r}="上交所",".SH",IF($I{r}="深交所",".SZ","")))))',
        )
        ws.cell(r, 10).number_format = "@"

        # K/L/M/N 列
        ws.cell(r, 11, f'=IF($F{r}="","",$F{r})')
        ws.cell(r, 12, f'=IF($G{r}="","",$G{r})')
        ws.cell(r, 13, f'=IF($H{r}="","",$H{r})')
        ws.cell(r, 14, f'=IF($B{r}="","",TRIM($B{r}))')

        # O/P/Q/R 列（iFinD）
        ws.cell(r, 15, f'=IF($J{r}="","",thsiFinD("ths_ths_bond_second_type_bond",$J{r}))')
        ws.cell(r, 16, f'=IF($J{r}="","",thsiFinD("ths_subject_rating_primary_rating_agency_bond",$J{r}))')
        ws.cell(r, 17, f'=IF($J{r}="","",thsiFinD("ths_bond_short_name_bond",$J{r}))')
        ws.cell(
            r,
            18,
            f'=IF($J{r}="","",IFERROR(DATEVALUE(thsiFinD("ths_maturity_date_bond",$J{r})),'
            f'thsiFinD("ths_maturity_date_bond",$J{r})))',
        )
        ws.cell(r, 18).number_format = "yyyy-mm-dd"

        # S/T/U/V/W 列（剩余天数/年数）
        ws.cell(r, 19, f'=IF($J{r}="","",IF(VALUE($V{r})>365,$T{r},$W{r}))')
        ws.cell(
            r,
            20,
            f'=IF($U{r}="","",IF(ISNUMBER(FIND("+",$U{r})),SUBSTITUTE($U{r},"+","Y+")&"Y",$U{r}&"Y"))',
        )
        ws.cell(r, 21, f'=IF($J{r}="","",thsiFinD("ths_special_remain_duration_bond",$J{r}))')
        ws.cell(
            r,
            22,
            f'=IF($J{r}="","",IFERROR(VALUE(thsiFinD("ths_surplus_term_d_bond",$J{r})),$R{r}-TODAY()))',
        )
        ws.cell(
            r,
            23,
            f'=IF($V{r}="","",IF(ISNUMBER(FIND("+",$V{r})),SUBSTITUTE($V{r},"+","D+")&"D",$V{r}&"D"))',
        )

        # X列（第24列）：清算速度（没填默认 T+0）
        ws.cell(r, 24, f'=IF(Sheet1!N{r}="","",TRIM(Sheet1!N{r}))')

        for col_idx in range(1, 25):
            c = ws.cell(r, col_idx)
            c.font = font_data
            c.border = border_thin
            if col_idx in (1, 3, 6, 7, 8, 16, 18, 19, 24):
                c.alignment = align_center

    col_widths = {
        1: 11, 2: 18, 3: 10, 4: 26, 5: 15, 6: 11, 7: 12,
        8: 11, 9: 16, 10: 15, 11: 11, 12: 12, 13: 11, 14: 18,
        15: 15, 16: 8, 17: 22, 18: 13, 19: 14, 20: 14, 21: 12, 22: 12, 23: 12, 24: 10,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for hide_col in ("K", "L", "M", "T", "U", "V", "W"):
        ws.column_dimensions[hide_col].hidden = True

    ws.freeze_panes = "A2"
    ws.sheet_view.zoomScale = 100
    ws.sheet_view.topLeftCell = "A1"

    # ==================== Sheet 3: 填写说明 ====================
    ws_help = wb.create_sheet("填写说明")
    help_lines = [
        ("日日盈委外汇总表 · 每日数据录入模板（与腾讯文档 A~N 列完全对齐）", True),
        ("", False),
        ("1. 无需人工筛选！直接从腾讯文档把 T日 和 T+1日 的全部交易行（A列日期 到 N列清算速度一整块），", False),
        ("   复制粘贴到【Sheet1】的 A2 单元格即可。", False),
        ("   - A列日期：同日下方留空会自动继承上方日期，12月28日在上/12月25日在下均可自动识别。", False),
        ("   - N列清算速度：只填银行间 T+1（如 +1 / T+1），没填的交易程序一律默认按 T+0 处理。", False),
        ("", False),
        ("2. 切到【原数据】Sheet 确认装有 iFinD 插件的 Excel 已刷新出简称、到期日、剩余天数、债券类型、评级，按 Ctrl+S 保存。", False),
        ("   （请勿删除【原数据】里的绿色公式列！）", False),
        ("", False),
        ("3. 打开【日日盈委外汇总表自动生成工具.exe】（或直接把本 Excel 拖到 EXE 图标上）：", False),
        ("   - 确认【T日（当日）】与【T+1日（目标工作日）】（周五自动推算下周一，遇节假日可手改）。", False),
        ("   - 点击【一键生成 T+1 汇总表】，自动筛选 T+1 头寸、清除户名前后空格并输出一个个 T+1 子表！", False),
        ("", False),
        ("4. 次日复用：只需选中【Sheet1】的 A2:N301 按 Delete 清空旧数据，贴入新一天数据即可。", False),
    ]
    for idx, (text, is_bold) in enumerate(help_lines, start=1):
        c = ws_help.cell(idx, 1, text)
        c.font = Font(name="微软雅黑", size=12 if is_bold else 10, bold=is_bold, color="1A365D" if is_bold else "222222")
        ws_help.row_dimensions[idx].height = 24 if is_bold else 20
    ws_help.column_dimensions["A"].width = 98
    ws_help.sheet_view.zoomScale = 100

    wb.save(output_path)
    wb.close()
    return output_path


if __name__ == "__main__":
    proj = os.path.dirname(os.path.abspath(__file__))
    out_pkg = os.path.join(proj, "release", "日日盈委外汇总表自动生成工具_v2.1_绿色包", "每日数据录入模板.xlsx")
    os.makedirs(os.path.dirname(out_pkg), exist_ok=True)
    create_input_template(out_pkg)
    print(f"Created template: {out_pkg}")
