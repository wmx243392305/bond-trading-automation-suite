"""
日日盈委外汇总表自动化导出核心引擎 v2.0
新增：
- 支持直接粘贴包含 T日 和 T+1日 全部交易记录，自动筛选出 T+1 头寸：
  * T日（当日）：银行存单分销、T+1 债券买入/卖出
  * T+1日（目标日）：T+0 债券买入/卖出、非存单（信用债等）分销/缴款
  * 自动排除：T日 T+0 买卖、T日非存单分销/缴款、T+1日存单分销（属T+2）、T+1日 T+1 买卖（属T+2）
- 彻底清除户名前后半角/全角/不可见空格
- 支持自定义 T日 与 T+1日（自动推算下一个工作日，如周五→下周一，节假日可手改）
"""
from __future__ import annotations

import datetime
import os
import re
from collections import OrderedDict
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from rules_config import DispatchRule, load_rules, match_product

EXCEL_ERROR_TOKENS = {
    "#N/A", "#NAME?", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NULL!", "Err:502", "Err:509"
}

DIRECTION_TO_REMARK = {
    "卖出": "二级卖出",
    "买入": "二级买入",
    "分销示例": "一级买入",
    "分销": "一级买入",
    "缴款": "一级买入",
}

EXCHANGE_TO_SUFFIX = {
    "银行间债券市场": ".IB",
    "上交所": ".SH",
    "深交所": ".SZ",
}

SECTION_ORDER = ["NORMAL", "AA+", "ABS", "ABN"]


@dataclass
class TradeRow:
    row_num: int
    trade_date: Optional[datetime.date]  # 交易日期（用于 T / T+1 头寸筛选）
    product: str                         # 账户/产品（已彻底去前后空格）
    direction: str                       # 原始方向
    element_text: str                    # 要素文本（用于辅助识别清算速度/存单）
    settle_speed: Optional[int]          # 清算速度：0 表示 T+0，1 表示 T+1，None 表示未知
    bond_code: str                       # 含后缀债券代码
    short_name: str                      # 债券简称
    maturity_date: Any                   # datetime.date / str
    remain_days: str                     # 剩余天数（如 31D 或 0.6575Y+5Y）
    amount: Decimal                      # 金额（万元）
    yield_raw: Any                       # 收益率原值（用于展示）
    yield_key: str                       # 收益率标准化键（用于合并去重）
    remark: str                          # 备注（一级买入 / 二级买入 / 二级卖出）
    bond_type: str                       # 债券类型（iFinD O列）
    rating: str                          # 评级（iFinD P列）
    section: str                         # NORMAL / AA+ / ABS / ABN
    is_cd: bool = False                  # 是否银行同业存单


@dataclass
class FilteredOutRow:
    row: TradeRow
    reason: str


@dataclass
class ExportFileSummary:
    target_sheet: str
    file_name: str
    file_path: str
    has_yield: bool
    raw_count: int
    merged_count: int
    total_amount: Decimal
    section_counts: Dict[str, int] = field(default_factory=dict)


@dataclass
class ExportReport:
    source_file: str
    output_dir: str
    date_prefix: str
    t_date: Optional[datetime.date] = None
    t1_date: Optional[datetime.date] = None
    filter_enabled: bool = True
    total_read_rows: int = 0
    total_read_amount: Decimal = Decimal("0")
    total_raw_rows: int = 0          # 筛选后进入 T+1 头寸的有效笔数
    total_raw_amount: Decimal = Decimal("0")
    filtered_out_rows: List[FilteredOutRow] = field(default_factory=list)
    filtered_out_amount: Decimal = Decimal("0")
    total_output_rows: int = 0
    total_output_amount: Decimal = Decimal("0")
    unmatched_rows: List[TradeRow] = field(default_factory=list)
    unmatched_amount: Decimal = Decimal("0")
    warnings: List[str] = field(default_factory=list)
    generated_files: List[ExportFileSummary] = field(default_factory=list)

    @property
    def amount_balanced(self) -> bool:
        return self.total_raw_amount == (self.total_output_amount + self.unmatched_amount)


def _clean_text(val: Any) -> str:
    """彻底清除前后半角空格、全角空格(\u3000)、不间断空格(\u00a0)与控制空白"""
    if val is None:
        return ""
    s = str(val).replace("\u3000", " ").replace("\u00a0", " ")
    return s.strip()


def _is_empty_or_zero(val: Any) -> bool:
    if val is None:
        return True
    if isinstance(val, (int, float)) and val == 0:
        return True
    s = _clean_text(val)
    return s == "" or s == "0"


def _is_excel_error(val: Any) -> bool:
    if val is None:
        return False
    s = _clean_text(val)
    return s in EXCEL_ERROR_TOKENS or s.startswith("Err:")


def _to_decimal(val: Any) -> Optional[Decimal]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val
    if isinstance(val, (int, float)):
        return Decimal(str(val))
    s = _clean_text(val).replace(",", "")
    if not s:
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def _normalize_yield(val: Any) -> Tuple[Any, str]:
    """返回 (展示值, 合并用标准键)"""
    if val is None:
        return "", ""
    if isinstance(val, (int, float, Decimal)) and not isinstance(val, bool):
        d = Decimal(str(val))
        display_val: Any = int(d) if d == d.to_integral_value() else float(d)
        return display_val, f"{d:.4f}"
    s = _clean_text(val)
    if not s:
        return "", ""
    try:
        d = Decimal(s)
        display_val = int(d) if d == d.to_integral_value() else float(d)
        return display_val, f"{d:.4f}"
    except InvalidOperation:
        return s, s


def parse_user_date(val: Any, ref_date: Optional[datetime.date] = None) -> Optional[datetime.date]:
    """
    将多种日期格式解析为 datetime.date：
    - datetime.date / datetime.datetime
    - Excel 序列号
    - YYYY-MM-DD / YYYY/MM/DD / YYYY.MM.DD / YYYY年M月D日
    - M月D日 / M月D号 / M.D / M/D / M-D（自动结合 ref_date 推断年份，支持跨年）
    """
    if val is None or _is_excel_error(val):
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, (int, float)):
        if 20000 <= val <= 100000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(val)))
        return None

    s = _clean_text(val)
    if not s or s == "0":
        return None

    # 带年份格式
    m_full = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", s)
    if m_full:
        try:
            return datetime.date(int(m_full.group(1)), int(m_full.group(2)), int(m_full.group(3)))
        except ValueError:
            return None

    # 仅月日格式（如 12月25日、12.25、12/25）
    m_md = re.search(r"(\d{1,2})\s*(?:月|[./-])\s*(\d{1,2})\s*[日号]?", s)
    if m_md:
        month, day = int(m_md.group(1)), int(m_md.group(2))
        ref = ref_date or datetime.date.today()
        # 跨年自动判断：例如 ref=12月31日 而日期为 1月4日 -> 下一年；ref=1月2日 而日期为 12月31日 -> 上一年
        candidates = []
        for yr in (ref.year - 1, ref.year, ref.year + 1):
            try:
                cand = datetime.date(yr, month, day)
                candidates.append((abs((cand - ref).days), cand))
            except ValueError:
                continue
        if candidates:
            candidates.sort(key=lambda x: x[0])
            return candidates[0][1]
    return None


def _parse_maturity_date(val: Any) -> Any:
    if val is None or _is_excel_error(val):
        return ""
    d = parse_user_date(val)
    if d is not None:
        return d
    s = _clean_text(val)
    return "" if (not s or s == "0") else s


def _parse_settle_speed(speed_val: Any, element_text: str) -> int:
    """
    识别清算速度：返回 0 (T+0) 或 1 (T+1)。
    规则：
    1. 优先读 N 列【清算速度】（+1 / T+1 / 1 -> 1；+0 / T+0 / 0 -> 0）
    2. 若 N 列为空，则从 E 列【要素】文本中检查是否明确写了 +1 / T+1（如 12.25+1）
    3. 均未填时，一律默认返回 0（T+0）
    """
    if speed_val is not None and not _is_excel_error(speed_val):
        if isinstance(speed_val, (int, float)) and not isinstance(speed_val, bool):
            iv = int(round(speed_val))
            if iv in (0, 1):
                return iv
        s = _clean_text(speed_val).upper()
        if s:
            if s in ("0", "+0", "T+0", "T0"):
                return 0
            if s in ("1", "+1", "T+1", "T1"):
                return 1
            m = re.search(r"(?:T\s*)?\+\s*([01])", s)
            if m:
                return int(m.group(1))

    elem = _clean_text(element_text)
    if elem:
        m = re.search(r"(?i)(?:T|\d{1,2}[./月-]\d{1,2})\s*\+\s*([01])(?![YDM\d])", elem)
        if m:
            return int(m.group(1))
        m2 = re.search(r"(?<!\S)\+([01])(?!\S)", elem)
        if m2:
            return int(m2.group(1))

    # 未填清算速度一律默认 T+0
    return 0


def _is_cd_bond(bond_type: str, short_name: str, element_text: str) -> bool:
    """判断是否为银行同业存单（CD）"""
    if "同业存单" in (bond_type or "") or "存单" in (bond_type or ""):
        return True
    sn = (short_name or "").upper()
    if "CD" in sn or "存单" in sn:
        return True
    el = (element_text or "").upper()
    if re.search(r"CD\d+", el) or "同业存单" in el or "存单" in el:
        return True
    return False


def _normalize_bond_code(raw_code: Any, full_code: Any, exchange: Any) -> str:
    if full_code is not None and not _is_empty_or_zero(full_code) and not _is_excel_error(full_code):
        return _clean_text(full_code)
    if raw_code is None or _is_empty_or_zero(raw_code):
        return ""
    code = _clean_text(raw_code)
    upper = code.upper()
    if upper.endswith(".IB") or upper.endswith(".SH") or upper.endswith(".SZ"):
        return code
    ex = _clean_text(exchange)
    suffix = EXCHANGE_TO_SUFFIX.get(ex, "")
    return f"{code}{suffix}"


def _classify_section(bond_type: str, rating: str) -> Tuple[str, Optional[str]]:
    bt = _clean_text(bond_type)
    rt = _clean_text(rating).upper()

    is_abs = "资产支持证券" in bt
    is_abn = "资产支持票据" in bt
    is_aa_plus = "AA+" in rt

    warn = None
    if is_abs:
        if is_aa_plus:
            warn = "同时命中 ABS 与 AA+，已归入 ABS 分区（避免重复统计）"
        return "ABS", warn
    if is_abn:
        if is_aa_plus:
            warn = "同时命中 ABN 与 AA+，已归入 ABN 分区（避免重复统计）"
        return "ABN", warn
    if is_aa_plus:
        return "AA+", None
    return "NORMAL", None


def _clean_decimal_for_excel(d: Decimal) -> Any:
    if d == d.to_integral_value():
        return int(d)
    return float(d)


def next_workday(d: Optional[datetime.date] = None) -> datetime.date:
    """推算下一个工作日：周五→下周一，周六→下周一，其余→次日"""
    base = d or datetime.date.today()
    wd = base.weekday()
    if wd == 4:
        return base + datetime.timedelta(days=3)
    if wd == 5:
        return base + datetime.timedelta(days=2)
    return base + datetime.timedelta(days=1)


def format_date_prefix(d: datetime.date) -> str:
    """如 2026-12-28 -> '12.28'"""
    return f"{d.month}.{d.day}"


def format_parent_folder_name(d: datetime.date) -> str:
    """母文件夹命名，如 '2026.12.28日日盈示例委外汇总表'"""
    return f"{d.year}.{d.month}.{d.day}日日盈示例委外汇总表"


def default_t_plus_1_prefix(today: Optional[datetime.date] = None) -> str:
    return format_date_prefix(next_workday(today))


def read_raw_data(
    excel_path: str,
    sheet_name: str = "原数据",
    ref_date: Optional[datetime.date] = None,
) -> Tuple[List[TradeRow], List[str], bool]:
    """
    从主工作簿的【原数据】Sheet 读取所有有效交易记录。
    返回 (rows, warnings, has_date_info)
    支持：
    - 新版《每日数据录入模板.xlsx》（A列为日期，D列为要素，X列/第24列为清算速度）
    - 旧版总表（无日期列，兼容直接导出）
    """
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"找不到输入文件：{excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    if sheet_name not in wb.sheetnames:
        available = "、".join(wb.sheetnames)
        wb.close()
        raise ValueError(f"工作簿中未找到【{sheet_name}】Sheet（当前包含：{available}）")

    ws = wb[sheet_name]
    rows: List[TradeRow] = []
    warnings: List[str] = []

    # 识别列头，确定日期列与清算速度列位置
    header_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        hv = _clean_text(ws.cell(1, c).value)
        if hv and hv not in header_map:
            header_map[hv] = c

    date_col = header_map.get("日期") or header_map.get("交易日期")
    speed_col = header_map.get("清算速度")
    has_date_info = False

    last_seen_date: Optional[datetime.date] = None
    max_row = ws.max_row

    for r in range(2, max_row + 1):
        # 先检查日期列（即便该行是分组日期标题行，也记录下来以便下方行继承）
        if date_col:
            d_val = ws.cell(r, date_col).value
            parsed_d = parse_user_date(d_val, ref_date=ref_date)
            if parsed_d is not None:
                last_seen_date = parsed_d
                has_date_info = True

        prod_raw = ws.cell(r, 2).value
        if _is_empty_or_zero(prod_raw):
            continue
        product = _clean_text(prod_raw)
        if product in ("公式行", "不填不填", "产品"):
            continue

        acct_raw = ws.cell(r, 14).value
        account = _clean_text(acct_raw) if not _is_empty_or_zero(acct_raw) else product

        direction = _clean_text(ws.cell(r, 3).value)
        element_text = _clean_text(ws.cell(r, 4).value)
        raw_code = ws.cell(r, 5).value
        amount_raw = ws.cell(r, 6).value

        # 跳过纯占位行（无方向/方向为0、无代码、无金额）
        if _is_empty_or_zero(direction) and _is_empty_or_zero(raw_code) and _is_empty_or_zero(amount_raw):
            continue
        yield_raw_val = ws.cell(r, 7).value
        remark_raw = ws.cell(r, 8).value
        exchange_raw = ws.cell(r, 9).value
        full_code_raw = ws.cell(r, 10).value
        bond_type_raw = ws.cell(r, 15).value
        rating_raw = ws.cell(r, 16).value
        short_name_raw = ws.cell(r, 17).value
        maturity_raw = ws.cell(r, 18).value
        remain_days_raw = ws.cell(r, 19).value
        speed_raw = ws.cell(r, speed_col).value if speed_col else None

        amount = _to_decimal(amount_raw)
        if amount is None:
            warnings.append(f"原数据第 {r} 行（{account}）：票面金额缺失或非数字（{amount_raw!r}），已按 0 处理。")
            amount = Decimal("0")

        if _is_empty_or_zero(remark_raw) or _is_excel_error(remark_raw):
            remark = DIRECTION_TO_REMARK.get(direction, direction)
            if not remark:
                warnings.append(f"原数据第 {r} 行（{account}）：交易方向/备注为空。")
        else:
            remark = _clean_text(remark_raw)

        bond_code = _normalize_bond_code(raw_code, full_code_raw, exchange_raw)
        if not bond_code:
            warnings.append(f"原数据第 {r} 行（{account}）：债券代码为空。")

        if _is_excel_error(short_name_raw) or _is_empty_or_zero(short_name_raw):
            warnings.append(
                f"原数据第 {r} 行（{account} / {bond_code}）：债券简称缺失或报错（{short_name_raw!r}），"
                f"请确认已在 Excel 中通过 iFinD 刷新并保存！"
            )
            short_name = "" if _is_empty_or_zero(short_name_raw) else _clean_text(short_name_raw)
        else:
            short_name = _clean_text(short_name_raw)

        if _is_excel_error(maturity_raw):
            warnings.append(
                f"原数据第 {r} 行（{account} / {bond_code}）：到期日计算报错（{maturity_raw!r}），请检查 iFinD 刷新。"
            )
        maturity_date = _parse_maturity_date(maturity_raw)

        if _is_excel_error(remain_days_raw):
            warnings.append(
                f"原数据第 {r} 行（{account} / {bond_code}）：剩余天数计算报错（{remain_days_raw!r}），请检查 iFinD 刷新。"
            )
            remain_days = ""
        else:
            remain_days = "" if _is_empty_or_zero(remain_days_raw) else _clean_text(remain_days_raw)

        # 兜底修正：若剩余天数为 0D / 0Y / 空，但到期日晚于基准日，则按到期日自动补算
        if (not remain_days or remain_days in ("0D", "0Y")) and isinstance(maturity_date, datetime.date):
            base_d = ref_date or datetime.date.today()
            diff_days = (maturity_date - base_d).days
            if diff_days > 365:
                remain_days = f"{diff_days / 365.0:.4f}Y"
            elif diff_days > 0:
                remain_days = f"{diff_days}D"

        bond_type = "" if (_is_empty_or_zero(bond_type_raw) or _is_excel_error(bond_type_raw)) else _clean_text(bond_type_raw)
        rating = "" if (_is_empty_or_zero(rating_raw) or _is_excel_error(rating_raw)) else _clean_text(rating_raw)

        section, sec_warn = _classify_section(bond_type, rating)
        if sec_warn:
            warnings.append(f"原数据第 {r} 行（{account} / {bond_code}）：{sec_warn}")

        y_display, y_key = _normalize_yield(yield_raw_val)
        settle_speed = _parse_settle_speed(speed_raw, element_text)
        is_cd = _is_cd_bond(bond_type, short_name, element_text)

        # 若该行本身有日期用该行日期，否则继承上方最近日期
        row_date = last_seen_date if date_col else None
        # 如果没有日期列但要素里有形如 12.25+0 的日期，可辅助识别（仅在未找到日期列时提示）

        rows.append(
            TradeRow(
                row_num=r,
                trade_date=row_date,
                product=account,
                direction=direction,
                element_text=element_text,
                settle_speed=settle_speed,
                bond_code=bond_code,
                short_name=short_name,
                maturity_date=maturity_date,
                remain_days=remain_days,
                amount=amount,
                yield_raw=y_display,
                yield_key=y_key,
                remark=remark,
                bond_type=bond_type,
                rating=rating,
                section=section,
                is_cd=is_cd,
            )
        )

    wb.close()
    return rows, warnings, has_date_info


def _is_primary_market(direction: str, remark: str) -> bool:
    return ("分销" in direction) or ("缴款" in direction) or (remark == "一级买入")


def _is_secondary_trade(direction: str, remark: str) -> bool:
    return (direction in ("买入", "卖出")) or (remark in ("二级买入", "二级卖出"))


def filter_t_plus_1_positions(
    rows: List[TradeRow],
    t_date: datetime.date,
    t1_date: datetime.date,
) -> Tuple[List[TradeRow], List[FilteredOutRow], List[str]]:
    """
    自动筛选属于【T+1 头寸表】的交易：
    1. T日（当日）：
       - 银行存单分销 -> 纳入 T+1 头寸
       - 其他债券分销/缴款 -> 排除（属 T日 头寸）
       - 买入/卖出 且 清算速度=T+1 -> 纳入 T+1 头寸
       - 买入/卖出 且 清算速度=T+0 -> 排除（属 T日 头寸）
    2. T+1日（目标头寸日）：
       - 买入/卖出 且 清算速度=T+0 -> 纳入 T+1 头寸
       - 买入/卖出 且 清算速度=T+1 -> 排除（属 T+2 头寸）
       - 银行存单分销 -> 排除（属 T+2 头寸）
       - 非存单（信用债等）分销/缴款 -> 纳入 T+1 头寸
    3. 其他日期 -> 排除
    """
    kept: List[TradeRow] = []
    filtered_out: List[FilteredOutRow] = []
    warnings: List[str] = []

    for row in rows:
        if row.trade_date is None:
            warnings.append(
                f"原数据第 {row.row_num} 行（{row.product} / {row.bond_code}）：缺少交易日期，无法判定属于 T日 还是 T+1日，已跳过！"
            )
            filtered_out.append(FilteredOutRow(row=row, reason="缺少交易日期"))
            continue

        is_primary = _is_primary_market(row.direction, row.remark)
        is_secondary = _is_secondary_trade(row.direction, row.remark)

        if row.trade_date == t_date:
            if is_primary:
                if ("分销" in row.direction) and row.is_cd:
                    kept.append(row)
                else:
                    filtered_out.append(
                        FilteredOutRow(row=row, reason="T日非存单分销/缴款（属T日头寸，非T+1）")
                    )
            elif is_secondary:
                if row.settle_speed == 1:
                    kept.append(row)
                elif row.settle_speed == 0:
                    filtered_out.append(
                        FilteredOutRow(row=row, reason="T日 T+0 买卖（属T日头寸，非T+1）")
                    )
                else:
                    warnings.append(
                        f"原数据第 {row.row_num} 行（{row.product} / {row.bond_code}）：T日买卖未识别到清算速度（+0/+1），已跳过，请检查清算速度列或要素！"
                    )
                    filtered_out.append(FilteredOutRow(row=row, reason="T日买卖缺少清算速度"))
            else:
                warnings.append(
                    f"原数据第 {row.row_num} 行（{row.product}）：未知交易方向【{row.direction}】，已跳过。"
                )
                filtered_out.append(FilteredOutRow(row=row, reason=f"未知交易方向：{row.direction}"))

        elif row.trade_date == t1_date:
            if is_primary:
                if ("分销" in row.direction) and row.is_cd:
                    filtered_out.append(
                        FilteredOutRow(row=row, reason="T+1日银行存单分销（属T+2头寸，非T+1）")
                    )
                else:
                    kept.append(row)
            elif is_secondary:
                if row.settle_speed == 0:
                    kept.append(row)
                elif row.settle_speed == 1:
                    filtered_out.append(
                        FilteredOutRow(row=row, reason="T+1日 T+1 买卖（属T+2头寸，非T+1）")
                    )
                else:
                    warnings.append(
                        f"原数据第 {row.row_num} 行（{row.product} / {row.bond_code}）：T+1日买卖未识别到清算速度（+0/+1），已跳过，请检查清算速度列或要素！"
                    )
                    filtered_out.append(FilteredOutRow(row=row, reason="T+1日买卖缺少清算速度"))
            else:
                warnings.append(
                    f"原数据第 {row.row_num} 行（{row.product}）：未知交易方向【{row.direction}】，已跳过。"
                )
                filtered_out.append(FilteredOutRow(row=row, reason=f"未知交易方向：{row.direction}"))

        else:
            filtered_out.append(
                FilteredOutRow(
                    row=row,
                    reason=f"交易日 {row.trade_date.strftime('%Y-%m-%d')} 不在 T日({t_date.strftime('%m.%d')}) / T+1日({t1_date.strftime('%m.%d')}) 范围内",
                )
            )

    return kept, filtered_out, warnings


def _merge_rows(rows: List[TradeRow], has_yield: bool) -> List[TradeRow]:
    grouped: "OrderedDict[Tuple[str, ...], TradeRow]" = OrderedDict()
    for row in rows:
        acct = _clean_text(row.product)
        code = _clean_text(row.bond_code)
        code_key = code.upper()
        rem = _clean_text(row.remark)
        if has_yield:
            key = (acct, code_key, rem, row.yield_key)
        else:
            # 无收益率列的汇总表：除收益率外（账户、债券代码、备注）均相同即合并求和
            key = (acct, code_key, rem)

        if key not in grouped:
            grouped[key] = TradeRow(
                row_num=row.row_num,
                trade_date=row.trade_date,
                product=acct,
                direction=row.direction,
                element_text=row.element_text,
                settle_speed=row.settle_speed,
                bond_code=code,
                short_name=row.short_name,
                maturity_date=row.maturity_date,
                remain_days=row.remain_days,
                amount=row.amount,
                yield_raw=row.yield_raw,
                yield_key=row.yield_key,
                remark=rem,
                bond_type=row.bond_type,
                rating=row.rating,
                section=row.section,
                is_cd=row.is_cd,
            )
        else:
            grouped[key].amount += row.amount
    return list(grouped.values())


def _calc_display_width(text: str) -> int:
    w = 0
    for ch in text:
        w += 2 if ord(ch) > 127 else 1
    return w


def _write_summary_workbook(
    output_path: str,
    sections_data: Dict[str, List[TradeRow]],
    has_yield: bool,
    sort_desc_by_account: bool = True,
) -> int:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    if has_yield:
        headers = ["债券代码", "简称", "到期日", "剩余天数", "金额（万元）", "收益率", "备注", "账户"]
    else:
        headers = ["债券代码", "简称", "到期日", "剩余天数", "金额（万元）", "备注", "账户"]

    num_cols = len(headers)

    font_header = Font(name="宋体", size=11, bold=False)
    font_data = Font(name="宋体", size=11, bold=False)
    font_section = Font(name="宋体", size=11, bold=False)

    thin_side = Side(style="thin", color="000000")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")

    # 严格对齐参考表行高（Excel 默认紧凑行高 13.9pt，不拉大行距）
    ws.sheet_format.defaultRowHeight = 13.9

    # 严格对齐参考表列宽（12.25 日日盈示例汇总表.xlsx / 稳安汇总表.xlsx）
    if has_yield:
        base_widths = [18.5, 30.4, 15.5, 24.4, 12.4, 11.0, 10.0, 20.5]
    else:
        base_widths = [18.5, 30.4, 15.5, 24.4, 12.4, 10.0, 20.5]
    col_widths = list(base_widths)

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(1, c_idx, h)
        cell.font = font_header
        cell.alignment = align_center
        cell.border = border_all
        if c_idx == 1:
            cell.number_format = "@"
        elif c_idx == 3:
            cell.number_format = "mm-dd-yy"

    cur_row = 2
    total_written = 0

    for sec in SECTION_ORDER:
        sec_rows = sections_data.get(sec, [])
        if not sec_rows:
            continue

        if sort_desc_by_account:
            sec_rows = sorted(sec_rows, key=lambda x: x.product, reverse=True)

        if sec != "NORMAL":
            cur_row += 1
            sec_cell = ws.cell(cur_row, 1, sec)
            sec_cell.font = font_section
            sec_cell.alignment = align_left
            cur_row += 1

        for item in sec_rows:
            amt_val = _clean_decimal_for_excel(item.amount)
            acct_clean = _clean_text(item.product)
            if has_yield:
                row_vals = [
                    item.bond_code,
                    item.short_name,
                    item.maturity_date,
                    item.remain_days,
                    amt_val,
                    item.yield_raw,
                    item.remark,
                    acct_clean,
                ]
            else:
                row_vals = [
                    item.bond_code,
                    item.short_name,
                    item.maturity_date,
                    item.remain_days,
                    amt_val,
                    item.remark,
                    acct_clean,
                ]

            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws.cell(cur_row, c_idx, val)
                cell.font = font_data
                cell.alignment = align_center
                cell.border = border_all
                if c_idx == 1:
                    cell.number_format = "@"
                elif c_idx == 3 and isinstance(val, (datetime.date, datetime.datetime)):
                    cell.number_format = "mm-dd-yy"

                if isinstance(val, (datetime.date, datetime.datetime)):
                    disp = val.strftime("%Y/%m/%d")
                else:
                    disp = str(val) if val is not None else ""
                w = _calc_display_width(disp) + 3
                if w > col_widths[c_idx - 1]:
                    col_widths[c_idx - 1] = w

            cur_row += 1
            total_written += 1

    for c_idx in range(1, num_cols + 1):
        col_letter = get_column_letter(c_idx)
        ws.column_dimensions[col_letter].width = col_widths[c_idx - 1]

    ws.sheet_view.zoomScale = 100
    ws.sheet_view.topLeftCell = "A1"
    ws.sheet_view.selection[0].activeCell = "A1"
    ws.sheet_view.selection[0].sqref = "A1"

    wb.save(output_path)
    wb.close()
    return total_written


def _sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip()


def run_export(
    source_excel: str,
    output_dir: str,
    date_prefix: str = "",
    rules: Optional[List[DispatchRule]] = None,
    sort_desc_by_account: bool = True,
    sheet_name: str = "原数据",
    enable_t1_filter: bool = True,
    t_date: Optional[datetime.date] = None,
    t1_date: Optional[datetime.date] = None,
) -> ExportReport:
    """
    执行完整的自动化筛选、拆分与导出流程。
    """
    active_rules = rules if rules is not None else load_rules()

    eff_t_date = t_date or datetime.date.today()
    eff_t1_date = t1_date or next_workday(eff_t_date)
    eff_prefix = date_prefix.strip() if date_prefix is not None else ""
    if not eff_prefix:
        eff_prefix = format_date_prefix(eff_t1_date)

    # 在目标文件夹下自动创建母文件夹（若末尾已是该母文件夹名则不重复嵌套）
    parent_folder_name = _sanitize_filename(format_parent_folder_name(eff_t1_date))
    norm_out = os.path.normpath(output_dir)
    if os.path.basename(norm_out) == parent_folder_name:
        final_output_dir = norm_out
    else:
        final_output_dir = os.path.join(norm_out, parent_folder_name)
    os.makedirs(final_output_dir, exist_ok=True)

    report = ExportReport(
        source_file=source_excel,
        output_dir=final_output_dir,
        date_prefix=eff_prefix,
        t_date=eff_t_date,
        t1_date=eff_t1_date,
        filter_enabled=enable_t1_filter,
    )

    all_rows, read_warnings, has_date_info = read_raw_data(
        source_excel, sheet_name=sheet_name, ref_date=eff_t_date
    )
    report.warnings.extend(read_warnings)
    report.total_read_rows = len(all_rows)
    report.total_read_amount = sum((r.amount for r in all_rows), Decimal("0"))

    if enable_t1_filter:
        if not has_date_info and all_rows:
            report.warnings.append(
                "未在【原数据】中检测到日期列数据（可能是旧版已手动筛选过的文件），已自动切换为【全部导出模式】。"
            )
            report.filter_enabled = False
            raw_rows = all_rows
        else:
            raw_rows, filtered_out, filter_warnings = filter_t_plus_1_positions(
                all_rows, t_date=eff_t_date, t1_date=eff_t1_date
            )
            report.filtered_out_rows = filtered_out
            report.filtered_out_amount = sum((f.row.amount for f in filtered_out), Decimal("0"))
            report.warnings.extend(filter_warnings)
    else:
        raw_rows = all_rows

    report.total_raw_rows = len(raw_rows)
    report.total_raw_amount = sum((r.amount for r in raw_rows), Decimal("0"))

    buckets: "OrderedDict[str, Tuple[bool, List[TradeRow]]]" = OrderedDict()

    for row in raw_rows:
        matched = match_product(row.product, active_rules)
        if matched is None:
            report.unmatched_rows.append(row)
            report.unmatched_amount += row.amount
            continue
        target_sheet, has_yield = matched
        if target_sheet not in buckets:
            buckets[target_sheet] = (has_yield, [])
        buckets[target_sheet][1].append(row)

    for target_sheet, (has_yield, sheet_rows) in buckets.items():
        if not sheet_rows:
            continue

        sections_data: Dict[str, List[TradeRow]] = {}
        section_counts: Dict[str, int] = {}
        merged_total_rows = 0
        sheet_total_amount = Decimal("0")

        for sec in SECTION_ORDER:
            sec_raw = [r for r in sheet_rows if r.section == sec]
            if not sec_raw:
                continue
            sec_merged = _merge_rows(sec_raw, has_yield=has_yield)
            sections_data[sec] = sec_merged
            section_counts[sec] = len(sec_merged)
            merged_total_rows += len(sec_merged)
            sheet_total_amount += sum((m.amount for m in sec_merged), Decimal("0"))

        file_name = _sanitize_filename(
            f"{report.date_prefix} {target_sheet}.xlsx" if report.date_prefix else f"{target_sheet}.xlsx"
        )
        file_path = os.path.join(final_output_dir, file_name)

        _write_summary_workbook(
            output_path=file_path,
            sections_data=sections_data,
            has_yield=has_yield,
            sort_desc_by_account=sort_desc_by_account,
        )

        report.total_output_rows += merged_total_rows
        report.total_output_amount += sheet_total_amount
        report.generated_files.append(
            ExportFileSummary(
                target_sheet=target_sheet,
                file_name=file_name,
                file_path=file_path,
                has_yield=has_yield,
                raw_count=len(sheet_rows),
                merged_count=merged_total_rows,
                total_amount=sheet_total_amount,
                section_counts=section_counts,
            )
        )

    return report
