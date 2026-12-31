"""
全面自动化单元测试 v2.0：
1. 复现昨天 4 个目标表（旧版无日期列自动兼容）
2. 日日盈107、尊A326归入日日盈示例、AA+/ABS/ABN分区、合并求和、漏分预警
3. T+1 头寸全自动筛选规则（全部 8 种组合）：
   - T日（周五 2026-12-25） + T+1日（下周一 2026-12-28）
   ✔ 纳入：T日银行存单分销、T日 T+1 买卖、T+1日 T+0 买卖、T+1日非存单分销/缴款
   ✘ 排除：T日 T+0 买卖、T日非存单分销、T+1日银行存单分销(属T+2)、T+1日 T+1 买卖(属T+2)
4. 日期向下继承（同日首行填日期、下方留空）、跨年日期解析、户名前后半角/全角空格清理、要素文本提取清算速度
"""
from __future__ import annotations

import datetime
import os
import tempfile
from decimal import Decimal

import openpyxl

from exporter_core import next_workday, parse_user_date, run_export


def _build_mock_workbook(path: str, rows: list[dict], with_date_and_speed: bool = False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "原数据"

    headers = {
        2: "产品", 3: "方向", 4: "要素", 5: "代码", 6: "金额", 7: "收益率", 8: "备注",
        9: "上市地点", 10: "债券代码", 14: "账户", 15: "债券类型",
        16: "评级", 17: "债券简称", 18: "到期日", 19: "剩余天数",
    }
    if with_date_and_speed:
        headers[1] = "日期"
        headers[24] = "清算速度"

    for col, title in headers.items():
        ws.cell(1, col, title)

    for idx, item in enumerate(rows, start=2):
        if with_date_and_speed and "trade_date" in item:
            ws.cell(idx, 1, item["trade_date"])
        ws.cell(idx, 2, item["product"])
        ws.cell(idx, 3, item["direction"])
        ws.cell(idx, 4, item.get("element", ""))
        ws.cell(idx, 5, item.get("raw_code", item["bond_code"]))
        ws.cell(idx, 6, item["amount"])
        ws.cell(idx, 7, item["yield"])
        ws.cell(idx, 8, item["remark"])
        ws.cell(idx, 9, item.get("exchange", "银行间债券市场"))
        ws.cell(idx, 10, item["bond_code"])
        ws.cell(idx, 14, item["product"])
        ws.cell(idx, 15, item.get("bond_type", "一般同业存单"))
        ws.cell(idx, 16, item.get("rating", "AAA"))
        ws.cell(idx, 17, item["short_name"])
        ws.cell(idx, 18, item["maturity_date"])
        ws.cell(idx, 19, item["remain_days"])
        if with_date_and_speed and "speed" in item:
            ws.cell(idx, 24, item["speed"])

    wb.save(path)
    wb.close()


def test_t1_position_auto_filtering_and_spaces():
    """核心测试：周五 T日(12.25) 与 下周一 T+1日(12.28) 混合数据全自动筛选 + 去前后空格"""
    t_date = datetime.date(2026, 12, 25)   # 周五
    t1_date = next_workday(t_date)
    assert t1_date == datetime.date(2026, 12, 28), f"周五的下一个工作日应为下周一：{t1_date}"

    # 跨年解析测试
    assert parse_user_date("1月4日", ref_date=datetime.date(2026, 12, 31)) == datetime.date(2027, 1, 4)

    rows = [
        # ---- T日 (12月25日) ----
        # 1. ✔ 纳入：T日 银行存单分销（且测试户名前后带半角/全角空格）
        {"trade_date": "12月25日", "product": "  \u3000日日盈示例6号 \u00a0 ", "direction": "分销", "bond_code": "112684623.IB", "amount": 10000, "yield": 1.37, "remark": "一级买入", "bond_type": "一般同业存单", "short_name": "26武汉农商行CD109", "maturity_date": datetime.date(2027, 1, 25), "remain_days": "31D", "speed": ""},
        # 2. ✘ 排除：T日 非存单分销（向下继承12月25日）
        {"trade_date": None, "product": "日日盈示例88号", "direction": "分销", "bond_code": "102680307.IB", "amount": 2000, "yield": 1.92, "remark": "一级买入", "bond_type": "中期票据", "short_name": "26九江城发MTN001A", "maturity_date": datetime.date(2031, 1, 26), "remain_days": "2.09Y+2Y", "speed": ""},
        # 3. ✔ 纳入：T日 T+1 银行间买卖（从要素文本识别 +1）
        {"trade_date": None, "product": " 稳安13号 ", "direction": "买入", "element": "092280065.IB 1.4875 300 12.25+1 示例信托", "bond_code": "092280065.IB", "amount": 300, "yield": "1.4875行权", "remark": "二级买入", "bond_type": "商业银行债券", "short_name": "22工行二级资本债03A", "maturity_date": datetime.date(2032, 8, 22), "remain_days": "0.6575Y+5Y", "speed": ""},
        # 4. ✘ 排除：T日 T+0 买卖（属T日头寸）
        {"trade_date": None, "product": "稳安13号", "direction": "买入", "element": "2228041.IB 1.48 500 12.25+0", "bond_code": "2228041.IB", "amount": 500, "yield": "1.48行权", "remark": "二级买入", "bond_type": "商业银行债券", "short_name": "22农业银行二级01", "maturity_date": datetime.date(2032, 6, 21), "remain_days": "0.4877Y+5Y", "speed": "+0"},

        # ---- T+1日 (12月28日) ----
        # 5. ✔ 纳入：T+1日 T+0 买卖（尊A326 -> 进日日盈示例汇总表）
        {"trade_date": "12月28日", "product": " 尊A326号\u3000", "direction": "卖出", "bond_code": "2600006.IB", "amount": 1000, "yield": 1.895, "remark": "二级卖出", "bond_type": "记账式国债", "short_name": "26超长特别国债06", "maturity_date": datetime.date(2056, 8, 15), "remain_days": "29.6384Y", "speed": "T+0"},
        # 6. ✘ 排除：T+1日 T+1 买卖（属T+2头寸）
        {"trade_date": None, "product": "尊A311号", "direction": "卖出", "bond_code": "2600006.IB", "amount": 4000, "yield": 1.896, "remark": "二级卖出", "bond_type": "记账式国债", "short_name": "26超长特别国债06", "maturity_date": datetime.date(2056, 8, 15), "remain_days": "29.6384Y", "speed": "T+1"},
        # 7. ✘ 排除：T+1日 银行存单分销（属T+2头寸）
        {"trade_date": None, "product": "日日盈示例88号", "direction": "分销", "bond_code": "112618386.IB", "amount": 50000, "yield": 1.35, "remark": "一级买入", "bond_type": "一般同业存单", "short_name": "26华夏银行CD386", "maturity_date": datetime.date(2027, 1, 25), "remain_days": "31D", "speed": ""},
        # 8. ✔ 纳入：T+1日 非存单（信用债）分销/缴款（日日盈107 -> 独立107表，含收益率列）
        {"trade_date": None, "product": " 日日盈示例107号 ", "direction": "缴款", "bond_code": "102681768.IB", "amount": 5000, "yield": "2.02行权", "remark": "一级买入", "bond_type": "中期票据", "short_name": "26陕西水发MTN001A", "maturity_date": datetime.date(2031, 4, 30), "remain_days": "2.3452Y+2Y", "speed": ""},
    ]

    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "daily_all.xlsx")
        out = os.path.join(tmp, "out")
        _build_mock_workbook(src, rows, with_date_and_speed=True)

        report = run_export(
            source_excel=src,
            output_dir=out,
            enable_t1_filter=True,
            t_date=t_date,
            t1_date=t1_date,
        )

        assert report.date_prefix == "12.28"
        expected_parent_dir = os.path.join(out, "2026.12.28日日盈示例委外汇总表")
        assert report.output_dir == expected_parent_dir, f"母文件夹名不对：{report.output_dir}"
        assert os.path.isdir(expected_parent_dir)
        assert report.total_read_rows == 8
        assert report.total_raw_rows == 4, f"应纳入4笔T+1头寸，实际：{report.total_raw_rows}"
        assert len(report.filtered_out_rows) == 4, f"应排除4笔非T+1头寸，实际：{len(report.filtered_out_rows)}"
        assert report.total_raw_amount == Decimal("16300")
        assert report.amount_balanced
        assert len(report.warnings) == 0, f"不应有预警：{report.warnings}"

        names = {f.file_name for f in report.generated_files}
        assert names == {
            "12.28 日日盈示例汇总表.xlsx",
            "12.28 稳安汇总表.xlsx",
            "12.28 日日盈107汇总表.xlsx",
        }, f"实际生成：{names}"

        # 确认无交易的子表不生成，母文件夹里恰好只有这3个文件
        assert set(os.listdir(expected_parent_dir)) == names

        # 检查户名前后空格是否彻底清除
        wb_zx = openpyxl.load_workbook(os.path.join(expected_parent_dir, "12.28 日日盈示例汇总表.xlsx"))
        ws_zx = wb_zx["Sheet1"]
        accts = [ws_zx.cell(2, 8).value, ws_zx.cell(3, 8).value]
        assert accts == ["尊A326号", "日日盈示例6号"], f"户名去空格/降序异常：{accts}"
        wb_zx.close()

        wb_wa = openpyxl.load_workbook(os.path.join(expected_parent_dir, "12.28 稳安汇总表.xlsx"))
        ws_wa = wb_wa["Sheet1"]
        assert ws_wa.cell(2, 7).value == "稳安13号"
        wb_wa.close()

        wb_107 = openpyxl.load_workbook(os.path.join(expected_parent_dir, "12.28 日日盈107汇总表.xlsx"))
        ws_107 = wb_107["Sheet1"]
        assert ws_107.max_column == 8  # 与日日盈111一致，含收益率列
        assert ws_107.cell(2, 8).value == "日日盈示例107号"
        wb_107.close()

    print("[PASS] test_t1_position_auto_filtering_and_spaces")


def test_legacy_file_without_date_fallback():
    """旧版无日期列文件自动兼容导出"""
    rows = [
        {"product": " 日日盈示例6号 ", "direction": "分销", "bond_code": "112684623.IB", "amount": 10000, "yield": 1.37, "remark": "一级买入", "short_name": "26武汉农商行CD109", "maturity_date": datetime.date(2027, 1, 25), "remain_days": "31D"},
    ]
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "legacy.xlsx")
        out = os.path.join(tmp, "out")
        _build_mock_workbook(src, rows, with_date_and_speed=False)
        report = run_export(src, out, date_prefix="12.26", enable_t1_filter=True)
        assert report.filter_enabled is False
        assert report.total_raw_rows == 1
        assert report.amount_balanced
    print("[PASS] test_legacy_file_without_date_fallback")


def test_user_real_sample_1225_and_1228():
    """直接用用户刚发的真实 12.25 + 12.28 样例（N列全空默认T+0）验证"""
    t_date = datetime.date(2026, 12, 25)
    t1_date = datetime.date(2026, 12, 28)

    rows = [
        # Row 2: 12月28日 缴款 -> 纳入 12.28 头寸
        {"trade_date": "12月28日", "product": "日日盈示例120号", "direction": "缴款", "element": "GR28A1 274026.SH 1.8% 6000w", "bond_code": "274026.SH", "amount": 6000, "yield": 1.8, "remark": "一级买入", "bond_type": "资产支持证券", "short_name": "GR28A1", "maturity_date": datetime.date(2028, 12, 28), "remain_days": "2Y", "speed": ""},
        # Row 7~17: 12月25日 全部 T+0 买卖（N列空，默认T+0）-> 全部排除
        {"trade_date": "12月25日", "product": "稳瑞6号", "direction": "买入", "element": "092280065.IB 12.25+0", "bond_code": "092280065.IB", "amount": 300, "yield": "1.4875行权", "remark": "二级买入", "bond_type": "商业银行债券", "short_name": "22工行二级资本债03A", "maturity_date": datetime.date(2032, 8, 22), "remain_days": "0.6575Y+5Y", "speed": ""},
        {"trade_date": None, "product": "稳安13号", "direction": "买入", "element": "092280065.IB 12.25+0", "bond_code": "092280065.IB", "amount": 300, "yield": "1.4875行权", "remark": "二级买入", "bond_type": "商业银行债券", "short_name": "22工行二级资本债03A", "maturity_date": datetime.date(2032, 8, 22), "remain_days": "0.6575Y+5Y", "speed": ""},
        {"trade_date": None, "product": "日日盈示例105号 ", "direction": "卖出", "element": "102680307.IB", "bond_code": "102680307.IB", "amount": 1000, "yield": "1.92行权", "remark": "二级卖出", "bond_type": "中期票据", "short_name": "26九江城发MTN001A", "maturity_date": datetime.date(2031, 1, 26), "remain_days": "2.09Y+2Y", "speed": ""},
        # Row 19~23: 12月25日 5笔银行存单分销 -> 全部纳入 12.28 头寸
        {"trade_date": None, "product": "日日盈示例6号", "direction": "分销", "element": "1m 112684682 26武汉农商行CD111", "bond_code": "112684682.IB", "amount": 10000, "yield": 1.37, "remark": "一级买入", "bond_type": "一般同业存单", "short_name": "26武汉农商行CD111", "maturity_date": datetime.date(2027, 1, 28), "remain_days": "31D", "speed": ""},
        {"trade_date": None, "product": "日日盈示例88号", "direction": "分销", "element": "1m 112614219 26江苏银行CD219", "bond_code": "112614219.IB", "amount": 30000, "yield": 1.355, "remark": "一级买入", "bond_type": "一般同业存单", "short_name": "26江苏银行CD219", "maturity_date": datetime.date(2027, 1, 28), "remain_days": "31D", "speed": ""},
        # Row 24: 12月25日 存单卖出(N列空默认T+0) -> 排除！
        {"trade_date": None, "product": "日日盈示例6号", "direction": "卖出", "element": "25青岛银行CD088 12.25+0", "bond_code": "112587410.IB", "amount": 10000, "yield": 1.25, "remark": "二级卖出", "bond_type": "一般同业存单", "short_name": "25青岛银行CD088", "maturity_date": datetime.date(2026, 12, 31), "remain_days": "6D", "speed": ""},
    ]

    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "real_sample.xlsx")
        out = os.path.join(tmp, "out")
        _build_mock_workbook(src, rows, with_date_and_speed=True)

        report = run_export(src, out, enable_t1_filter=True, t_date=t_date, t1_date=t1_date)
        assert report.total_raw_rows == 3, f"应纳入3笔(12.28缴款+2笔12.25存单分销)，实际：{report.total_raw_rows}"
        assert len(report.filtered_out_rows) == 4
        assert report.total_raw_amount == Decimal("46000")
        assert len(report.warnings) == 0, f"N列留空默认T+0不应报预警：{report.warnings}"
        assert {f.file_name for f in report.generated_files} == {"12.28 日日盈示例汇总表.xlsx"}

    print("[PASS] test_user_real_sample_1225_and_1228")


def test_no_yield_sheet_merges_different_yields():
    """没有收益率列的表（如多元策略、稳安等）：除收益率外全部相同时，即使收益率不同也必须合并求和"""
    t_date = datetime.date(2026, 12, 25)
    t1_date = datetime.date(2026, 12, 28)

    rows = [
        # 多元策略3号（无收益率列）：同一债券、同方向、不同收益率(1.38 vs 1.40)，代码大小写不同 -> 应合并为 1 行，金额 20000
        {"trade_date": "12月28日", "product": "多元策略3号", "direction": "卖出", "bond_code": "112608143.IB", "amount": 10000, "yield": 1.38, "remark": "二级卖出", "bond_type": "一般同业存单", "short_name": "26中信银行CD143", "maturity_date": datetime.date(2027, 6, 25), "remain_days": "182D", "speed": ""},
        {"trade_date": None, "product": "多元策略3号 ", "direction": "卖出", "bond_code": "112608143.ib", "amount": 10000, "yield": 1.40, "remark": "二级卖出", "bond_type": "一般同业存单", "short_name": "26中信银行CD143", "maturity_date": datetime.date(2027, 6, 25), "remain_days": "182D", "speed": ""},
        # 日日盈示例6号（有收益率列）：同一债券、同方向、不同收益率(1.38 vs 1.40) -> 不合并，保持 2 行
        {"trade_date": None, "product": "日日盈示例6号", "direction": "卖出", "bond_code": "112608143.IB", "amount": 5000, "yield": 1.38, "remark": "二级卖出", "bond_type": "一般同业存单", "short_name": "26中信银行CD143", "maturity_date": datetime.date(2027, 6, 25), "remain_days": "182D", "speed": ""},
        {"trade_date": None, "product": "日日盈示例6号", "direction": "卖出", "bond_code": "112608143.IB", "amount": 5000, "yield": 1.40, "remark": "二级卖出", "bond_type": "一般同业存单", "short_name": "26中信银行CD143", "maturity_date": datetime.date(2027, 6, 25), "remain_days": "182D", "speed": ""},
    ]

    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "merge_test.xlsx")
        out = os.path.join(tmp, "out")
        _build_mock_workbook(src, rows, with_date_and_speed=True)

        report = run_export(src, out, enable_t1_filter=True, t_date=t_date, t1_date=t1_date)
        assert report.amount_balanced

        by_name = {f.file_name: f for f in report.generated_files}
        assert "12.28 多元策略汇总表.xlsx" in by_name
        assert by_name["12.28 多元策略汇总表.xlsx"].merged_count == 1, "无收益率表不同收益率未合并！"
        assert by_name["12.28 多元策略汇总表.xlsx"].total_amount == Decimal("20000")

        assert "12.28 日日盈示例汇总表.xlsx" in by_name
        assert by_name["12.28 日日盈示例汇总表.xlsx"].merged_count == 2, "含收益率表不同收益率不应合并！"
        assert by_name["12.28 日日盈示例汇总表.xlsx"].total_amount == Decimal("10000")

        wb_dy = openpyxl.load_workbook(os.path.join(report.output_dir, "12.28 多元策略汇总表.xlsx"))
        ws_dy = wb_dy["Sheet1"]
        assert ws_dy.max_column == 7
        assert ws_dy.max_row == 2
        assert Decimal(str(ws_dy.cell(2, 5).value)) == Decimal("20000")
        assert ws_dy.cell(2, 7).value == "多元策略3号"
        wb_dy.close()

    print("[PASS] test_no_yield_sheet_merges_different_yields")


if __name__ == "__main__":
    test_t1_position_auto_filtering_and_spaces()
    test_legacy_file_without_date_fallback()
    test_user_real_sample_1225_and_1228()
    test_no_yield_sheet_merges_different_yields()
    print("ALL V2 TESTS PASSED!")
