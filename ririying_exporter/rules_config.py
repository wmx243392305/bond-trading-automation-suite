"""
分表规则配置模块
支持从同目录 rules.json 加载自定义规则；若不存在则使用内置默认规则。
"""
from __future__ import annotations

import json
import os
import sys
from dataclasses import dataclass, asdict
from typing import List, Optional, Tuple


@dataclass
class DispatchRule:
    """单条产品分表规则（按顺序优先级匹配，命中即止）"""
    name: str                  # 规则说明
    keywords: List[str]        # 产品名包含任一关键词即命中
    target_sheet: str          # 目标汇总表名称（不含日期前缀和 .xlsx）
    has_yield: bool            # 输出表是否包含【收益率】列


DEFAULT_RULES: List[DispatchRule] = [
    DispatchRule(
        name="稳裕系列",
        keywords=["稳裕"],
        target_sheet="稳裕汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="稳安系列",
        keywords=["稳安"],
        target_sheet="稳安汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="稳瑞系列",
        keywords=["稳瑞"],
        target_sheet="稳瑞汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="稳泰系列",
        keywords=["稳泰"],
        target_sheet="稳泰汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="安盈系列",
        keywords=["安盈"],
        target_sheet="安盈汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="多元策略系列",
        keywords=["多元策略"],
        target_sheet="多元策略汇总表",
        has_yield=False,
    ),
    DispatchRule(
        name="日日盈111",
        keywords=["日日盈111"],
        target_sheet="日日盈111汇总表",
        has_yield=True,
    ),
    DispatchRule(
        name="日日盈107",
        keywords=["日日盈107"],
        target_sheet="日日盈107汇总表",
        has_yield=True,
    ),
    DispatchRule(
        name="尊A326（特例归入日日盈示例）",
        keywords=["尊A326"],
        target_sheet="日日盈示例汇总表",
        has_yield=True,
    ),
    DispatchRule(
        name="日日盈105/106/108/109/113、尊A、信盈策略1号",
        keywords=[
            "日日盈105",
            "日日盈106",
            "日日盈108",
            "日日盈109",
            "日日盈113",
            "尊A",
            "信盈策略1号",
        ],
        target_sheet="日日盈108、109、信盈1、尊A汇总表",
        has_yield=True,
    ),
    DispatchRule(
        name="日日盈示例（含“盈”兜底）",
        keywords=["盈"],
        target_sheet="日日盈示例汇总表",
        has_yield=True,
    ),
]


def get_app_dir() -> str:
    """获取程序运行目录（兼容 PyInstaller 打包后的 exe 所在目录）"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_rules_path() -> str:
    return os.path.join(get_app_dir(), "rules.json")


def load_rules(path: Optional[str] = None) -> List[DispatchRule]:
    """加载规则列表，若文件不存在则自动返回默认规则"""
    rules_path = path or get_rules_path()
    if not os.path.exists(rules_path):
        return [DispatchRule(**asdict(r)) for r in DEFAULT_RULES]

    with open(rules_path, "r", encoding="utf-8") as f:
        raw = json.load(f)

    rules: List[DispatchRule] = []
    for item in raw:
        rules.append(
            DispatchRule(
                name=str(item.get("name", "")).strip(),
                keywords=[str(k).strip() for k in item.get("keywords", []) if str(k).strip()],
                target_sheet=str(item.get("target_sheet", "")).strip(),
                has_yield=bool(item.get("has_yield", True)),
            )
        )
    return rules


def save_rules(rules: List[DispatchRule], path: Optional[str] = None) -> str:
    """保存规则到 rules.json"""
    rules_path = path or get_rules_path()
    data = [asdict(r) for r in rules]
    with open(rules_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return rules_path


def match_product(product_name: str, rules: List[DispatchRule]) -> Optional[Tuple[str, bool]]:
    """
    按顺序优先级匹配产品名。
    返回 (target_sheet, has_yield)；未匹配则返回 None。
    """
    text = (product_name or "").strip()
    if not text:
        return None
    for rule in rules:
        for kw in rule.keywords:
            if kw and kw in text:
                return rule.target_sheet, rule.has_yield
    return None
