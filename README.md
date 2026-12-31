# Bond Trading Automation Suite（债券交易与委外汇总自动化工具套件）

> 面向固收 / 信托资管债券交易运营场景的**全流程桌面端自动化套件**：将微信/QQ 非结构化交易指令解析、同花顺 iFinD 模板回填、T+1 委外头寸筛选汇总，以及“系统生成 vs 人工复核”自动对账报告打通为一键流水线。

> **隐私与脱敏说明**：本仓库为开源展示版本，已移除全部真实业务 Excel 工作簿（`.xlsm` / `.xlsx`）、可执行分发包（`.exe` / `.zip`）、交易对手映射表及机构/产品/人员信息，源码中的示例与规则均已替换为脱敏占位符。

---

## 一、业务痛点与解决思路

在日常债券二级买卖、一级分销/缴款及委外账户运营中，运营同学通常需要人工处理大量碎片化工作：

1. **指令格式高度混乱**：微信/QQ 聊天记录混杂制表符表、经纪商成交回报、自然语言（`A 出给 B` / `A to B`）、合单/拆单及末尾批量备注（如 `都是T+1`），手工录入前 3 张算价表耗时且易错。
2. **Excel 插件与公式易破坏**：目标模板内置大量同花顺 `iFinD` 外部链接公式及 VBA 宏；普通脚本覆盖写入极易丢失公式、破坏宏或引发 `RPC_E_CALL_REJECTED` 报错。
3. **T+1 头寸筛选与多表汇总繁琐**：需按 `T日 / T+1日`、`存单分销 / 非存单缴款`、`T+0 / T+1` 清算速度精准筛选头寸，按产品线拆分为多份 `.xlsx` 汇总表，并区分 `NORMAL / AA+ / ABS / ABN` 信用分区。
4. **人工复核成本高**：汇总表出具后需与人工复核版本逐笔比对金额、收益率、分区与债券代码，肉眼核对难以定位串码或未合并笔数。

---

## 二、系统架构

```mermaid
flowchart LR
    A["微信/QQ 非结构化指令"] --> B["Tab 1: 智能要素解析引擎<br/>TradeParser.cs"]
    B --> C["固收平台对手匹配<br/>CounterpartyLookup.cs"]
    C --> D["Excel COM 安全写入<br/>保留 iFinD 公式与宏"]

    E["交易员多列要素表"] --> F["Tab 2: 要素解析与结算金额<br/>ElementSheetParser.cs"]
    F --> D
    F --> G["一键同步至录入模板"]

    G --> H["Tab 3: T+1 头寸筛选与分表引擎<br/>RiriyingExporter.cs / exporter_core.py"]
    H --> I["多份汇总表 .xlsx<br/>(NORMAL / AA+ / ABS / ABN)"]
    I --> J["Match 自动对账引擎<br/>SummaryMatcher.cs"]
    J --> K["独立 HTML / 文本差异报告"]
```

---

## 三、仓库结构

| 目录 / 文件 | 技术栈 | 说明 |
|---|---|---|
| [`BondTradeFiller/`](./BondTradeFiller/) | **C# .NET Framework 4.0 WinForms**（零外部依赖） | 主力一体化桌面工具，整合「前3表录入 + 末表结算金额 + T+1 汇总出表 + Match 自动对账」及极简圆角 UI（`UiTheme.cs`） |
| [`ririying_exporter/`](./ririying_exporter/) | **Python 3 / openpyxl / pywin32 / Tkinter** | 模块化 T+1 委外汇总表导出器原型，含后台 Excel 自动加载 iFinD 刷新、分表规则引擎及单元测试 |
| [`BondTradeFiller/rules.example.json`](./BondTradeFiller/rules.example.json) | JSON | 脱敏后的可配置产品分表规则示例 |

---

## 四、核心技术亮点

- **多格式债券指令解析器（`TradeParser.cs`）**
  - 支持表格粘贴、经纪商成交行、自然语言行、`A to B / 出给` 自动推导买卖方向与过券对手、合单合并校验、拆单展开校验、末尾批量清算速度回填（如 `都是T+1`）。
  - 兼容多行表头/尾注继承（如 `XXX今日卖出，担保交收：`），保留 `.SH` 上交所 3 位小数真实值与 `.IB` 4 位小数显示格式隔离。
- **Excel / iFinD 零破坏自动化（`ExcelService.cs` / `ifind_refresh.py`）**
  - 通过 COM 安全追加写入，全程保护 `thsiFinD(...)` 公式、VBA 宏与单元格格式；写入期间切换 `xlCalculationManual` 并引入 `RPC_E_CALL_REJECTED` 重试机制，消除异步回调引起的写入中断。
  - 提供日初自动清空前 3 表及公式自动恢复机制。
- **零依赖原生 OOXML 读写与高精度汇总（`RiriyingExporter.cs`）**
  - 基于 `System.IO.Compression` + `XmlReader` 直接解析/生成 `.xlsx`，无需启动 Excel 即可高速读取被占用的工作簿（`FileShare.ReadWrite`）。
  - 全程采用 `decimal` 精确合并相同键值的多笔交易，杜绝浮点精度尾差；按规则优先级自动分表并划分 `NORMAL / AA+ / ABS / ABN` 信用分区。
- **智能化汇总表对账（`SummaryMatcher.cs` / `SummaryMatchForm.cs`）**
  - 多阶段匹配引擎：精确匹配 → **未合并重复行检测**（总额一致自动提示）→ **串码检测**（同户/同方向/同金额/同收益率但代码不同）→ 缺失/多出定位。
  - 一键自动生成极简风格独立 **HTML 核对报告**，直接落盘至汇总表输出目录，便于留痕与协同复核。

---

## 五、适合直接参考的简历表述

> **债券交易与委外汇总自动化工具套件（个人独立开发）**
> - **技术栈**：C#（.NET WinForms / COM / OOXML）、Python（openpyxl / pywin32 / Tkinter）、正则表达式解析、HTML/CSS
> - 针对固收债券交易运营中微信/QQ 指令杂乱、手工填表耗时及 T+1 汇总对账易错等痛点，独立设计并交付一体化桌面工具，覆盖“指令解析 → iFinD 模板回填 → T+1 头寸筛选与多表导出 → 自动对账报告”全流程。
> - 实现多格式自然语言指令解析引擎，支持合单/拆单校验、过券对手映射、上交所/银行间小数位精度控制及批量清算速度回填；基于 COM 重试与原生 OOXML 读写，保障内置 iFinD 公式与宏零破坏。
> - 构建 `decimal` 高精度分表汇总与多阶段 Match 对账模块，自动识别金额差、分区错位、未合并笔数及债券串码并输出独立 HTML 核对报告，显著降低人工录入与复核工作量。

---

## 六、开源协议

本项目采用 [MIT License](./LICENSE) 开源协议。
