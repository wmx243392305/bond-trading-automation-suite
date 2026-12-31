# BondTradeFiller（C# .NET WinForms 一体化桌面端）

零外部第三方依赖的 Windows 桌面端工具，使用系统自带 `.NET Framework 4.0` `csc.exe` 即可直接编译为单个轻量级 `.exe`（约 360 KB）。

## 核心模块

- `TradeParser.cs`：多格式微信/QQ 交易指令解析引擎（合单、拆单、表头继承、`A to B / 出给` 推导、批量 `T+1` 回填）
- `ElementSheetParser.cs`：多列要素表粘贴解析与日期向下继承
- `CounterpartyLookup.cs`：基于固收平台映射表（`i02` + 后 5 位）动态匹配交易对手
- `ExcelService.cs`：Excel COM 安全写入层（公式/宏保护、`.SH` 与 `.IB` 小数位格式隔离、COM 忙重试）
- `RiriyingExporter.cs` & `RiriyingRules.cs`：T+1 头寸筛选、信用分区分类、`decimal` 精确合并与原生 OOXML `.xlsx` 生成
- `SummaryMatcher.cs` & `SummaryMatchForm.cs`：多阶段汇总表 Match 对账引擎与自动 HTML 核对报告生成器
- `RulesEditorForm.cs`：可视化分表规则编辑器（支持保存为 `rules.json`）
- `UiTheme.cs`：抗锯齿圆角按钮与极简中性配色组件
- `MainForm.cs` / `Program.cs`：三标签页主界面与启动入口

## 本地编译（Windows）

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

> 运行时需在同目录放置自备的 Excel 模板（`start6.xlsm` / `每日数据录入模板.xlsx`）与按 `rules.example.json` 配置的 `rules.json`。
