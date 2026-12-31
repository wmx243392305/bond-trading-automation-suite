# ririying_exporter（Python 原型版）

用于 **T+1 日日盈委外汇总表**自动筛选、信用分区分类、合并与导出的 Python 工具，是后续 C# 一体化版本 Tab 3 的核心原型。

## 模块说明

- `exporter_core.py`：核心读取、T+1 头寸筛选、`NORMAL / AA+ / ABS / ABN` 分类、`decimal` 精确合并与 `.xlsx` 输出
- `ifind_refresh.py`：后台静默启动 Excel 加载同花顺 iFinD 插件并轮询等待公式计算就绪
- `rules_config.py`：分表规则加载与匹配逻辑
- `app_gui.py`：Tkinter 图形界面
- `create_template.py`：生成示例录入模板脚本
- `test_exporter.py`：核心筛选、合并与导出回归单元测试

## 安装依赖与运行测试

```bash
pip install -r requirements.txt
pytest test_exporter.py
```
