"""
日日盈委外汇总表自动生成工具 v2.1 - 桌面 GUI（tkdnd 原生稳定拖入版）
- 使用 tkinterdnd2 原生 C 扩展实现文件拖入，彻底杜绝闪退，完美支持中文/空格路径
- 拖入后保留窗口并展示已加载文件，等用户确认日期与目标文件夹后点击生成
- 自动在目标文件夹下创建【YYYY.M.D日日盈示例委外汇总表】母文件夹并生成有交易的子表
- 输出完成后既有醒目绿色状态横幅，又有“输出完成”弹窗提示
"""
from __future__ import annotations

import ctypes
import datetime
import os
import sys
import threading
import tkinter as tk
from dataclasses import asdict
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional

from tkinterdnd2 import DND_FILES, TkinterDnD

from exporter_core import (
    ExportReport,
    format_date_prefix,
    format_parent_folder_name,
    next_workday,
    parse_user_date,
    run_export,
)
from ifind_refresh import refresh_excel_with_ifind
from rules_config import DEFAULT_RULES, DispatchRule, get_rules_path, load_rules, save_rules

APP_TITLE = "日日盈委外汇总表自动生成工具 v2.3"
WEEKDAY_CN = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]


def _get_dpi_scale(widget: tk.Misc) -> float:
    """获取当前屏幕相对 96 DPI 的缩放倍数（如 1.0 / 1.25 / 1.5 / 2.0）"""
    try:
        s = float(widget.winfo_fpixels("1i")) / 96.0
        return max(1.0, min(s, 3.0))
    except Exception:
        return 1.0


def _center_window(win: tk.Misc, req_w: int, req_h: int):
    """按屏幕尺寸上限自适应居中窗口，防止超出桌面"""
    sw = win.winfo_screenwidth()
    sh = win.winfo_screenheight()
    w = min(req_w, int(sw * 0.92))
    h = min(req_h, int(sh * 0.88))
    x = max(0, (sw - w) // 2)
    y = max(0, (sh - h) // 2)
    win.geometry(f"{w}x{h}+{x}+{y}")


def _enable_high_dpi():
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


class RulesEditorDialog(tk.Toplevel):
    """可视化分表规则查看/编辑弹窗"""

    def __init__(self, parent: tk.Tk, rules: List[DispatchRule], on_save):
        super().__init__(parent)
        self.title("分表规则配置（按从上到下优先级匹配）")
        self.scale = _get_dpi_scale(self)
        s = self.scale
        _center_window(self, int(980 * s), int(580 * s))
        self.minsize(int(800 * s), int(460 * s))
        self.transient(parent)
        self.grab_set()

        self.rules: List[DispatchRule] = [DispatchRule(**asdict(r)) for r in rules]
        self.on_save = on_save

        self._build_ui()
        self._refresh_tree()

    def _px(self, n: int) -> int:
        return int(round(n * self.scale))

    def _build_ui(self):
        pad = {"padx": self._px(12), "pady": self._px(6)}
        tip = ttk.Label(
            self,
            text="说明：程序按列表从上到下顺序匹配【产品名】，命中第一条即归入对应汇总表。修改后保存到程序同目录的 rules.json 中。",
            foreground="#444444",
            wraplength=self._px(920),
        )
        tip.pack(fill="x", **pad)

        # 高分屏自适应 Treeview 行高与字体，彻底避免文字重叠截断
        tv_style = ttk.Style(self)
        tv_style.configure("Rules.Treeview", font=("Microsoft YaHei UI", 10), rowheight=self._px(30))
        tv_style.configure("Rules.Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))

        frame_table = ttk.Frame(self)
        frame_table.pack(fill="both", expand=True, padx=self._px(12), pady=self._px(4))

        cols = ("order", "name", "keywords", "target", "has_yield")
        self.tree = ttk.Treeview(
            frame_table,
            columns=cols,
            show="headings",
            selectmode="browse",
            style="Rules.Treeview",
        )
        self.tree.heading("order", text="优先级")
        self.tree.heading("name", text="规则说明")
        self.tree.heading("keywords", text="匹配关键词（逗号分隔）")
        self.tree.heading("target", text="目标汇总表名")
        self.tree.heading("has_yield", text="含收益率列")

        self.tree.column("order", width=self._px(68), minwidth=self._px(60), anchor="center", stretch=False)
        self.tree.column("name", width=self._px(210), minwidth=self._px(150), anchor="w")
        self.tree.column("keywords", width=self._px(280), minwidth=self._px(180), anchor="w")
        self.tree.column("target", width=self._px(250), minwidth=self._px(180), anchor="w")
        self.tree.column("has_yield", width=self._px(96), minwidth=self._px(84), anchor="center", stretch=False)

        sb_y = ttk.Scrollbar(frame_table, orient="vertical", command=self.tree.yview)
        sb_x = ttk.Scrollbar(frame_table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        frame_table.rowconfigure(0, weight=1)
        frame_table.columnconfigure(0, weight=1)

        # 底部按钮区分两排（确保任何分辨率下都不截断）
        bar = ttk.Frame(self)
        bar.pack(fill="x", padx=self._px(12), pady=(self._px(6), self._px(10)))

        left_btns = ttk.Frame(bar)
        left_btns.pack(side="left")
        ttk.Button(left_btns, text="上移", width=6, command=lambda: self._move(-1)).pack(side="left", padx=3)
        ttk.Button(left_btns, text="下移", width=6, command=lambda: self._move(1)).pack(side="left", padx=3)
        ttk.Button(left_btns, text="新增规则", width=9, command=self._add_rule).pack(side="left", padx=(8, 3))
        ttk.Button(left_btns, text="编辑选中", width=9, command=self._edit_selected).pack(side="left", padx=3)
        ttk.Button(left_btns, text="删除选中", width=9, command=self._delete_selected).pack(side="left", padx=3)
        ttk.Button(left_btns, text="恢复默认", width=9, command=self._reset_default).pack(side="left", padx=(8, 3))

        right_btns = ttk.Frame(bar)
        right_btns.pack(side="right")
        ttk.Button(right_btns, text="取消", width=8, command=self.destroy).pack(side="right", padx=3)
        ttk.Button(right_btns, text="保存生效", width=10, style="Accent.TButton", command=self._save_and_close).pack(
            side="right", padx=3
        )

        self.tree.bind("<Double-1>", lambda _e: self._edit_selected())

    def _refresh_tree(self, select_idx: Optional[int] = None):
        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, r in enumerate(self.rules):
            self.tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(idx + 1, r.name, ", ".join(r.keywords), r.target_sheet, "是" if r.has_yield else "否"),
            )
        if select_idx is not None and 0 <= select_idx < len(self.rules):
            self.tree.selection_set(str(select_idx))
            self.tree.see(str(select_idx))

    def _get_selected_index(self) -> Optional[int]:
        sel = self.tree.selection()
        return int(sel[0]) if sel else None

    def _move(self, delta: int):
        idx = self._get_selected_index()
        if idx is None:
            return
        new_idx = idx + delta
        if 0 <= new_idx < len(self.rules):
            self.rules[idx], self.rules[new_idx] = self.rules[new_idx], self.rules[idx]
            self._refresh_tree(new_idx)

    def _open_rule_form(self, rule: Optional[DispatchRule] = None, idx: Optional[int] = None):
        dlg = tk.Toplevel(self)
        dlg.title("编辑规则" if rule else "新增规则")
        _center_window(dlg, self._px(520), self._px(290))
        dlg.resizable(False, False)
        dlg.transient(self)
        dlg.grab_set()

        v_name = tk.StringVar(value=rule.name if rule else "")
        v_kw = tk.StringVar(value=", ".join(rule.keywords) if rule else "")
        v_target = tk.StringVar(value=rule.target_sheet if rule else "")
        v_yield = tk.BooleanVar(value=rule.has_yield if rule else True)

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="规则说明：").grid(row=0, column=0, sticky="w", pady=6)
        ttk.Entry(frm, textvariable=v_name, width=38).grid(row=0, column=1, sticky="ew", pady=6)

        ttk.Label(frm, text="匹配关键词：").grid(row=1, column=0, sticky="w", pady=6)
        ttk.Entry(frm, textvariable=v_kw, width=38).grid(row=1, column=1, sticky="ew", pady=6)
        ttk.Label(frm, text="（多个关键词用英文或中文逗号分隔）", foreground="#666").grid(row=2, column=1, sticky="w")

        ttk.Label(frm, text="目标汇总表名：").grid(row=3, column=0, sticky="w", pady=6)
        ttk.Entry(frm, textvariable=v_target, width=38).grid(row=3, column=1, sticky="ew", pady=6)

        ttk.Checkbutton(frm, text="输出表格包含【收益率】列", variable=v_yield).grid(row=4, column=1, sticky="w", pady=8)

        def on_ok():
            name = v_name.get().strip()
            raw_kw = v_kw.get().replace("，", ",").replace("、", ",")
            kws = [k.strip() for k in raw_kw.split(",") if k.strip()]
            target = v_target.get().strip()
            if not kws or not target:
                messagebox.showwarning("输入不完整", "匹配关键词和目标汇总表名不能为空。", parent=dlg)
                return
            new_rule = DispatchRule(name=name or target, keywords=kws, target_sheet=target, has_yield=v_yield.get())
            if idx is None:
                self.rules.append(new_rule)
                self._refresh_tree(len(self.rules) - 1)
            else:
                self.rules[idx] = new_rule
                self._refresh_tree(idx)
            dlg.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=5, column=0, columnspan=2, sticky="e", pady=10)
        ttk.Button(btns, text="取消", width=8, command=dlg.destroy).pack(side="right", padx=4)
        ttk.Button(btns, text="确定", width=8, command=on_ok).pack(side="right", padx=4)

    def _add_rule(self):
        self._open_rule_form()

    def _edit_selected(self):
        idx = self._get_selected_index()
        if idx is None:
            messagebox.showinfo("提示", "请先选中一条规则。", parent=self)
            return
        self._open_rule_form(self.rules[idx], idx)

    def _delete_selected(self):
        idx = self._get_selected_index()
        if idx is None:
            return
        if messagebox.askyesno("确认删除", f"确定删除规则【{self.rules[idx].name}】吗？", parent=self):
            self.rules.pop(idx)
            self._refresh_tree()

    def _reset_default(self):
        if messagebox.askyesno("恢复默认", "确定恢复为内置默认分表规则吗？", parent=self):
            self.rules = [DispatchRule(**asdict(r)) for r in DEFAULT_RULES]
            self._refresh_tree()

    def _save_and_close(self):
        try:
            saved_path = save_rules(self.rules)
            self.on_save(self.rules)
            messagebox.showinfo("保存成功", f"分表规则已保存至：\n{saved_path}", parent=self)
            self.destroy()
        except Exception as e:
            messagebox.showerror("保存失败", str(e), parent=self)


class ExporterApp(TkinterDnD.Tk):
    def __init__(self, initial_file: Optional[str] = None):
        super().__init__()
        self.title(APP_TITLE)
        self.scale = _get_dpi_scale(self)
        _center_window(self, int(920 * self.scale), int(760 * self.scale))
        self.minsize(int(820 * self.scale), int(640 * self.scale))

        self.rules: List[DispatchRule] = load_rules()
        self.last_output_dir: Optional[str] = None
        self._is_running = False
        self._cancel_event = threading.Event()

        today = datetime.date.today()
        t1_default = next_workday(today)

        self.var_source = tk.StringVar()
        self.var_t_date = tk.StringVar(value=today.strftime("%Y-%m-%d"))
        self.var_t1_date = tk.StringVar(value=t1_default.strftime("%Y-%m-%d"))
        self.var_t_hint = tk.StringVar()
        self.var_t1_hint = tk.StringVar()
        self.var_output = tk.StringVar()
        self.var_folder_preview = tk.StringVar()
        self.var_enable_filter = tk.BooleanVar(value=True)
        self.var_sort_desc = tk.BooleanVar(value=True)
        self.var_auto_ifind = tk.BooleanVar(value=True)

        self._setup_style()
        self._build_ui()
        self._register_dnd()
        self._update_date_hints()

        self.var_t_date.trace_add("write", lambda *_: self._on_t_date_changed())
        self.var_t1_date.trace_add("write", lambda *_: self._update_date_hints())

        if initial_file and os.path.isfile(initial_file):
            self._handle_incoming_file(initial_file)

    def _setup_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except Exception:
            pass
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 14, "bold"), foreground="#1a365d")
        style.configure("Sub.TLabel", font=("Microsoft YaHei UI", 9), foreground="#555555")
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"))

    def _px(self, n: int) -> int:
        return int(round(n * self.scale))

    def _build_ui(self):
        header = ttk.Frame(self, padding=(self._px(16), self._px(10), self._px(16), self._px(4)))
        header.pack(fill="x")
        ttk.Label(header, text="日日盈委外汇总表 · 拖入自动出表工具", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="第 1 步：把保存好的模板 Excel 拖入下方 → 第 2 步：选目标文件夹与日期 → 第 3 步：点一键生成",
            style="Sub.TLabel",
            wraplength=self._px(860),
        ).pack(anchor="w", pady=(2, 0))

        # 拖拽投放区
        drop_outer = ttk.Frame(self, padding=(self._px(16), self._px(6), self._px(16), self._px(4)))
        drop_outer.pack(fill="x")

        self.drop_box = tk.Frame(
            drop_outer,
            bg="#eef6ff",
            highlightbackground="#3b82f6",
            highlightthickness=2,
            padx=self._px(14),
            pady=self._px(12),
        )
        self.drop_box.pack(fill="x")

        self.lbl_drop_main = tk.Label(
            self.drop_box,
            text="📥 请将【每日数据录入模板.xlsx】直接拖入本窗口",
            font=("Microsoft YaHei UI", 11, "bold"),
            fg="#1e40af",
            bg="#eef6ff",
        )
        self.lbl_drop_main.pack()

        self.lbl_drop_sub = tk.Label(
            self.drop_box,
            text="支持 .xlsx / .xlsm · 拖入后不会自动关闭，方便你选择目标文件夹与核对日期",
            font=("Microsoft YaHei UI", 9),
            fg="#475569",
            bg="#eef6ff",
            wraplength=self._px(840),
        )
        self.lbl_drop_sub.pack(pady=(3, 0))

        # 日期与目标文件夹卡片
        card = ttk.LabelFrame(self, text=" 1. 日期与目标文件夹设置 ", padding=self._px(10))
        card.pack(fill="x", padx=self._px(16), pady=self._px(5))
        card.columnconfigure(1, weight=1)

        ttk.Label(card, text="交易日期：").grid(row=0, column=0, sticky="w", pady=4)
        date_row = ttk.Frame(card)
        date_row.grid(row=0, column=1, columnspan=2, sticky="w", padx=6, pady=4)

        ttk.Label(date_row, text="T日：").pack(side="left")
        ttk.Entry(date_row, textvariable=self.var_t_date, width=11).pack(side="left")
        ttk.Label(date_row, textvariable=self.var_t_hint, foreground="#1a56db").pack(side="left", padx=(4, 14))

        ttk.Label(date_row, text="T+1目标工作日：").pack(side="left")
        ttk.Entry(date_row, textvariable=self.var_t1_date, width=11).pack(side="left")
        ttk.Label(date_row, textvariable=self.var_t1_hint, foreground="#1b7f3a").pack(side="left", padx=(4, 0))

        ttk.Label(card, text="目标文件夹：").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(card, textvariable=self.var_output).grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(card, text="选择目录...", width=11, command=self._choose_output).grid(row=1, column=2, pady=4)

        ttk.Label(
            card,
            textvariable=self.var_folder_preview,
            foreground="#475569",
            wraplength=self._px(740),
        ).grid(row=2, column=1, columnspan=2, sticky="w", padx=6, pady=(0, 4))

        opt_frame = ttk.Frame(card)
        opt_frame.grid(row=3, column=1, columnspan=2, sticky="w", padx=4, pady=(4, 0))
        ttk.Checkbutton(
            opt_frame,
            text="生成前自动打开 Excel 加载 iFinD 插件并等待数据计算完毕（推荐）",
            variable=self.var_auto_ifind,
        ).pack(anchor="w")
        ttk.Checkbutton(
            opt_frame,
            text="自动筛选 T+1 头寸（T日存单分销/T+1买卖 + T+1日非存单分销缴款/T+0买卖；N列空默认T+0）",
            variable=self.var_enable_filter,
        ).pack(anchor="w", pady=(2, 0))
        ttk.Checkbutton(
            opt_frame,
            text="每个分区内按【账户名】降序排列（同时自动清除户名前后空格）",
            variable=self.var_sort_desc,
        ).pack(anchor="w", pady=(2, 0))

        # 操作按钮栏
        actions = ttk.Frame(self, padding=(self._px(16), self._px(4)))
        actions.pack(fill="x")

        self.btn_run = ttk.Button(
            actions,
            text="▶ 一键生成 T+1 汇总表",
            style="Accent.TButton",
            width=22,
            command=self._start_export,
        )
        self.btn_run.pack(side="left")

        self.btn_cancel = ttk.Button(
            actions,
            text="■ 取消",
            width=10,
            state="disabled",
            command=self._cancel_export,
        )
        self.btn_cancel.pack(side="left", padx=(self._px(8), 0))

        ttk.Button(
            actions,
            text="查看 / 编辑分表规则",
            width=18,
            command=self._open_rules_editor,
        ).pack(side="left", padx=self._px(10))

        self.btn_open_dir = ttk.Button(
            actions,
            text="打开母文件夹",
            width=14,
            state="disabled",
            command=self._open_output_dir,
        )
        self.btn_open_dir.pack(side="right")

        # 状态提示横幅
        status_wrap = ttk.Frame(self, padding=(self._px(16), self._px(2), self._px(16), self._px(2)))
        status_wrap.pack(fill="x")
        self.lbl_status_banner = tk.Label(
            status_wrap,
            text="状态：等待拖入 Excel 文件...",
            font=("Microsoft YaHei UI", 10, "bold"),
            fg="#334155",
            bg="#f1f5f9",
            anchor="w",
            padx=self._px(10),
            pady=self._px(6),
            wraplength=self._px(840),
            justify="left",
        )
        self.lbl_status_banner.pack(fill="x")

        # 日志区
        log_box = ttk.LabelFrame(self, text=" 2. 运行日志、头寸筛选明细与金额核对 ", padding=self._px(8))
        log_box.pack(fill="both", expand=True, padx=self._px(16), pady=(self._px(4), self._px(12)))

        self.txt_log = tk.Text(
            log_box,
            wrap="word",
            font=("Consolas", 10),
            bg="#fafafa",
            relief="flat",
            padx=6,
            pady=6,
        )
        sb = ttk.Scrollbar(log_box, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        self.txt_log.tag_configure("title", foreground="#1a365d", font=("Microsoft YaHei UI", 10, "bold"))
        self.txt_log.tag_configure("ok", foreground="#1b7f3a", font=("Microsoft YaHei UI", 10, "bold"))
        self.txt_log.tag_configure("warn", foreground="#b45309", font=("Microsoft YaHei UI", 10))
        self.txt_log.tag_configure("err", foreground="#c53030", font=("Microsoft YaHei UI", 10, "bold"))
        self.txt_log.tag_configure("muted", foreground="#666666", font=("Microsoft YaHei UI", 9))
        self.txt_log.tag_configure("normal", foreground="#222222", font=("Microsoft YaHei UI", 10))

        self._log("就绪。请将【每日数据录入模板.xlsx】拖入窗口，选好目标文件夹并核对日期后，点击【一键生成 T+1 汇总表】。\n", "normal")

    def _register_dnd(self):
        """使用 tkinterdnd2 注册整个窗口与拖拽区，100% 稳定不闪退"""
        for widget in (self, self.drop_box, self.lbl_drop_main, self.lbl_drop_sub):
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self._on_drop_event)
            widget.dnd_bind("<<DragEnter>>", self._on_drag_enter)
            widget.dnd_bind("<<DragLeave>>", self._on_drag_leave)

    def _on_drag_enter(self, _event):
        self.drop_box.configure(bg="#dbeafe", highlightbackground="#1d4ed8")
        self.lbl_drop_main.configure(bg="#dbeafe")
        self.lbl_drop_sub.configure(bg="#dbeafe")

    def _on_drag_leave(self, _event):
        if self.var_source.get().strip():
            self.drop_box.configure(bg="#ecfdf5", highlightbackground="#10b981")
            self.lbl_drop_main.configure(bg="#ecfdf5")
            self.lbl_drop_sub.configure(bg="#ecfdf5")
        else:
            self.drop_box.configure(bg="#eef6ff", highlightbackground="#3b82f6")
            self.lbl_drop_main.configure(bg="#eef6ff")
            self.lbl_drop_sub.configure(bg="#eef6ff")

    def _on_drop_event(self, event):
        try:
            raw_paths = list(self.tk.splitlist(event.data))
        except Exception:
            raw_paths = [str(event.data).strip().strip("{}")]

        excel_files = [
            p for p in raw_paths
            if os.path.isfile(p) and os.path.splitext(p)[1].lower() in (".xlsx", ".xlsm")
        ]
        if not excel_files:
            self._on_drag_leave(None)
            messagebox.showwarning("文件类型不支持", "请拖入 Excel 文件（.xlsx 或 .xlsm）。")
            return

        self._handle_incoming_file(excel_files[0])

    def _handle_incoming_file(self, path: str):
        self.var_source.set(path)
        if not self.var_output.get().strip():
            self.var_output.set(os.path.dirname(path))

        fname = os.path.basename(path)
        self.drop_box.configure(bg="#ecfdf5", highlightbackground="#10b981")
        self.lbl_drop_main.configure(text=f"✔ 已拖入：{fname}", fg="#065f46", bg="#ecfdf5")
        self.lbl_drop_sub.configure(text=f"路径：{path}（可重新拖入替换）", fg="#047857", bg="#ecfdf5")

        self._set_status(f"已加载文件【{fname}】，请确认目标文件夹和日期后点击【▶ 一键生成 T+1 汇总表】。", "info")
        self._log(f"\n[已拖入] {path}\n", "ok")

    def _set_status(self, text: str, kind: str = "info"):
        colors = {
            "info": ("#1e40af", "#eff6ff"),
            "running": ("#92400e", "#fef3c7"),
            "done": ("#065f46", "#d1fae5"),
            "warn": ("#9a3412", "#ffedd5"),
            "error": ("#991b1b", "#fee2e2"),
        }
        fg, bg = colors.get(kind, ("#334155", "#f1f5f9"))
        self.lbl_status_banner.configure(text=text, fg=fg, bg=bg)

    def _on_t_date_changed(self):
        td = parse_user_date(self.var_t_date.get())
        if td is not None:
            auto_t1 = next_workday(td)
            self.var_t1_date.set(auto_t1.strftime("%Y-%m-%d"))
        self._update_date_hints()

    def _update_date_hints(self):
        td = parse_user_date(self.var_t_date.get())
        t1d = parse_user_date(self.var_t1_date.get(), ref_date=td)
        if td:
            self.var_t_hint.set(f"({WEEKDAY_CN[td.weekday()]})")
        else:
            self.var_t_hint.set("(格式如 2026-12-25)")

        if t1d:
            prefix = format_date_prefix(t1d)
            folder_name = format_parent_folder_name(t1d)
            self.var_t1_hint.set(f"({WEEKDAY_CN[t1d.weekday()]} · 文件前缀 {prefix})")
            self.var_folder_preview.set(f"↳ 将自动在目标文件夹下新建母文件夹：【{folder_name}】并放入有数据的子表")
        else:
            self.var_t1_hint.set("(格式如 2026-12-28)")
            self.var_folder_preview.set("")

    def _log(self, text: str, tag: str = "normal"):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", text, tag)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _clear_log(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")

    def _choose_output(self):
        path = filedialog.askdirectory(title="选择母文件夹所在的目标文件夹")
        if path:
            self.var_output.set(path)

    def _open_rules_editor(self):
        def on_saved(new_rules: List[DispatchRule]):
            self.rules = new_rules
            self._log(f"\n[配置] 已更新分表规则（共 {len(new_rules)} 条），保存在 {get_rules_path()}\n", "ok")

        RulesEditorDialog(self, self.rules, on_saved)

    def _open_output_dir(self):
        target = self.last_output_dir or self.var_output.get().strip()
        if target and os.path.isdir(target):
            os.startfile(target)

    def _start_export(self):
        src = self.var_source.get().strip()
        out_dir = self.var_output.get().strip()
        t_date = parse_user_date(self.var_t_date.get())
        t1_date = parse_user_date(self.var_t1_date.get(), ref_date=t_date)

        if not src or not os.path.isfile(src):
            messagebox.showwarning("尚未拖入文件", "请先将【每日数据录入模板.xlsx】直接拖入窗口。")
            return
        if t_date is None or t1_date is None:
            messagebox.showwarning("日期格式有误", "请正确填写【T日】和【T+1日】，格式如 2026-12-25 或 12.25。")
            return
        if t1_date <= t_date:
            if not messagebox.askyesno("日期确认", f"T+1日({t1_date}) 不晚于 T日({t_date})，确定继续吗？"):
                return

        date_prefix = format_date_prefix(t1_date)
        if not out_dir:
            out_dir = os.path.dirname(src)
            self.var_output.set(out_dir)

        parent_folder = os.path.join(out_dir, format_parent_folder_name(t1_date))
        self._cancel_event.clear()
        self._is_running = True
        self.btn_run.configure(state="disabled")
        self.btn_cancel.configure(state="normal")
        self._set_status("正在筛选 T+1 头寸并生成子表，如遇卡顿可随时点击【■ 取消】...", "running")
        self._clear_log()
        self._log(
            f"源文件：{src}\n"
            f"T日：{t_date.strftime('%Y-%m-%d')} ({WEEKDAY_CN[t_date.weekday()]})  →  "
            f"T+1目标头寸日：{t1_date.strftime('%Y-%m-%d')} ({WEEKDAY_CN[t1_date.weekday()]})\n"
            f"母文件夹：{parent_folder}\n\n",
            "normal",
        )

        def worker():
            try:
                effective_src = src
                if self.var_auto_ifind.get():
                    def on_progress(msg: str):
                        self.after(0, lambda m=msg: self._on_ifind_progress(m))

                    effective_src, _all_ready, _refresh_msg = refresh_excel_with_ifind(
                        excel_path=src,
                        sheet_name="原数据",
                        timeout_sec=60,
                        progress_cb=on_progress,
                        cancel_event=self._cancel_event,
                    )

                if self._cancel_event.is_set():
                    self.after(0, self._on_export_cancelled)
                    return

                self.after(0, lambda: self._set_status("iFinD 数据已就绪，正在生成 T+1 子表...", "running"))
                report = run_export(
                    source_excel=effective_src,
                    output_dir=out_dir,
                    date_prefix=date_prefix,
                    rules=self.rules,
                    sort_desc_by_account=self.var_sort_desc.get(),
                    enable_t1_filter=self.var_enable_filter.get(),
                    t_date=t_date,
                    t1_date=t1_date,
                )
                if self._cancel_event.is_set():
                    self.after(0, self._on_export_cancelled)
                    return
                self.after(0, lambda: self._on_export_done(report))
            except Exception as exc:
                self.after(0, lambda: self._on_export_error(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _cancel_export(self):
        if self._is_running:
            self._cancel_event.set()
            self.btn_cancel.configure(state="disabled")
            self._set_status("正在取消并安全关闭后台 Excel，请稍候...", "warn")
            self._log("\n[取消] 用户点击了取消，正在中止任务...\n", "warn")

    def _on_export_cancelled(self):
        self._is_running = False
        self.btn_run.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        self._set_status("已取消本次生成，你可以修改表格后重新拖入或再次点击生成。", "warn")
        self._log("[已取消] 本次任务已安全停止。\n", "warn")

    def _on_ifind_progress(self, msg: str):
        self._set_status(msg, "running")
        self._log(f"[iFinD] {msg}\n", "muted")

    def _on_export_done(self, report: ExportReport):
        self._is_running = False
        self.btn_run.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        self.last_output_dir = report.output_dir
        self.btn_open_dir.configure(state="normal")

        folder_base = os.path.basename(report.output_dir)

        self._log(f"========== 输出完成：共生成 {len(report.generated_files)} 个 T+1 子表 ==========\n", "title")
        for idx, f in enumerate(report.generated_files, start=1):
            sec_parts = [
                f"{'常规' if sec == 'NORMAL' else sec}:{cnt}条"
                for sec, cnt in f.section_counts.items()
            ]
            yield_str = "含收益率" if f.has_yield else "无收益率"
            self._log(
                f"  {idx}. {f.file_name}  [{yield_str}]\n"
                f"     命中 {f.raw_count} 笔 → 合并后 {f.merged_count} 行（{'，'.join(sec_parts)}），合计金额：{f.total_amount:,} 万元\n",
                "normal",
            )

        self._log("\n---------- 金额与笔数核对 ----------\n", "title")
        self._log(f"  读取总交易：      {report.total_read_rows} 笔，总金额：{report.total_read_amount:,} 万元\n", "normal")
        if report.filter_enabled:
            self._log(
                f"  已自动排除非T+1： {len(report.filtered_out_rows)} 笔，金额：{report.filtered_out_amount:,} 万元\n",
                "muted",
            )
        self._log(f"  纳入 T+1 头寸：   {report.total_raw_rows} 笔，总金额：{report.total_raw_amount:,} 万元\n", "normal")
        self._log(f"  已导出子表合计：  {report.total_output_rows} 行，总金额：{report.total_output_amount:,} 万元\n", "normal")
        if report.unmatched_rows:
            self._log(
                f"  未匹配（漏分）：  {len(report.unmatched_rows)} 笔，总金额：{report.unmatched_amount:,} 万元\n",
                "err",
            )
        if report.amount_balanced and not report.unmatched_rows:
            self._log("  ✔ 核对通过：纳入 T+1 头寸总金额与各导出子表总金额完全一致！\n", "ok")
        elif report.amount_balanced:
            self._log("  ⚠ 金额守恒，但存在未匹配规则的漏分记录，请人工核查下方明细！\n", "err")
        else:
            self._log("  ✘ 金额核对不一致，请检查原始数据！\n", "err")

        if report.filtered_out_rows:
            self._log(f"\n---------- 已自动排除的非 T+1 头寸明细（共 {len(report.filtered_out_rows)} 笔） ----------\n", "title")
            for item in report.filtered_out_rows:
                r = item.row
                d_str = r.trade_date.strftime("%m.%d") if r.trade_date else "无日期"
                self._log(
                    f"  - 第{r.row_num}行 | {d_str} | {r.product} | {r.direction} | {r.bond_code} | "
                    f"{r.amount:,}万 → 排除原因：{item.reason}\n",
                    "muted",
                )

        if report.unmatched_rows:
            self._log("\n---------- ⚠ 漏分预警（未命中任何分表规则，需人工兜底） ----------\n", "err")
            for u in report.unmatched_rows:
                self._log(
                    f"  - 原数据第 {u.row_num} 行 | 账户：{u.product} | 代码：{u.bond_code} | "
                    f"金额：{u.amount:,} 万元 | 备注：{u.remark}\n",
                    "err",
                )

        if report.warnings:
            self._log(f"\n---------- 提示与数据异常预警（共 {len(report.warnings)} 条） ----------\n", "warn")
            for w in report.warnings:
                self._log(f"  ! {w}\n", "warn")

        if not report.unmatched_rows and not report.warnings:
            self._set_status(
                f"✔ 输出完成！共生成 {len(report.generated_files)} 个子表，已保存至【{folder_base}】",
                "done",
            )
            messagebox.showinfo(
                "输出完成",
                f"输出完成！\n\n"
                f"已生成 {len(report.generated_files)} 个 T+1（{report.date_prefix}）子表\n"
                f"纳入 T+1 头寸：{report.total_raw_rows} 笔（{report.total_output_amount:,} 万元）\n"
                f"自动排除非 T+1：{len(report.filtered_out_rows)} 笔\n\n"
                f"母文件夹路径：\n{report.output_dir}",
            )
        else:
            self._set_status(
                f"⚠ 输出完成（有 {len(report.unmatched_rows)} 条漏分 / {len(report.warnings)} 条预警，请查看下方日志）",
                "warn",
            )
            messagebox.showwarning(
                "输出完成（请查看预警）",
                f"输出完成！已生成 {len(report.generated_files)} 个子表，\n"
                f"但存在 {len(report.unmatched_rows)} 条漏分记录、{len(report.warnings)} 条预警，\n"
                f"请在下方日志区核查！\n\n母文件夹路径：\n{report.output_dir}",
            )

    def _on_export_error(self, exc: Exception):
        self._is_running = False
        self.btn_run.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        self._set_status(f"✘ 输出失败：{exc}", "error")
        self._log(f"\n[错误] 导出失败：{exc}\n", "err")
        messagebox.showerror("导出失败", str(exc))


def main():
    _enable_high_dpi()
    initial_file = sys.argv[1] if len(sys.argv) > 1 else None
    app = ExporterApp(initial_file=initial_file)
    app.mainloop()


if __name__ == "__main__":
    main()
