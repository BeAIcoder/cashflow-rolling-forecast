#!/usr/bin/env python3
"""现金流滚动预测自动填报 · 图形界面。

2026-10-28 优化版（相对旧版）：
1. 引擎运行输出实时进日志框（stdout/stderr 重定向 + 按行着色：警告橙、错误红、提示蓝）
2. 手动指定区补「上月上报版」「当期资金计划」入口，与 CLI --prev-template/--funding-plan 对齐
3. 完成弹窗改为结果摘要对话框：M03 四项桥接表、流水计数、滚动格数、资金计划刷新、警告清单，
   带「打开报告 / 打开输出目录」按钮
4. 「扫描数据源目录」改用引擎的发现函数，显示每个角色将实际使用的文件（含"已填报被排除"等原因）
5. 实际月份与模板联动：读模板最后一个"N月实际"列，不符时即时提示（跨月补跑防呆）
6. 体验：目录/参数记忆（.gui_config.json）、高级选项可折叠、清空日志、失败提示友好化
"""
from __future__ import annotations

import json
import os
import queue
import re
import sys
import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
import tkinter as tk

from cashflow_autofill import (
    DEFAULT_INCOME_POLICY,
    DEFAULT_OPERATOR_LEDGER_KEYWORDS,
    DEFAULT_OWNER_LEDGER_KEYWORDS,
    INCOME_POLICY_LABELS,
    RunConfig,
    default_actual_month,
    discover_source_files,
    get_app_base_dir,
    run_autofill,
    select_prediction_sheet,
)
from cashflow_file_discovery import TOOL_OUTPUT_MARKERS

INCOME_POLICY_OPTIONS = {label: key for key, label in INCOME_POLICY_LABELS.items()}

CONFIG_PATH = get_app_base_dir() / ".gui_config.json"

REQUIRED_FILE_HINTS = [
    ("银行辅助明细账", "xlsx/xls", "必选，银行流水数据来源（导出名缺\"银行存款\"也能识别）"),
    ("其他货币资金辅助明细账", "xlsx/xls", "推荐，POS商户收款/手续费，与银行账合并取数"),
    ("现金流量滚动预测模板", "xlsx", "必选，当期填报目标（公司下发的空白模板）"),
    ("上月上报版", "xlsx", "必选，计划列滚动来源；文件名须含\"上报版\"，不能含\"已填报\""),
    ("凭证列表", "xlsx/xls", "可选，辅助分类核验"),
    ("M03_现金流量表", "xlsx/xls", "可选，对账基准，放进即自动生效"),
    ("当期资金计划", "xlsx/xls", "可选，刷新当月主表计划列与副表当月列"),
    ("分类规则列表.csv", "csv", "用项目根目录的权威版即可，不要放进月份目录"),
]

WELCOME_TEXT = (
    "欢迎使用现金流滚动预测自动填报工具！\n\n"
    "使用步骤：\n"
    "1. 选择数据源目录（含银行辅助账、当月模板、上月上报版等）\n"
    "2. 点「扫描数据源目录」，确认各角色文件识别正确\n"
    "3. 选择输出目录，确认实际月份（默认当月；跨月补跑要手改）\n"
    "4. 点击「开始自动填报」，完成后在看结果摘要\n\n"
    "运行过程的识别、分类、滚动、对账信息会实时显示在下方日志中。"
)


# ---------------------------------------------------------------- 日志重定向

class QueueWriter:
    """行缓冲的 stdout/stderr 替身：完整行入队，供日志框消费。"""

    def __init__(self, target: "queue.Queue[str]") -> None:
        self.target = target
        self.buffer = ""

    def write(self, text: str) -> int:
        self.buffer += text
        while "\n" in self.buffer:
            line, self.buffer = self.buffer.split("\n", 1)
            self.target.put(line)
        return len(text)

    def flush(self) -> None:
        if self.buffer.strip():
            self.target.put(self.buffer)
            self.buffer = ""


# ---------------------------------------------------------------- 工具函数

def detect_template_actual_month(template_path: Path | None) -> int | None:
    """读取模板第4行最后一个「N月实际」列标题，返回月份数字（读不到返回 None）。"""
    if not template_path or not Path(template_path).exists():
        return None
    try:
        from openpyxl import load_workbook

        workbook = load_workbook(Path(template_path), data_only=True, read_only=True)
        try:
            worksheet = select_prediction_sheet(workbook)
            last: int | None = None
            for column in range(1, worksheet.max_column + 1):
                value = worksheet.cell(row=4, column=column).value
                if isinstance(value, str):
                    match = re.match(r"(\d+)月实际", value.strip())
                    if match:
                        last = int(match.group(1))
            return last
        finally:
            workbook.close()
    except Exception:
        return None


def fmt_amount(value) -> str:
    try:
        return f"{float(value):,.2f}"
    except (TypeError, ValueError):
        return "—"


# ---------------------------------------------------------------- 主界面

class CashflowAutofillGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("现金流滚动预测自动填报")
        self.geometry("1120x880")
        self.minsize(1000, 780)

        self.base_dir = get_app_base_dir()
        self.log_queue: "queue.Queue[str]" = queue.Queue()
        self.result_queue: "queue.Queue[tuple[str, object]]" = queue.Queue()
        self._stdout_backup = sys.stdout
        self._stderr_backup = sys.stderr
        self._advanced_open = False

        self._load_config()
        self._build_vars()
        self._build_ui()
        self._install_log_redirect()
        self._poll_log()
        self._scan_source_dir()
        self.log(WELCOME_TEXT)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------ 配置记忆

    def _load_config(self) -> None:
        self._config: dict = {}
        try:
            if CONFIG_PATH.exists():
                self._config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        except Exception:
            self._config = {}

    def _save_config(self) -> None:
        try:
            data = {
                "source_dir": self.source_dir_var.get(),
                "output_dir": self.output_dir_var.get(),
                "actual_month": self.actual_month_var.get(),
                "income_policy": self.income_policy_var.get(),
                "include": self.include_var.get(),
                "exclude": self.exclude_var.get(),
                "owner": self.owner_var.get(),
                "operator": self.operator_var.get(),
                "shared_rules": self.shared_rules_var.get(),
                "advanced_open": self._advanced_open,
            }
            CONFIG_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
        except Exception:
            pass

    # ------------------------------------------------ 变量

    def _build_vars(self) -> None:
        cfg = self._config
        self.source_dir_var = tk.StringVar(value=cfg.get("source_dir") or str(self.base_dir / "数据源"))
        self.output_dir_var = tk.StringVar(value=cfg.get("output_dir") or str(self.base_dir / "output"))
        self.bank_file_var = tk.StringVar()
        self.template_file_var = tk.StringVar()
        self.rules_file_var = tk.StringVar()
        self.prev_template_var = tk.StringVar()
        self.funding_plan_var = tk.StringVar()
        self.actual_month_var = tk.StringVar(value=cfg.get("actual_month") or str(default_actual_month()))
        self.income_policy_var = tk.StringVar(
            value=cfg.get("income_policy") or INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY]
        )
        self.include_var = tk.StringVar(value=cfg.get("include", ""))
        self.exclude_var = tk.StringVar(value=cfg.get("exclude", ""))
        self.owner_var = tk.StringVar(value=cfg.get("owner") or ",".join(DEFAULT_OWNER_LEDGER_KEYWORDS))
        self.operator_var = tk.StringVar(value=cfg.get("operator") or ",".join(DEFAULT_OPERATOR_LEDGER_KEYWORDS))
        self.status_var = tk.StringVar(value="就绪")
        self.shared_rules_var = tk.BooleanVar(value=bool(cfg.get("shared_rules", True)))
        self._advanced_open = bool(cfg.get("advanced_open", False))
        # 模板/月份变化时刷新防呆提示
        self.template_file_var.trace_add("write", lambda *_: self._update_month_hint())
        self.actual_month_var.trace_add("write", lambda *_: self._update_month_hint())

    # ------------------------------------------------ 界面

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        header = ttk.Frame(root)
        header.pack(fill="x")
        ttk.Label(header, text="现金流滚动预测自动填报", font=("Microsoft YaHei UI", 16, "bold")).pack(side="left")
        ttk.Button(header, text="数据源文件说明", command=self._show_file_help).pack(side="right")
        ttk.Button(header, text="费用分类与抵消规则", command=self._open_rules_doc).pack(side="right", padx=(0, 8))

        # ① 数据源与输出 + 扫描结果
        paths = ttk.LabelFrame(root, text="数据源与输出", padding=10)
        paths.pack(fill="x", pady=(12, 0))
        self._dir_row(paths, 0, "数据源目录", self.source_dir_var, self.pick_source_dir)
        self._dir_row(paths, 1, "输出目录", self.output_dir_var, self.pick_output_dir)

        scan_frame = ttk.Frame(paths)
        scan_frame.grid(row=2, column=0, columnspan=3, sticky="nsew", pady=(6, 0))
        ttk.Button(scan_frame, text="扫描数据源目录", command=self._scan_source_dir).pack(anchor="w")
        self.scan_text = tk.Text(scan_frame, height=9, wrap="word", font=("Microsoft YaHei UI", 9),
                                 background="#f8fafc", relief="solid", borderwidth=1, state="disabled")
        self.scan_text.pack(fill="x", expand=True, pady=(6, 0))
        paths.columnconfigure(1, weight=1)

        # ② 手动指定文件
        overrides = ttk.LabelFrame(root, text="手动指定文件（留空则自动识别）", padding=10)
        overrides.pack(fill="x", pady=(12, 0))
        self._file_row(overrides, 0, "银行辅助账", self.bank_file_var, self.pick_bank_file)
        self._file_row(overrides, 1, "当月模板", self.template_file_var, self.pick_template_file)
        self._file_row(overrides, 2, "上月上报版", self.prev_template_var, self.pick_prev_template)
        self._file_row(overrides, 3, "当期资金计划", self.funding_plan_var, self.pick_funding_plan)
        self._file_row(overrides, 4, "分类规则CSV", self.rules_file_var, self.pick_rules_file)
        ttk.Label(overrides, justify="left", foreground="#64748b", wraplength=900,
                  text="提示：上月上报版文件名含\"已填报\"时不会被自动识别，请在此手动指定，或把文件改名为含\"上报版\"的名字。").grid(
            row=5, column=1, columnspan=3, sticky="w", pady=(4, 0))

        # ③ 填报参数
        options = ttk.LabelFrame(root, text="填报参数", padding=10)
        options.pack(fill="x", pady=(12, 0))
        row0 = ttk.Frame(options)
        row0.pack(fill="x")
        ttk.Label(row0, text="实际月份").pack(side="left")
        self.actual_month_entry = ttk.Entry(row0, textvariable=self.actual_month_var, width=6)
        self.actual_month_entry.pack(side="left", padx=(8, 24))
        self.actual_month_entry.bind("<FocusOut>", lambda *_: self._update_month_hint())
        self.actual_month_entry.bind("<KeyRelease>", lambda *_: self._update_month_hint())
        ttk.Label(row0, text="收入口径").pack(side="left")
        ttk.Combobox(
            row0,
            textvariable=self.income_policy_var,
            values=list(INCOME_POLICY_OPTIONS),
            state="readonly",
            width=30,
        ).pack(side="left", padx=(8, 0))
        self.month_hint_var = tk.StringVar(value="")
        ttk.Label(options, textvariable=self.month_hint_var, justify="left", wraplength=900).pack(
            fill="x", pady=(6, 0))

        # ④ 高级选项（可折叠）
        self.advanced_title = ttk.LabelFrame(root, text="高级选项", padding=10)
        self.advanced_title.pack(fill="x", pady=(12, 0))
        toggle_row = ttk.Frame(self.advanced_title)
        toggle_row.pack(fill="x")
        self.advanced_toggle_btn = ttk.Button(
            toggle_row, text="▸ 展开高级选项（账簿过滤 / 甲乙方关键字 / 共享规则）", command=self._toggle_advanced
        )
        self.advanced_toggle_btn.pack(anchor="w")
        self.advanced_body = ttk.Frame(self.advanced_title)
        adv_grid = ttk.Frame(self.advanced_body)
        adv_grid.pack(fill="x")
        ttk.Label(adv_grid, text="仅包含账簿关键字").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(adv_grid, textvariable=self.include_var).grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="排除账簿关键字").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(adv_grid, textvariable=self.exclude_var).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="甲方账簿关键字").grid(row=0, column=2, sticky="w", padx=(20, 0), pady=4)
        ttk.Entry(adv_grid, textvariable=self.owner_var).grid(row=0, column=3, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="乙方账簿关键字").grid(row=1, column=2, sticky="w", padx=(20, 0), pady=4)
        ttk.Entry(adv_grid, textvariable=self.operator_var).grid(row=1, column=3, sticky="ew", padx=(8, 0), pady=4)
        ttk.Checkbutton(
            self.advanced_body,
            text="接入共享规则库 rules_shared（已默认开启；取消勾选可关闭，回到 一级规则→CSV规则 旧口径）",
            variable=self.shared_rules_var,
        ).pack(anchor="w", pady=(8, 0))
        adv_grid.columnconfigure(1, weight=1)
        adv_grid.columnconfigure(3, weight=1)
        if self._advanced_open:
            self._toggle_advanced()

        # ⑤ 操作按钮
        actions = ttk.Frame(root)
        actions.pack(fill="x", pady=(12, 0))
        self.run_button = ttk.Button(actions, text="开始自动填报", command=self.start_run)
        self.run_button.pack(side="left")
        ttk.Button(actions, text="恢复默认", command=self.reset_defaults).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="打开输出目录", command=self._open_output_dir).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="清空日志", command=self._clear_log).pack(side="left", padx=(8, 0))
        ttk.Label(actions, textvariable=self.status_var).pack(side="right")

        # ⑥ 运行日志
        logs = ttk.LabelFrame(root, text="运行日志", padding=10)
        logs.pack(fill="both", expand=True, pady=(12, 0))
        self.log_box = scrolledtext.ScrolledText(logs, wrap="word", font=("Consolas", 10))
        self.log_box.pack(fill="both", expand=True)
        self.log_box.tag_config("warn", foreground="#b45309")
        self.log_box.tag_config("error", foreground="#b91c1c")
        self.log_box.tag_config("info", foreground="#1d4ed8")
        self.log_box.tag_config("ok", foreground="#047857")

    def _toggle_advanced(self) -> None:
        self._advanced_open = not self._advanced_open
        if self._advanced_open:
            self.advanced_body.pack(fill="x", pady=(8, 0))
            self.advanced_toggle_btn.config(text="▾ 收起高级选项")
        else:
            self.advanced_body.pack_forget()
            self.advanced_toggle_btn.config(text="▸ 展开高级选项（账簿过滤 / 甲乙方关键字 / 共享规则）")

    # ------------------------------------------------ 行构建助手

    def _dir_row(self, parent, row: int, label: str, var: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, width=12, anchor="w").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=6)
        ttk.Button(parent, text="选择目录", command=command).grid(row=row, column=2, sticky="ew", pady=6)
        parent.columnconfigure(1, weight=1)

    def _file_row(self, parent, row: int, label: str, var: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, width=12, anchor="w").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=6)
        ttk.Button(parent, text="浏览", command=command).grid(row=row, column=2, sticky="ew", pady=6)
        ttk.Button(parent, text="清空", command=lambda v=var: (v.set(""), self._scan_source_dir())).grid(
            row=row, column=3, sticky="ew", padx=(8, 0), pady=6
        )
        parent.columnconfigure(1, weight=1)

    # ------------------------------------------------ 选择器

    def pick_source_dir(self) -> None:
        value = filedialog.askdirectory(initialdir=self.source_dir_var.get() or str(self.base_dir))
        if value:
            self.source_dir_var.set(value)
            self._scan_source_dir()

    def pick_output_dir(self) -> None:
        value = filedialog.askdirectory(initialdir=self.output_dir_var.get() or str(self.base_dir))
        if value:
            self.output_dir_var.set(value)

    def pick_bank_file(self) -> None:
        self._pick_file(self.bank_file_var, "选择银行辅助明细账")

    def pick_template_file(self) -> None:
        self._pick_file(self.template_file_var, "选择当月滚动预测模板")

    def pick_prev_template(self) -> None:
        self._pick_file(self.prev_template_var, "选择上月上报版模板")

    def pick_funding_plan(self) -> None:
        self._pick_file(self.funding_plan_var, "选择当期资金计划")

    def pick_rules_file(self) -> None:
        value = filedialog.askopenfilename(title="选择分类规则 CSV", filetypes=[("CSV 文件", "*.csv")])
        if value:
            self.rules_file_var.set(value)
            self._scan_source_dir()

    def _pick_file(self, var: tk.StringVar, title: str) -> None:
        value = filedialog.askopenfilename(title=title, filetypes=[("Excel 文件", "*.xlsx *.xls")])
        if value:
            var.set(value)
            self._scan_source_dir()

    # ------------------------------------------------ 扫描（与引擎同一套发现逻辑）

    def _scan_source_dir(self) -> None:
        source_dir = self.source_dir_var.get().strip()
        if not source_dir or not Path(source_dir).is_dir():
            self._set_scan_text("目录不存在，请选择有效的数据源目录", color="error")
            return
        try:
            files = discover_source_files(
                base_dir=self.base_dir,
                source_dir=Path(source_dir),
                bank_file=Path(self.bank_file_var.get()) if self.bank_file_var.get().strip() else None,
                template_file=Path(self.template_file_var.get()) if self.template_file_var.get().strip() else None,
                rules_file=Path(self.rules_file_var.get()) if self.rules_file_var.get().strip() else None,
                prev_template_file=Path(self.prev_template_var.get()) if self.prev_template_var.get().strip() else None,
                funding_plan_file=Path(self.funding_plan_var.get()) if self.funding_plan_var.get().strip() else None,
            )
        except FileNotFoundError as exc:
            self._set_scan_text(
                f"扫描失败：{exc}\n请检查必选文件是否已放入数据源目录，或用「手动指定文件」覆盖。",
                color="error",
            )
            self._update_month_hint()
            return

        lines: list[tuple[str, str]] = []  # (文本, 颜色tag)
        lines.append((f"✓ 当月模板：{files.template_file.name}", "ok"))
        if files.prev_template_file:
            lines.append((f"✓ 上月上报版：{files.prev_template_file.name}", "ok"))
        else:
            lines.append(("✗ 上月上报版：未找到 —— 计划列不会滚动填充", "warn"))
            excluded = [
                p.name
                for p in sorted(Path(source_dir).glob("*.xlsx"))
                if "现金流量" in p.name and "滚动预测" in p.name
                and any(marker in p.name for marker in TOOL_OUTPUT_MARKERS)
            ]
            if excluded:
                lines.append((
                    f"    （{'、'.join(excluded)} 含工具输出标记，不会被当作上月模板；"
                    "请改名为含\"上报版\"的文件名，或在「手动指定文件」中指定）",
                    "warn",
                ))
        lines.append((f"✓ 银行辅助账：{files.bank_file.name}", "ok"))
        optional = [
            ("其他货币资金辅助账", files.other_funds_file),
            ("凭证列表", files.voucher_file),
            ("M03 现金流量表", files.m03_file),
            ("当期资金计划", files.funding_plan_file),
        ]
        for name, path in optional:
            if path:
                lines.append((f"✓ {name}：{path.name}", "ok"))
            else:
                lines.append((f"- {name}：未提供（{'POS在途/手续费有差异风险' if '货币' in name else '可选'}）", "warn" if "货币" in name else "info"))
        if files.rules_file:
            lines.append((f"✓ 分类规则：{files.rules_file.name}", "ok"))
        else:
            lines.append(("— 分类规则 CSV：未提供，使用内置一级规则 + 共享规则库（基准见「费用分类与抵消规则」按钮打开的文档）", "info"))
        self._set_scan_text("识别结果（与运行时的实际取用一致）：\n" + "\n".join(t for t, _ in lines),
                            colors=[c for _, c in lines])
        self._update_month_hint()

    def _set_scan_text(self, text: str, color: str | None = None, colors: list[str] | None = None) -> None:
        self.scan_text.configure(state="normal")
        self.scan_text.delete("1.0", "end")
        if colors:
            body = text.split("\n", 1)[1] if text.startswith("识别结果") else text
            head = text[: len(text) - len(body)] if body != text else ""
            if head:
                self.scan_text.insert("end", head)
            for line, tag in zip(body.split("\n"), colors):
                self.scan_text.insert("end", line + "\n", tag)
        else:
            self.scan_text.insert("end", text, color or "")
        self.scan_text.configure(state="disabled")

    # ------------------------------------------------ 实际月份防呆

    def _update_month_hint(self) -> None:
        template = self.template_file_var.get().strip()
        if not template:
            try:
                from cashflow_file_discovery import resolve_template_file

                template = str(resolve_template_file(None, self.base_dir, Path(self.source_dir_var.get().strip())))
            except Exception:
                template = ""
        month_text = detect_template_actual_month(Path(template)) if template else None
        try:
            current = int(self.actual_month_var.get().strip())
        except (ValueError, AttributeError):
            self.month_hint_var.set("⚠ 实际月份必须是 1–12 的数字")
            return
        if month_text is None:
            self.month_hint_var.set("（未能读取模板实际列，跳过月份校验）")
        elif month_text == current:
            self.month_hint_var.set(f"✓ 模板最后实际列为 {month_text}月实际，与实际月份一致")
        else:
            self.month_hint_var.set(
                f"⚠ 模板最后实际列是 {month_text}月实际，当前实际月份填的是 {current}——"
                "若在跨月补跑（如 11 月补填 10 月）请确认无误，否则本月实际不会回填"
            )

    # ------------------------------------------------ 日志

    def _install_log_redirect(self) -> None:
        sys.stdout = QueueWriter(self.log_queue)
        sys.stderr = QueueWriter(self.log_queue)

    def _poll_log(self) -> None:
        try:
            while True:
                line = self.log_queue.get_nowait()
                self._append_log_line(line)
        except queue.Empty:
            pass
        # 工作线程的结果经队列回投，由主线程消费（避免跨线程调用 tkinter）
        try:
            while True:
                kind, payload = self.result_queue.get_nowait()
                if kind == "success":
                    self._success(payload)
                else:
                    self._failure(payload)
        except queue.Empty:
            pass
        self.after(120, self._poll_log)

    def _append_log_line(self, line: str) -> None:
        tag = ""
        if line.startswith("[数据完整性]") or "⚠" in line or "警告" in line or line.startswith("✗"):
            tag = "warn"
        elif line.startswith("提示") or line.startswith("[资金计划]"):
            tag = "info"
        elif "Traceback" in line or line.startswith("Error") or "失败" in line:
            tag = "error"
        elif line.startswith("✓") or "完成" in line or "对平" in line:
            tag = "ok"
        self.log_box.insert("end", line + "\n", tag)
        self.log_box.see("end")

    def log(self, message: str) -> None:
        for line in str(message).split("\n"):
            self.log_queue.put(line)

    def _clear_log(self) -> None:
        self.log_box.delete("1.0", "end")

    # ------------------------------------------------ 运行

    def start_run(self) -> None:
        try:
            income_policy_label = self.income_policy_var.get().strip() or INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY]
            actual_month = int(self.actual_month_var.get().strip())
            if not 1 <= actual_month <= 12:
                raise ValueError("实际月份必须是 1–12 的数字")
            config = RunConfig(
                base_dir=self.base_dir,
                source_dir=Path(self.source_dir_var.get().strip() or (self.base_dir / "数据源")).resolve(),
                output_dir=Path(self.output_dir_var.get().strip() or (self.base_dir / "output")).resolve(),
                bank_file=Path(self.bank_file_var.get()).resolve() if self.bank_file_var.get().strip() else None,
                template_file=Path(self.template_file_var.get()).resolve() if self.template_file_var.get().strip() else None,
                rules_file=Path(self.rules_file_var.get()).resolve() if self.rules_file_var.get().strip() else None,
                actual_month=actual_month,
                income_policy=INCOME_POLICY_OPTIONS.get(income_policy_label, DEFAULT_INCOME_POLICY),
                ledger_include=split_keywords(self.include_var.get()),
                ledger_exclude=split_keywords(self.exclude_var.get()),
                owner_ledger_keywords=split_keywords(self.owner_var.get()) or list(DEFAULT_OWNER_LEDGER_KEYWORDS),
                operator_ledger_keywords=split_keywords(self.operator_var.get()) or list(DEFAULT_OPERATOR_LEDGER_KEYWORDS),
                use_shared_rules=self.shared_rules_var.get(),
                prev_template_file=Path(self.prev_template_var.get()).resolve() if self.prev_template_var.get().strip() else None,
                funding_plan_file=Path(self.funding_plan_var.get()).resolve() if self.funding_plan_var.get().strip() else None,
            )
        except Exception as exc:
            messagebox.showerror("参数错误", str(exc))
            return

        self.run_button.config(state="disabled")
        self.status_var.set("处理中...")
        self.log("=" * 30 + " 开始执行自动填报 " + "=" * 30)
        threading.Thread(target=self._worker, args=(config,), daemon=True).start()

    def _worker(self, config: RunConfig) -> None:
        try:
            result = run_autofill(config)
            self.result_queue.put(("success", result))
        except Exception:
            self.result_queue.put(("failure", traceback.format_exc()))

    # ------------------------------------------------ 完成 / 失败

    def _success(self, result) -> None:
        self.run_button.config(state="normal")
        self.status_var.set("处理完成")

        roll = getattr(result, "roll_forward_summary", {}) or {}
        roll_warning = roll.get("warning", "")
        classified = result.classified_df
        total = len(classified)
        excluded = int((classified["row_key"] == "EXCLUDE").sum())
        unclassified = int(classified["row_key"].isna().sum())
        classified_ok = total - excluded - unclassified
        funding = roll.get("funding_plan", {}) or {}
        funding_changes = funding.get("changes", {}) or {}
        funding_main = len(funding_changes.get("主表", []))
        funding_sub = len(funding_changes.get("副表", []))

        self.log(f"回填列：{result.actual_column_name}")
        if roll_warning:
            self.log(roll_warning)
        else:
            self.log(
                "计划列滚动填充完成: "
                f"主表{roll.get('cells_main', 0)}格, 月末应收{roll.get('cells_receivable_end', 0)}格, "
                f"副表{roll.get('cells_subtable', 0)}格"
            )
        self.log(f"流水 {total} 条：分类 {classified_ok} / 排除 {excluded} / 未分类 {unclassified}")
        self.log(f"已生成工作簿：{result.workbook_output}")
        self.log(f"已生成复核工作簿：{result.audit_output}")
        self.log(f"已生成报告：{result.report_output}")
        if roll_warning:
            messagebox.showwarning("完成（有警告）", f"{roll_warning}\n\n详见日志与报告。")
        self._show_result_dialog(result, roll, total, classified_ok, excluded, unclassified,
                                 funding_main, funding_sub)

    def _failure(self, error_text: str) -> None:
        self.run_button.config(state="normal")
        self.status_var.set("处理失败")
        self.log("运行失败：")
        for line in error_text.rstrip().split("\n"):
            self.log(line)
        brief = error_text.rstrip().split("\n")[-1] or "未知错误"
        messagebox.showerror("处理失败", f"{brief}\n\n完整信息见运行日志。")

    # ------------------------------------------------ 结果摘要对话框

    def _show_result_dialog(self, result, roll: dict, total, classified_ok, excluded, unclassified,
                            funding_main, funding_sub) -> None:
        dialog = tk.Toplevel(self)
        dialog.title("填报完成 · 结果摘要")
        dialog.geometry("760x620")
        dialog.minsize(700, 560)
        dialog.transient(self)

        frame = ttk.Frame(dialog, padding=14)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="✅ 自动填报完成", font=("Microsoft YaHei UI", 14, "bold")).pack(anchor="w")
        summary = (
            f"回填列：{result.actual_column_name}    "
            f"流水：{total} 条（分类 {classified_ok} / 排除 {excluded} / 未分类 {unclassified}）"
        )
        ttk.Label(frame, text=summary, wraplength=700).pack(anchor="w", pady=(6, 0))

        roll_warning = roll.get("warning", "")
        roll_text = (
            f"⚠ {roll_warning}" if roll_warning else
            f"计划列滚动：主表 {roll.get('cells_main', 0)} 格、副表 {roll.get('cells_subtable', 0)} 格、"
            f"月末应收 {roll.get('cells_receivable_end', 0)} 格"
        )
        ttk.Label(frame, text=roll_text, wraplength=700, foreground="#b45309" if roll_warning else "#1f2937").pack(
            anchor="w", pady=(4, 0))

        funding = roll.get("funding_plan", {}) or {}
        if funding.get("applied"):
            funding_text = f"资金计划：{funding.get('month')}月计划刷新 主表 {funding_main} 项、副表 {funding_sub} 项"
        elif funding.get("file"):
            funding_text = f"资金计划：{funding.get('month')}月计划与现值一致，无变更"
        else:
            funding_text = "资金计划：未提供（计划列保持滚动值）"
        ttk.Label(frame, text=funding_text, wraplength=700).pack(anchor="w", pady=(4, 0))

        # M03 四项桥接表
        ttk.Label(frame, text="M03 现金流量表对账（分项桥接，差异应全为 0）",
                  font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(12, 4))
        columns = ("item", "tool", "m03", "diff")
        tree = ttk.Treeview(frame, columns=columns, show="headings", height=5)
        tree.heading("item", text="对账项")
        tree.heading("tool", text="工具（元）")
        tree.heading("m03", text="M03（元）")
        tree.heading("diff", text="差异（元）")
        tree.column("item", width=280)
        tree.column("tool", width=140, anchor="e")
        tree.column("m03", width=140, anchor="e")
        tree.column("diff", width=100, anchor="e")

        bridge = (roll.get("m03_reconcile", {}) or {}).get("bridge", []) or []
        if bridge:
            for row in bridge:
                diff = row.get("diff")
                diff_text = f"{diff:,.2f}" if isinstance(diff, (int, float)) else "—"
                # M03 侧无数据（None）按报告口径不算差异，不标警
                mark = " ⚠" if isinstance(diff, (int, float)) and abs(diff) >= 0.01 else ""
                tree.insert("", "end", values=(row.get("item", ""), fmt_amount(row.get("tool")),
                                               fmt_amount(row.get("m03")), diff_text + mark))
        else:
            tree.insert("", "end", values=("（M03 未提供，未做对账）", "—", "—", "—"))
        tree.pack(fill="x")

        # 警告清单
        warnings = [msg for msg in (roll.get("completeness", {}) or {}).values()
                    if "未提供" in msg or "不完整" in msg]
        if roll_warning:
            warnings.insert(0, roll_warning)
        if warnings:
            ttk.Label(frame, text="⚠ 警告（处理建议见 注意事项.md）", font=("Microsoft YaHei UI", 10, "bold"),
                      foreground="#b45309").pack(anchor="w", pady=(12, 4))
            warn_box = scrolledtext.ScrolledText(frame, height=6, wrap="word", font=("Microsoft YaHei UI", 9))
            warn_box.pack(fill="both", expand=True)
            for w in warnings:
                warn_box.insert("end", "• " + w + "\n")
            warn_box.configure(state="disabled")

        # 输出文件与操作
        ttk.Label(frame, text="输出文件", font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w", pady=(12, 4))
        ttk.Label(frame, text=str(result.report_output), wraplength=700, foreground="#1d4ed8").pack(anchor="w")

        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(14, 0))
        ttk.Button(buttons, text="打开报告", command=lambda: self._open_path(result.report_output)).pack(side="left")
        ttk.Button(buttons, text="打开工作簿", command=lambda: self._open_path(result.workbook_output)).pack(
            side="left", padx=(8, 0))
        ttk.Button(buttons, text="打开输出目录", command=self._open_output_dir).pack(side="left", padx=(8, 0))
        ttk.Button(buttons, text="关闭", command=dialog.destroy).pack(side="right")

    # ------------------------------------------------ 其他

    def _open_path(self, path) -> None:
        try:
            os.startfile(str(path))
        except Exception as exc:
            messagebox.showerror("打开失败", str(exc))

    def _open_rules_doc(self) -> None:
        """打开《费用分类与抵消规则.md》——分类规则的基准文档（由 生成规则文档.py 生成）。"""
        doc = self.base_dir / "费用分类与抵消规则.md"
        if doc.exists():
            self._open_path(doc)
        else:
            messagebox.showinfo("提示", "规则文档不存在，请先在项目根目录运行 生成规则文档.py 生成。")

    def _open_output_dir(self) -> None:
        output_dir = self.output_dir_var.get().strip()
        if output_dir and Path(output_dir).is_dir():
            self._open_path(output_dir)
        else:
            messagebox.showinfo("提示", "输出目录不存在，请先设置有效的输出目录。")

    def reset_defaults(self) -> None:
        self.source_dir_var.set(str(self.base_dir / "数据源"))
        self.output_dir_var.set(str(self.base_dir / "output"))
        self.bank_file_var.set("")
        self.template_file_var.set("")
        self.rules_file_var.set("")
        self.prev_template_var.set("")
        self.funding_plan_var.set("")
        self.actual_month_var.set(str(default_actual_month()))
        self.income_policy_var.set(INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY])
        self.include_var.set("")
        self.exclude_var.set("")
        self.owner_var.set(",".join(DEFAULT_OWNER_LEDGER_KEYWORDS))
        self.operator_var.set(",".join(DEFAULT_OPERATOR_LEDGER_KEYWORDS))
        self.shared_rules_var.set(True)
        self._scan_source_dir()
        self.log("已恢复默认设置。")

    def _show_file_help(self) -> None:
        help_win = tk.Toplevel(self)
        help_win.title("数据源文件说明")
        help_win.geometry("760x520")
        help_win.resizable(False, False)
        help_win.transient(self)
        help_win.grab_set()

        frame = ttk.Frame(help_win, padding=20)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="数据源目录所需文件说明", font=("Microsoft YaHei", 13, "bold")).pack(anchor="w", pady=(0, 12))

        hint_frame = ttk.Frame(frame)
        hint_frame.pack(fill="both", expand=True)
        headers = ["文件类型", "格式", "说明"]
        for col, head in enumerate(headers):
            ttk.Label(hint_frame, text=head, font=("Microsoft YaHei", 10, "bold")).grid(row=0, column=col, sticky="w", padx=(0, 16), pady=4)
        for row_idx, (name, fmt, desc) in enumerate(REQUIRED_FILE_HINTS, start=1):
            fg = "black" if desc.startswith("必选") else ("#b45309" if desc.startswith("推荐") else "gray")
            ttk.Label(hint_frame, text=name, foreground=fg).grid(row=row_idx, column=0, sticky="w", padx=(0, 16), pady=3)
            ttk.Label(hint_frame, text=fmt, foreground=fg).grid(row=row_idx, column=1, sticky="w", padx=(0, 16), pady=3)
            ttk.Label(hint_frame, text=desc, foreground=fg, wraplength=460, justify="left").grid(
                row=row_idx, column=2, sticky="w", pady=3)

        ttk.Separator(frame, orient="horizontal").pack(fill="x", pady=(16, 8))
        tips = (
            "使用提示：\n"
            "• 将上述文件放入数据源目录（建议按期数建子目录，如 数据源\\26.11），选择该目录后点「扫描数据源目录」\n"
            "• 程序按文件名关键字自动识别，导出名缺\"银行存款\"也能容错发现\n"
            "• 上月上报版文件名须含\"上报版\"；含\"已填报\"会被当作工具输出而跳过\n"
            "• 分类规则统一用项目根目录的 分类规则列表.csv，不要往月份目录放副本\n"
            "• 自动识别不准时，在「手动指定文件」区逐个覆盖\n"
            "• 月末编制实际月份=当月（默认即当月）；跨月补跑必须手改实际月份"
        )
        ttk.Label(frame, text=tips, wraplength=680, justify="left").pack(anchor="w")
        ttk.Button(frame, text="关闭", command=help_win.destroy).pack(anchor="e", pady=(12, 0))

    def _on_close(self) -> None:
        self._save_config()
        sys.stdout = self._stdout_backup
        sys.stderr = self._stderr_backup
        self.destroy()


def split_keywords(text: str) -> list[str]:
    normalized = text.replace("，", ",").replace("；", ",").replace(";", ",")
    return [item.strip() for item in normalized.split(",") if item.strip()]


if __name__ == "__main__":
    CashflowAutofillGUI().mainloop()
