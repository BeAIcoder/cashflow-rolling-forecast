#!/usr/bin/env python3
from __future__ import annotations

import threading
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from cashflow_autofill import (
    DEFAULT_INCOME_POLICY,
    DEFAULT_OPERATOR_LEDGER_KEYWORDS,
    DEFAULT_OWNER_LEDGER_KEYWORDS,
    INCOME_POLICY_LABELS,
    RunConfig,
    default_actual_month,
    find_preferred_template_in_source,
    get_app_base_dir,
    run_autofill,
)

INCOME_POLICY_OPTIONS = {label: key for key, label in INCOME_POLICY_LABELS.items()}

REQUIRED_FILE_HINTS = [
    ("银行存款辅助明细账", "xlsx/xls", "必选，银行流水数据来源"),
    ("现金流量滚动预测模板", "xlsx", "必选，填报目标模板"),
    ("凭证列表", "xlsx/xls", "可选，辅助分类核验"),
    ("分类规则列表", "csv", "可选，自定义分类规则（默认使用内置规则）"),
    ("M03_现金流量表", "xlsx/xls", "可选，用于核对校验"),
]

WELCOME_TEXT = (
    "欢迎使用现金流滚动预测自动填报工具！\n\n"
    "使用步骤：\n"
    "1. 选择数据源目录（包含银行辅助账、模板等文件）\n"
    "2. 选择输出目录（填报结果保存位置）\n"
    "3. 确认实际月份，点击「开始自动填报」\n\n"
    "程序会自动从数据源目录中识别所需文件，"
    "也可手动指定单个文件覆盖自动识别结果。"
)


def split_keywords(text: str) -> list[str]:
    normalized = text.replace("，", ",").replace("；", ",").replace(";", ",")
    return [item.strip() for item in normalized.split(",") if item.strip()]


class CashflowAutofillGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("现金流滚动预测自动填报")
        self.geometry("1060x820")
        self.minsize(960, 740)

        self.base_dir = get_app_base_dir()
        self._build_vars()
        self._build_ui()
        self._scan_source_dir()

    def _build_vars(self) -> None:
        self.source_dir_var = tk.StringVar(value=str(self.base_dir / "数据源"))
        self.output_dir_var = tk.StringVar(value=str(self.base_dir / "output"))
        self.bank_file_var = tk.StringVar()
        self.template_file_var = tk.StringVar()
        self.rules_file_var = tk.StringVar()
        self.actual_month_var = tk.StringVar(value=str(default_actual_month()))
        self.income_policy_var = tk.StringVar(value=INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY])
        self.include_var = tk.StringVar()
        self.exclude_var = tk.StringVar()
        self.owner_var = tk.StringVar(value=",".join(DEFAULT_OWNER_LEDGER_KEYWORDS))
        self.operator_var = tk.StringVar(value=",".join(DEFAULT_OPERATOR_LEDGER_KEYWORDS))
        self.status_var = tk.StringVar(value="就绪")
        self.scan_result_var = tk.StringVar(value="")
        self.shared_rules_var = tk.BooleanVar(value=True)

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        header = ttk.Frame(root)
        header.pack(fill="x")
        ttk.Label(header, text="现金流滚动预测自动填报", font=("Microsoft YaHei UI", 16, "bold")).pack(side="left")
        ttk.Button(header, text="数据源文件说明", command=self._show_file_help).pack(side="right")

        paths = ttk.LabelFrame(root, text="数据源与输出", padding=10)
        paths.pack(fill="x", pady=(12, 0))

        self._dir_row(paths, 0, "数据源目录", self.source_dir_var, self.pick_source_dir)
        self._dir_row(paths, 1, "输出目录", self.output_dir_var, self.pick_output_dir)

        scan_frame = ttk.Frame(paths)
        scan_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(4, 0))
        ttk.Button(scan_frame, text="扫描数据源目录", command=self._scan_source_dir).pack(side="left")
        self.scan_label = ttk.Label(scan_frame, textvariable=self.scan_result_var, foreground="gray", wraplength=800)
        self.scan_label.pack(side="left", padx=(12, 0))

        overrides = ttk.LabelFrame(root, text="手动指定文件（留空则自动识别）", padding=10)
        overrides.pack(fill="x", pady=(12, 0))
        self._file_row(overrides, 0, "银行辅助账", self.bank_file_var, self.pick_bank_file)
        self._file_row(overrides, 1, "现金流模板", self.template_file_var, self.pick_template_file)
        self._file_row(overrides, 2, "分类规则CSV", self.rules_file_var, self.pick_rules_file)

        options = ttk.LabelFrame(root, text="填报参数", padding=10)
        options.pack(fill="x", pady=(12, 0))

        row0 = ttk.Frame(options)
        row0.pack(fill="x")
        ttk.Label(row0, text="实际月份").pack(side="left")
        ttk.Entry(row0, textvariable=self.actual_month_var, width=6).pack(side="left", padx=(8, 24))
        ttk.Label(row0, text="收入口径").pack(side="left")
        income_policy_values = list(INCOME_POLICY_OPTIONS)
        self.income_policy_box = ttk.Combobox(
            row0,
            textvariable=self.income_policy_var,
            values=income_policy_values,
            state="readonly",
            width=30,
        )
        self.income_policy_box.pack(side="left", padx=(8, 0))

        advanced = ttk.LabelFrame(root, text="高级选项", padding=10)
        advanced.pack(fill="x", pady=(12, 0))
        adv_grid = ttk.Frame(advanced)
        adv_grid.pack(fill="x")

        ttk.Label(adv_grid, text="仅包含账簿关键字").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(adv_grid, textvariable=self.include_var).grid(row=0, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="排除账簿关键字").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(adv_grid, textvariable=self.exclude_var).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="甲方账簿关键字").grid(row=0, column=2, sticky="w", padx=(20, 0), pady=4)
        ttk.Entry(adv_grid, textvariable=self.owner_var).grid(row=0, column=3, sticky="ew", padx=(8, 0), pady=4)
        ttk.Label(adv_grid, text="乙方账簿关键字").grid(row=1, column=2, sticky="w", padx=(20, 0), pady=4)
        ttk.Entry(adv_grid, textvariable=self.operator_var).grid(row=1, column=3, sticky="ew", padx=(8, 0), pady=4)
        adv_grid.columnconfigure(1, weight=1)
        adv_grid.columnconfigure(3, weight=1)

        ttk.Checkbutton(
            advanced,
            text="接入共享规则库 rules_shared（已默认开启；取消勾选可关闭，回到 一级规则→CSV规则 旧口径）",
            variable=self.shared_rules_var,
        ).pack(anchor="w", pady=(8, 0))

        actions = ttk.Frame(root)
        actions.pack(fill="x", pady=(12, 0))
        self.run_button = ttk.Button(actions, text="开始自动填报", command=self.start_run)
        self.run_button.pack(side="left")
        ttk.Button(actions, text="恢复默认", command=self.reset_defaults).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="打开输出目录", command=self._open_output_dir).pack(side="left", padx=(8, 0))
        ttk.Label(actions, textvariable=self.status_var).pack(side="right")

        logs = ttk.LabelFrame(root, text="运行日志", padding=10)
        logs.pack(fill="both", expand=True, pady=(12, 0))
        self.log_box = scrolledtext.ScrolledText(logs, wrap="word", font=("Consolas", 10))
        self.log_box.pack(fill="both", expand=True)
        self.log(WELCOME_TEXT)

    def _dir_row(self, parent, row: int, label: str, var: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, width=12, anchor="w").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=6)
        ttk.Button(parent, text="选择目录", command=command).grid(row=row, column=2, sticky="ew", pady=6)
        parent.columnconfigure(1, weight=1)

    def _file_row(self, parent, row: int, label: str, var: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, width=12, anchor="w").grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=6)
        ttk.Button(parent, text="浏览", command=command).grid(row=row, column=2, sticky="ew", pady=6)
        ttk.Button(parent, text="清空", command=lambda v=var: v.set("")).grid(row=row, column=3, sticky="ew", padx=(8, 0), pady=6)
        parent.columnconfigure(1, weight=1)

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
        value = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xlsx *.xls")])
        if value:
            self.bank_file_var.set(value)

    def pick_template_file(self) -> None:
        value = filedialog.askopenfilename(filetypes=[("Excel 文件", "*.xlsx")])
        if value:
            self.template_file_var.set(value)

    def pick_rules_file(self) -> None:
        value = filedialog.askopenfilename(filetypes=[("CSV 文件", "*.csv")])
        if value:
            self.rules_file_var.set(value)

    def _scan_source_dir(self) -> None:
        source_dir = self.source_dir_var.get().strip()
        if not source_dir or not Path(source_dir).is_dir():
            self.scan_result_var.set("目录不存在，请选择有效的数据源目录")
            self.scan_label.config(foreground="red")
            return

        source_path = Path(source_dir)
        found_items: list[str] = []
        missing_items: list[str] = []

        scan_rules = [
            ("银行辅助账", ["银行存款辅助明细账"], [".xlsx", ".xls"]),
            ("现金流模板", ["现金流量", "滚动预测", "模板"], [".xlsx"]),
            ("凭证列表", ["凭证列表"], [".xlsx", ".xls"]),
            ("分类规则", ["分类规则"], [".csv"]),
            ("M03现金流量表", ["M03", "现金流量表"], [".xlsx", ".xls"]),
        ]

        for name, keywords, suffixes in scan_rules:
            matched = self._find_files_in_dir(source_path, keywords, suffixes)
            if matched:
                found_items.append(f"✓ {name}: {matched[0].name}")
            else:
                if name in ("银行辅助账", "现金流模板"):
                    missing_items.append(f"✗ {name}（必选）")
                else:
                    missing_items.append(f"- {name}（可选）")

        result_parts = []
        if found_items:
            result_parts.append("；".join(found_items))
        if missing_items:
            result_parts.append("；".join(missing_items))

        has_required = any(
            self._find_files_in_dir(source_path, kw, suf)
            for name, kw, suf in scan_rules
            if name in ("银行辅助账", "现金流模板")
        )

        self.scan_result_var.set("  ".join(result_parts))
        self.scan_label.config(foreground="green" if has_required else "orange")

        validity_msg = self._check_template_validity(self.source_dir_var.get())
        if validity_msg:
            current = self.scan_result_var.get()
            self.scan_result_var.set(f"{current}\n{validity_msg}" if current else validity_msg)

    def _find_files_in_dir(self, directory: Path, keywords: list[str], suffixes: list[str]) -> list[Path]:
        if not directory.exists():
            return []
        suffixes_lower = {s.lower() for s in suffixes}
        results = []
        for f in directory.iterdir():
            if not f.is_file() or f.suffix.lower() not in suffixes_lower:
                continue
            if all(kw in f.name for kw in keywords):
                results.append(f)
        results.sort(key=lambda p: p.stat().st_mtime, reverse=True)
        return results

    def _check_template_validity(self, source_dir) -> str:
        dir_path = Path(source_dir)
        if not dir_path.exists():
            return ""

        plan_files = [f for f in dir_path.glob("*.xlsx") if "资金计划" in f.name and "滚动预测" not in f.name]
        rolling_files = [f for f in dir_path.glob("*.xlsx") if "滚动预测" in f.name]

        msgs = []
        if plan_files:
            names = ", ".join(f.name for f in plan_files)
            msgs.append(f"⚠ 发现非滚动预测模板文件：{names}，请勿在手动指定时使用")

        if rolling_files:
            names = ", ".join(f.name for f in rolling_files)
            msgs.append(f"✓ 检测到滚动预测模板：{names}")
        elif plan_files:
            msgs.append(" 未发现包含'滚动预测'的模板文件，请手动指定正确的模板")

        return "；".join(msgs) if msgs else ""

    def _show_file_help(self) -> None:
        help_win = tk.Toplevel(self)
        help_win.title("数据源文件说明")
        help_win.geometry("680x420")
        help_win.resizable(False, False)
        help_win.transient(self)
        help_win.grab_set()

        frame = ttk.Frame(help_win, padding=20)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="数据源目录所需文件说明", font=("Microsoft YaHei UI", 13, "bold")).pack(anchor="w", pady=(0, 12))

        hint_frame = ttk.Frame(frame)
        hint_frame.pack(fill="both", expand=True)

        headers = ["文件类型", "格式", "说明"]
        for col, h in enumerate(headers):
            ttk.Label(hint_frame, text=h, font=("Microsoft YaHei UI", 10, "bold")).grid(row=0, column=col, sticky="w", padx=(0, 16), pady=4)

        for row_idx, (name, fmt, desc) in enumerate(REQUIRED_FILE_HINTS, start=1):
            fg = "black" if "必选" in desc else "gray"
            ttk.Label(hint_frame, text=name, foreground=fg).grid(row=row_idx, column=0, sticky="w", padx=(0, 16), pady=3)
            ttk.Label(hint_frame, text=fmt, foreground=fg).grid(row=row_idx, column=1, sticky="w", padx=(0, 16), pady=3)
            ttk.Label(hint_frame, text=desc, foreground=fg).grid(row=row_idx, column=2, sticky="w", pady=3)

        ttk.Separator(frame).pack(fill="x", pady=(16, 8))

        tips = (
            "使用提示：\n"
            "• 将上述文件放入同一个目录，选择该目录作为「数据源目录」即可\n"
            "• 程序按文件名关键字自动识别，无需重命名\n"
            "• 银行辅助账和现金流模板为必选项，其余为可选\n"
            "• 如自动识别不准确，可在「手动指定文件」区域覆盖\n"
            "• 上月模板（用于计划列滚动填充）：文件名含「用来比对」或上月提交记录"
        )
        ttk.Label(frame, text=tips, wraplength=620, justify="left").pack(anchor="w")

        ttk.Button(frame, text="关闭", command=help_win.destroy).pack(anchor="e", pady=(12, 0))

    def _open_output_dir(self) -> None:
        output_dir = self.output_dir_var.get().strip()
        if output_dir and Path(output_dir).is_dir():
            import os
            os.startfile(output_dir)
        else:
            messagebox.showinfo("提示", "输出目录不存在，请先设置有效的输出目录。")

    def reset_defaults(self) -> None:
        self.source_dir_var.set(str(self.base_dir / "数据源"))
        self.output_dir_var.set(str(self.base_dir / "output"))
        self.bank_file_var.set("")
        self.template_file_var.set("")
        self.rules_file_var.set("")
        self.actual_month_var.set(str(default_actual_month()))
        self.income_policy_var.set(INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY])
        self.include_var.set("")
        self.exclude_var.set("")
        self.owner_var.set(",".join(DEFAULT_OWNER_LEDGER_KEYWORDS))
        self.operator_var.set(",".join(DEFAULT_OPERATOR_LEDGER_KEYWORDS))
        self.shared_rules_var.set(True)
        self._scan_source_dir()
        self.log("已恢复默认设置。")

    def start_run(self) -> None:
        try:
            income_policy_label = self.income_policy_var.get().strip() or INCOME_POLICY_LABELS[DEFAULT_INCOME_POLICY]
            config = RunConfig(
                base_dir=self.base_dir,
                source_dir=Path(self.source_dir_var.get().strip() or (self.base_dir / "数据源")).resolve(),
                output_dir=Path(self.output_dir_var.get().strip() or (self.base_dir / "output")).resolve(),
                bank_file=Path(self.bank_file_var.get()).resolve() if self.bank_file_var.get().strip() else None,
                template_file=Path(self.template_file_var.get()).resolve() if self.template_file_var.get().strip() else None,
                rules_file=Path(self.rules_file_var.get()).resolve() if self.rules_file_var.get().strip() else None,
                actual_month=int(self.actual_month_var.get().strip() or str(default_actual_month())),
                income_policy=INCOME_POLICY_OPTIONS.get(income_policy_label, DEFAULT_INCOME_POLICY),
                ledger_include=split_keywords(self.include_var.get()),
                ledger_exclude=split_keywords(self.exclude_var.get()),
                owner_ledger_keywords=split_keywords(self.owner_var.get()),
                operator_ledger_keywords=split_keywords(self.operator_var.get()),
                use_shared_rules=self.shared_rules_var.get(),
            )
        except Exception as exc:
            messagebox.showerror("参数错误", str(exc))
            return

        self.run_button.config(state="disabled")
        self.status_var.set("处理中...")
        self.log("开始执行自动填报。")
        threading.Thread(target=self._worker, args=(config,), daemon=True).start()

    def _worker(self, config: RunConfig) -> None:
        try:
            result = run_autofill(config)
            self.after(0, lambda: self._success(result))
        except Exception:
            error_text = traceback.format_exc()
            self.after(0, lambda: self._failure(error_text))

    def _success(self, result) -> None:
        self.run_button.config(state="normal")
        self.status_var.set("处理完成")
        self.log(f"回填列：{result.actual_column_name}")

        roll_summary = getattr(result, "roll_forward_summary", None) or {}
        roll_warning = roll_summary.get("warning", "")
        if roll_warning:
            self.log(roll_warning)
        else:
            self.log(
                "计划列滚动填充完成: "
                f"主表{roll_summary.get('cells_main', 0)}格, "
                f"月末应收{roll_summary.get('cells_receivable_end', 0)}格, "
                f"副表{roll_summary.get('cells_subtable', 0)}格"
            )

        self.log(f"已生成工作簿：{result.workbook_output}")
        self.log(f"已生成复核工作簿：{result.audit_output}")
        self.log(f"已生成报告：{result.report_output}")

        if roll_warning:
            messagebox.showwarning(
                "完成（有警告）",
                f"自动填报已完成，但存在警告：\n\n{roll_warning}\n\n工作簿：{result.workbook_output}\n报告：{result.report_output}",
            )
        else:
            messagebox.showinfo(
                "完成",
                f"自动填报已完成。\n\n工作簿：{result.workbook_output}\n复核工作簿：{result.audit_output}\n报告：{result.report_output}",
            )

    def _failure(self, error_text: str) -> None:
        self.run_button.config(state="normal")
        self.status_var.set("处理失败")
        self.log("运行失败：")
        self.log(error_text)
        messagebox.showerror("处理失败", error_text)

    def log(self, message: str) -> None:
        self.log_box.insert("end", f"{message}\n")
        self.log_box.see("end")


if __name__ == "__main__":
    CashflowAutofillGUI().mainloop()
