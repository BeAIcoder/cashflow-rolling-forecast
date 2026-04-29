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
    get_app_base_dir,
    run_autofill,
)

INCOME_POLICY_OPTIONS = {label: key for key, label in INCOME_POLICY_LABELS.items()}


def split_keywords(text: str) -> list[str]:
    normalized = text.replace("，", ",").replace("；", ",").replace(";", ",")
    return [item.strip() for item in normalized.split(",") if item.strip()]


class CashflowAutofillGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("现金流滚动预测自动填报")
        self.geometry("980x760")
        self.minsize(900, 680)

        self.base_dir = get_app_base_dir()
        self._build_vars()
        self._build_ui()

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

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)

        ttk.Label(root, text="现金流滚动预测自动填报", font=("Microsoft YaHei UI", 16, "bold")).pack(anchor="w")
        ttk.Label(root, text="支持甲方/乙方收入自动判断，也支持手动覆盖文件与账簿关键字。").pack(anchor="w", pady=(4, 12))

        paths = ttk.LabelFrame(root, text="路径设置", padding=10)
        paths.pack(fill="x")
        self._path_row(paths, 0, "数据源目录", self.source_dir_var, self.pick_source_dir, True)
        self._path_row(paths, 1, "输出目录", self.output_dir_var, self.pick_output_dir, True)
        self._path_row(paths, 2, "银行辅助账", self.bank_file_var, self.pick_bank_file, False)
        self._path_row(paths, 3, "现金流模板", self.template_file_var, self.pick_template_file, False)
        self._path_row(paths, 4, "分类规则CSV", self.rules_file_var, self.pick_rules_file, False)

        options = ttk.LabelFrame(root, text="填报参数", padding=10)
        options.pack(fill="x", pady=(12, 0))
        ttk.Label(options, text="实际月份").grid(row=0, column=0, sticky="w")
        ttk.Entry(options, textvariable=self.actual_month_var, width=10).grid(row=0, column=1, sticky="w", padx=(8, 18))
        ttk.Label(options, text="收入口径").grid(row=0, column=2, sticky="w")
        income_policy_values = list(INCOME_POLICY_OPTIONS)
        self.income_policy_box = ttk.Combobox(
            options,
            textvariable=self.income_policy_var,
            values=income_policy_values,
            state="readonly",
        )
        self.income_policy_box.grid(row=0, column=3, sticky="ew", padx=(8, 0))
        ttk.Label(options, text="仅包含账簿关键字").grid(row=1, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(options, textvariable=self.include_var).grid(row=1, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=(10, 0))
        ttk.Label(options, text="排除账簿关键字").grid(row=2, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(options, textvariable=self.exclude_var).grid(row=2, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=(10, 0))
        ttk.Label(options, text="甲方账簿关键字").grid(row=3, column=0, sticky="w", pady=(10, 0))
        ttk.Entry(options, textvariable=self.owner_var).grid(row=3, column=1, sticky="ew", padx=(8, 18), pady=(10, 0))
        ttk.Label(options, text="乙方账簿关键字").grid(row=3, column=2, sticky="w", pady=(10, 0))
        ttk.Entry(options, textvariable=self.operator_var).grid(row=3, column=3, sticky="ew", padx=(8, 0), pady=(10, 0))
        options.columnconfigure(1, weight=1)
        options.columnconfigure(3, weight=1)

        actions = ttk.Frame(root)
        actions.pack(fill="x", pady=(12, 0))
        self.run_button = ttk.Button(actions, text="开始自动填报", command=self.start_run)
        self.run_button.pack(side="left")
        ttk.Button(actions, text="恢复默认", command=self.reset_defaults).pack(side="left", padx=(8, 0))
        ttk.Label(actions, textvariable=self.status_var).pack(side="right")

        logs = ttk.LabelFrame(root, text="运行日志", padding=10)
        logs.pack(fill="both", expand=True, pady=(12, 0))
        self.log_box = scrolledtext.ScrolledText(logs, wrap="word", font=("Consolas", 10))
        self.log_box.pack(fill="both", expand=True)
        self.log("界面已启动。直接点“开始自动填报”即可使用默认目录。")

    def _path_row(self, parent, row: int, label: str, var: tk.StringVar, command, is_dir: bool) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=6)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=6)
        ttk.Button(parent, text="浏览", command=command).grid(row=row, column=2, sticky="ew", pady=6)
        if not is_dir:
            ttk.Button(parent, text="清空", command=lambda v=var: v.set("")).grid(row=row, column=3, sticky="ew", padx=(8, 0), pady=6)
        parent.columnconfigure(1, weight=1)

    def pick_source_dir(self) -> None:
        value = filedialog.askdirectory(initialdir=self.source_dir_var.get() or str(self.base_dir))
        if value:
            self.source_dir_var.set(value)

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
            self.after(
                0,
                lambda: self._success(
                    result.workbook_output,
                    result.audit_output,
                    result.report_output,
                    result.actual_column_name,
                ),
            )
        except Exception:
            error_text = traceback.format_exc()
            self.after(0, lambda: self._failure(error_text))

    def _success(self, workbook_path: Path, audit_path: Path, report_path: Path, actual_column_name: str) -> None:
        self.run_button.config(state="normal")
        self.status_var.set("处理完成")
        self.log(f"回填列：{actual_column_name}")
        self.log(f"已生成工作簿：{workbook_path}")
        self.log(f"已生成复核工作簿：{audit_path}")
        self.log(f"已生成报告：{report_path}")
        messagebox.showinfo(
            "完成",
            f"自动填报已完成。\n\n工作簿：{workbook_path}\n复核工作簿：{audit_path}\n报告：{report_path}",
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
