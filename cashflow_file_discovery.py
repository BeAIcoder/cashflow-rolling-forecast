"""现金流自动填报·源文件发现（自 cashflow_autofill.py 拆分，2026-10-01）。

职责单一：在源目录中定位模板/台账/规则等输入文件（关键词匹配 + 锁文件/
工具输出排除 + 上月模板识别）。被 cashflow_autofill 导入回挂，接口不变。
"""
from __future__ import annotations

from pathlib import Path
from typing import Iterable

FORMAL_TEMPLATE_KEYWORDS = ["上月提交", "现金流量", "滚动预测"]
# 上月模板（历史计划/实际/预测计划滚动来源）的文件名标记
PREV_TEMPLATE_MARKERS = ["上报版", "上月", "提交", "用来比对"]
# 工具自身输出文件标记，识别模板时必须排除，防止把输出误当输入
TOOL_OUTPUT_MARKERS = ["已填报", "计算取数复核", "填报报告"]


def resolve_template_file(explicit_file: Path | None, base_dir: Path, source_dir: Path) -> Path:
    if explicit_file:
        return explicit_file.resolve()

    source_template = find_preferred_template_in_source(source_dir)
    if source_template is not None:
        return source_template

    formal_template = find_first_file_from_dirs([base_dir], FORMAL_TEMPLATE_KEYWORDS, [".xlsx"])
    if formal_template is not None:
        return formal_template

    template_search_dirs = [source_dir, base_dir / "模板", base_dir]
    template_path = find_first_file_from_dirs(template_search_dirs, ["现金流量", "滚动预测", "模板"], [".xlsx"])
    if template_path is None:
        raise FileNotFoundError("未找到现金流模板文件。")
    return template_path


def _is_excel_lock_file(path: Path) -> bool:
    return path.name.startswith("~$")


def _is_tool_output_file(path: Path) -> bool:
    return any(marker in path.name for marker in TOOL_OUTPUT_MARKERS)


def find_preferred_template_in_source(source_dir: Path) -> Path | None:
    if not source_dir.exists():
        return None

    candidates = [
        path
        for path in source_dir.glob("*.xlsx")
        if "现金流量" in path.name
        and "滚动预测" in path.name
        and "用来比对" not in path.name
        and not _is_excel_lock_file(path)
        and not _is_tool_output_file(path)
    ]
    if not candidates:
        return None
    # 优先选不带"上报版/上月/提交"标记的文件作为本月模板（防止把上月上报版当成当前模板）
    candidates.sort(
        key=lambda item: (
            any(marker in item.name for marker in PREV_TEMPLATE_MARKERS),
            -item.stat().st_mtime,
            len(item.name),
            item.name,
        )
    )
    return candidates[0].resolve()


def find_prev_template(source_dir: Path, current_template: Path) -> Path | None:
    if not source_dir.exists():
        return None

    current_resolved = current_template.resolve()

    def is_prev_candidate(path: Path) -> bool:
        return (
            "现金流量" in path.name
            and "滚动预测" in path.name
            and not _is_excel_lock_file(path)
            and not _is_tool_output_file(path)
            and path.resolve() != current_resolved
        )

    # 1) 源目录内带"上报版/上月/提交/用来比对"标记的文件（历次上月提交版本）
    named_candidates = [
        path
        for path in source_dir.glob("*.xlsx")
        if is_prev_candidate(path) and any(marker in path.name for marker in PREV_TEMPLATE_MARKERS)
    ]
    if named_candidates:
        named_candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
        return named_candidates[0].resolve()

    # 2) 源目录内除当前模板外的其他滚动预测模板（如上月模板未按约定命名）
    other_candidates = [path for path in source_dir.glob("*.xlsx") if is_prev_candidate(path)]
    if other_candidates:
        other_candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
        return other_candidates[0].resolve()

    # 3) 兜底：源目录的父目录（旧版目录布局）
    parent_dir = source_dir.parent
    if parent_dir.exists():
        parent_candidates = [
            path
            for path in parent_dir.glob("*.xlsx")
            if "现金流量" in path.name
            and "滚动预测" in path.name
            and not _is_excel_lock_file(path)
            and not _is_tool_output_file(path)
            and path.resolve() != current_resolved
        ]
        if parent_candidates:
            parent_candidates.sort(key=lambda item: (-item.stat().st_mtime, len(item.name), item.name))
            return parent_candidates[0].resolve()

    return None


def resolve_bank_ledger_fallback(source_dir: Path) -> Path:
    """银行辅助明细账的容错发现（2026-10-28）。

    背景：导出文件名每月变，严格子串"银行存款辅助明细账"常匹配不到——
    "2026.9银行存款-辅助明细账"带连字符、"2026.10.25辅助明细账"缺"银行存款"。
    两级兜底：
    1) 归一化文件名（去连字符/空格/下划线）后含"银行存款辅助明细账"；
    2) 文件名含"辅助明细账"且不含"其他货币资金"、非工具输出、非锁文件。
    都落空则抛 FileNotFoundError。
    """
    candidates: list[Path] = []
    for path in source_dir.rglob("*"):
        if not path.is_file() or path.suffix.lower() not in {".xlsx", ".xls"}:
            continue
        if _is_excel_lock_file(path) or _is_tool_output_file(path):
            continue
        candidates.append(path)

    def normalized(name: str) -> str:
        return name.replace("-", "").replace(" ", "").replace("_", "")

    for path in candidates:
        if "银行存款辅助明细账" in normalized(path.name):
            return path.resolve()

    others = [
        path
        for path in candidates
        if "辅助明细账" in normalized(path.name) and "其他货币资金" not in path.name
    ]
    if others:
        others.sort(key=lambda item: (len(item.name), item.name))
        return others[0].resolve()

    raise FileNotFoundError(f"未找到银行辅助明细账（严格关键字与容错兜底均未命中）: {source_dir}")


def resolve_optional_file(
    explicit_file: Path | None,
    default_dir: Path | None,
    required_keywords: list[str],
    suffixes: list[str],
    search_dirs: list[Path] | None = None,
) -> Path:
    if explicit_file:
        return explicit_file.resolve()

    if search_dirs is None:
        if default_dir is None:
            raise FileNotFoundError("未提供搜索目录。")
        search_dirs = [default_dir]

    file_path = find_first_file_from_dirs(search_dirs, required_keywords, suffixes)
    if file_path is None:
        raise FileNotFoundError(f"未找到文件，关键字={required_keywords}，扩展名={suffixes}")
    return file_path


def find_first_file(directory: Path, keywords: list[str], suffixes: list[str]) -> Path | None:
    return find_first_file_from_dirs([directory], keywords, suffixes)


def find_first_file_from_dirs(
    directories: Iterable[Path],
    keywords: list[str],
    suffixes: list[str],
) -> Path | None:
    suffixes_normalized = {suffix.lower() for suffix in suffixes}

    for directory in directories:
        if not directory.exists():
            continue
        candidates: list[Path] = []
        for path in directory.rglob("*"):
            if not path.is_file():
                continue
            if _is_excel_lock_file(path):
                continue
            if path.suffix.lower() not in suffixes_normalized:
                continue
            name = path.name.lower()
            if all(keyword.lower() in name for keyword in keywords):
                candidates.append(path)

        if candidates:
            candidates.sort(key=lambda item: (len(item.name), item.name))
            return candidates[0].resolve()

    return None
