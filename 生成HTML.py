# -*- coding: utf-8 -*-
"""把项目 Markdown 文档转换为带打印样式的 HTML（供浏览器打印/转 PDF）。

用法: python 生成HTML.py
输入: V1 根目录的 使用说明.md / 数据文件要求.md / 用户操作说明书.md
输出: 文档发布/HTML/*.html
"""
from __future__ import annotations

import datetime
from pathlib import Path

import markdown

BASE = Path(__file__).resolve().parent
OUT_DIR = BASE / "文档发布" / "HTML"

DOCS = [
    ("使用说明.md", "使用说明", "现金流滚动预测表自动填报 V1 · 快速上手"),
    ("数据文件要求.md", "数据文件要求", "现金流滚动预测表自动填报 V1 · 输入输出文件规范"),
    ("用户操作说明书.md", "用户操作说明书", "现金流滚动预测表自动填报 V1 · 图形界面操作手册"),
    ("progress.md", "进度记录", "现金流滚动预测表自动填报 V1 · 变更与验证记录"),
]

CSS = """
:root { color-scheme: light; }
* { box-sizing: border-box; }
body {
  font-family: "Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "Source Han Sans SC", sans-serif;
  font-size: 14px; line-height: 1.75; color: #1f2937; background: #fff;
  margin: 0 auto; padding: 32px 40px 64px; max-width: 900px;
}
h1 { font-size: 26px; color: #0f172a; border-bottom: 3px solid #2563eb; padding-bottom: 10px; margin: 0 0 20px; }
h2 { font-size: 20px; color: #1e3a8a; border-bottom: 1px solid #bfdbfe; padding-bottom: 6px; margin: 34px 0 14px; page-break-after: avoid; }
h3 { font-size: 16.5px; color: #1e40af; margin: 24px 0 10px; page-break-after: avoid; }
h4 { font-size: 15px; color: #334155; margin: 18px 0 8px; }
p { margin: 8px 0; }
a { color: #2563eb; text-decoration: none; }
table { border-collapse: collapse; width: 100%; margin: 12px 0; font-size: 13px; page-break-inside: avoid; }
th { background: #eff6ff; color: #1e3a8a; font-weight: 600; }
th, td { border: 1px solid #cbd5e1; padding: 6px 10px; text-align: left; vertical-align: top; }
tbody tr:nth-child(even) { background: #f8fafc; }
code { font-family: "Consolas", "Courier New", monospace; background: #f1f5f9; border: 1px solid #e2e8f0; border-radius: 4px; padding: 1px 5px; font-size: 0.92em; color: #be185d; }
pre { background: #0f172a; color: #e2e8f0; padding: 14px 16px; border-radius: 8px; overflow-x: auto; page-break-inside: avoid; }
pre code { background: none; border: none; color: inherit; padding: 0; }
blockquote { margin: 12px 0; padding: 8px 16px; border-left: 4px solid #f59e0b; background: #fffbeb; color: #78350f; }
blockquote p { margin: 4px 0; }
hr { border: none; border-top: 1px solid #e2e8f0; margin: 28px 0; }
ul, ol { padding-left: 26px; }
li { margin: 3px 0; }
.doc-meta { color: #64748b; font-size: 12.5px; margin-bottom: 18px; }
.doc-meta strong { color: #334155; }
@page { size: A4; margin: 16mm 14mm 18mm; }
@media print {
  body { max-width: none; padding: 0; font-size: 12px; }
  h1 { font-size: 21px; } h2 { font-size: 17px; } h3 { font-size: 14.5px; }
  table { font-size: 11px; }
  pre { background: #f8fafc; color: #0f172a; border: 1px solid #e2e8f0; }
  a { color: #1f2937; }
}
"""

TEMPLATE = """<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{title}</title>
<style>{css}</style>
</head>
<body>
<div class="doc-meta"><strong>{title}</strong> ｜ {subtitle} ｜ 生成时间：{now}</div>
{body}
</body>
</html>
"""


def convert(src_name: str, title: str, subtitle: str) -> Path:
    src = BASE / src_name
    text = src.read_text(encoding="utf-8")
    body = markdown.markdown(text, extensions=["tables", "fenced_code"])
    now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    html = TEMPLATE.format(title=title, subtitle=subtitle, css=CSS, now=now, body=body)
    out = OUT_DIR / f"{title}.html"
    out.write_text(html, encoding="utf-8")
    print(f"已生成: {out}（{len(html.splitlines())} 行）")
    return out


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    for src_name, title, subtitle in DOCS:
        convert(src_name, title, subtitle)


if __name__ == "__main__":
    main()
