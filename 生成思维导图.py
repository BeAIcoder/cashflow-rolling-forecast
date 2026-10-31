# -*- coding: utf-8 -*-
"""生成两张思维导图 SVG（自包含矢量图，无外部依赖）。

1. 现流表（M03）科目勾稽关系
2. 文件关系与取数计算逻辑

用法: python 生成思维导图.py
输出: 文档发布/思维导图/*.svg
布局: 左→右水平树；根节点在左，分支向右展开；CJK 宽度自适应换行。
"""
from __future__ import annotations

import html
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parent / "文档发布" / "思维导图"

# ---------------------------------------------------------------- 布局引擎

FONT_STACK = "'Microsoft YaHei','PingFang SC','Noto Sans CJK SC','Source Han Sans SC',sans-serif"
PALETTE = [
    "#2563eb", "#0891b2", "#059669", "#d97706", "#dc2626",
    "#7c3aed", "#db2777", "#65a30d", "#0d9488", "#4f46e5",
]
BG = "#ffffff"
ROOT_FILL = "#1e293b"
NODE_FILL = "#f8fafc"


def char_width(ch: str, fs: float) -> float:
    o = ord(ch)
    if o > 0x2E80 or ch in "，。、；：？！（）《》—…·":
        return fs * 1.0
    if ch in "iljI.,:;'!| ":
        return fs * 0.32
    return fs * 0.58


def text_width(s: str, fs: float) -> float:
    return sum(char_width(c, fs) for c in s)


def wrap_text(text: str, fs: float, max_w: float) -> list[str]:
    """按显示宽度贪心换行；优先在空格/制表符处断，CJK 可任意断。"""
    lines: list[str] = []
    for raw in text.split("\n"):
        if not raw:
            lines.append("")
            continue
        cur = ""
        cur_w = 0.0
        tokens: list[str] = []
        buf = ""
        for ch in raw:
            if ch in " \t":
                if buf:
                    tokens.append(buf)
                    buf = ""
                tokens.append(ch)
            else:
                buf += ch
        if buf:
            tokens.append(buf)
        for tok in tokens:
            tok_w = text_width(tok, fs)
            if tok in " \t":
                if cur_w + tok_w <= max_w:
                    cur += tok
                    cur_w += tok_w
                continue
            if cur_w + tok_w <= max_w:
                cur += tok
                cur_w += tok_w
            else:
                if cur:
                    lines.append(cur.rstrip())
                if tok_w <= max_w:
                    cur, cur_w = tok, tok_w
                else:  # 超长 token 逐字断
                    cur, cur_w = "", 0.0
                    for ch in tok:
                        w = char_width(ch, fs)
                        if cur_w + w > max_w and cur:
                            lines.append(cur.rstrip())
                            cur, cur_w = "", 0.0
                        cur += ch
                        cur_w += w
        if cur.strip() or not lines:
            lines.append(cur.rstrip())
    return lines or [""]


class Node:
    def __init__(self, text: str, children: list["Node"] | None = None, bold: bool = False):
        self.text = text
        self.children = children or []
        self.bold = bold
        self.lines: list[str] = []
        self.w = self.h = 0.0
        self.x = self.y = 0.0  # 中心点
        self.depth = 0

    def measure(self, fs: float, pad_x: float, pad_y: float, lh: float, max_text_w: float) -> None:
        self.lines = wrap_text(self.text, fs, max_text_w)
        lw = max((text_width(l, fs) for l in self.lines), default=0.0)
        self.w = lw + 2 * pad_x
        self.h = len(self.lines) * lh + 2 * pad_y


def font_size(depth: int) -> float:
    return {0: 17.0, 1: 14.0, 2: 12.5, 3: 11.5}.get(depth, 11.0)


def layout(root: Node) -> tuple[float, float]:
    pad_x, pad_y, lh = 10.0, 7.0, 1.42
    gap_x, gap_y = 56.0, 14.0
    max_text_w = {0: 220.0, 1: 240.0, 2: 260.0, 3: 260.0}

    # 1) 测量
    def meas(n: Node, d: int) -> None:
        n.depth = d
        fs = font_size(d)
        n.measure(fs, pad_x, pad_y, lh * fs, max_text_w.get(d, 240.0))
        for ch in n.children:
            meas(ch, d + 1)

    meas(root, 0)

    # 2) 每列宽度
    col_w: dict[int, float] = {}

    def cols(n: Node) -> None:
        col_w[n.depth] = max(col_w.get(n.depth, 0.0), n.w)
        for ch in n.children:
            cols(ch)

    cols(root)

    def col_x(d: int) -> float:
        x = 40.0
        for i in range(d):
            x += col_w.get(i, 100.0) + gap_x
        return x

    # 3) 垂直布点
    cursor = [56.0]

    def place(n: Node) -> None:
        n.x = col_x(n.depth) + n.w / 2
        if not n.children:
            n.y = cursor[0] + n.h / 2
            cursor[0] += n.h + gap_y
        else:
            for ch in n.children:
                place(ch)
            n.y = (n.children[0].y + n.children[-1].y) / 2

    place(root)
    total_w = col_x(max(col_w)) + col_w[max(col_w)] + 40.0
    total_h = cursor[0] + 30.0
    return total_w, total_h


def render_svg(root: Node, title: str, subtitle: str, path: Path) -> None:
    W, H = layout(root)

    def node_fill(n: Node) -> str:
        if n.depth == 0:
            return ROOT_FILL
        return NODE_FILL

    def node_stroke(n: Node) -> str:
        if n.depth == 0:
            return ROOT_FILL
        return PALETTE[(branch_index[n.depth] if n.depth in branch_index else 0) % len(PALETTE)]

    # 每个顶层分支一个颜色，子孙继承
    branch_index: dict[int, int] = {}

    def assign_colors(n: Node, color_idx: int) -> None:
        branch_index[n.depth] = color_idx if n.depth >= 1 else 0
        for ch in n.children:
            assign_colors(ch, color_idx)

    for i, ch in enumerate(root.children):
        assign_colors(ch, i)

    parts: list[str] = []
    parts.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W:.0f}" height="{H:.0f}" '
        f'viewBox="0 0 {W:.0f} {H:.0f}" font-family="{FONT_STACK}">'
    )
    parts.append(f'<rect width="{W:.0f}" height="{H:.0f}" fill="{BG}"/>')
    parts.append(
        f'<text x="40" y="34" font-size="20" font-weight="700" fill="#0f172a">{html.escape(title)}</text>'
    )
    parts.append(
        f'<text x="40" y="54" font-size="11.5" fill="#64748b">{html.escape(subtitle)}</text>'
    )

    # 连线（先画线，后画节点，节点压线）
    def edges(n: Node) -> None:
        for ch in n.children:
            x1, y1 = n.x + n.w / 2, n.y
            x2, y2 = ch.x - ch.w / 2, ch.y
            mx = (x1 + x2) / 2
            color = PALETTE[branch_index.get(ch.depth, 0) % len(PALETTE)]
            parts.append(
                f'<path d="M {x1:.1f} {y1:.1f} C {mx:.1f} {y1:.1f}, {mx:.1f} {y2:.1f}, {x2:.1f} {y2:.1f}" '
                f'fill="none" stroke="{color}" stroke-width="1.8" opacity="0.75"/>'
            )
            edges(ch)

    edges(root)

    def nodes(n: Node) -> None:
        fs = font_size(n.depth)
        x, y = n.x - n.w / 2, n.y - n.h / 2
        stroke = node_stroke(n)
        fill = node_fill(n)
        weight = 700 if (n.depth <= 1 or n.bold) else 400
        parts.append(
            f'<rect x="{x:.1f}" y="{y:.1f}" width="{n.w:.1f}" height="{n.h:.1f}" rx="8" ry="8" '
            f'fill="{fill}" stroke="{stroke}" stroke-width="{2.0 if n.depth <= 1 else 1.2}"/>'
        )
        text_color = "#ffffff" if n.depth == 0 else "#1f2937"
        lh = 1.42 * fs
        start_y = y + 7 + fs * 0.92
        for i, line in enumerate(n.lines):
            parts.append(
                f'<text x="{n.x:.1f}" y="{start_y + i * lh:.1f}" font-size="{fs}" font-weight="{weight}" '
                f'fill="{text_color}" text-anchor="middle">{html.escape(line)}</text>'
            )
        for ch in n.children:
            nodes(ch)

    nodes(root)
    parts.append("</svg>")
    path.write_text("\n".join(parts), encoding="utf-8")
    print(f"已生成: {path}（{W:.0f}×{H:.0f}）")


# ---------------------------------------------------------------- 图 1：现流表勾稽

def tree_cashflow_articulation() -> Node:
    return Node(
        "现金流量表（M03）科目勾稽关系",
        [
            Node(
                "一、经营活动（左块 A–E 列，本月金额=列B）",
                [
                    Node(
                        "经营活动现金流入小计（R21）= R5 + R20",
                        [
                            Node("销售商品、提供劳务收到的现金（R5）\n1,859,472.78"),
                            Node("收到其他与经营活动有关的现金（R20）\n642.70"),
                        ],
                    ),
                    Node(
                        "经营活动现金流出小计（R35）= R22+R32+R33+R34",
                        [
                            Node("购买商品、接受劳务支付的现金（R22）\n609,883.69"),
                            Node("支付给职工及为职工支付的现金（R32）\n218,530.05"),
                            Node("支付的各项税费（R33）\n228,590.32"),
                            Node("支付其他与经营活动有关的现金（R34）\n65,004.25"),
                        ],
                    ),
                    Node("经营活动产生的现金流量净额（R36）\n= R21 − R35 = 738,107.17"),
                ],
            ),
            Node(
                "二、投资活动（右块 F–J 列，本月金额=列G）",
                [
                    Node(
                        "投资活动现金流入小计（R10）",
                        [Node("收回投资 / 取得投资收益 / 处置固定资产等收回 / 收到其他与投资活动有关的现金")],
                    ),
                    Node(
                        "投资活动现金流出小计（R16）",
                        [Node("购建固定资产、无形资产等支付的现金（R11）/ 投资支付 / 支付其他与投资活动有关的现金")],
                    ),
                    Node("投资活动产生的现金流量净额（R17）= R10 − R16（本月 0）"),
                ],
            ),
            Node(
                "三、筹资活动",
                [
                    Node("筹资活动现金流入小计（R23）\n吸收投资 / 取得借款 / 收到其他与筹资活动有关的现金"),
                    Node("筹资活动现金流出小计（R28）\n偿还债务 / 分配股利、偿付利息 / 支付其他与筹资活动有关的现金（R27）"),
                    Node("筹资活动产生的现金流量净额（R29）= R23 − R28（本月 0）"),
                ],
            ),
            Node("四、汇率变动对现金及现金等价物的影响（R30，本月 0）"),
            Node(
                "表尾三级勾稽",
                [
                    Node("现金及现金等价物净增加额（R31）\n= 经营净额 R36 + 投资净额 R17 + 筹资净额 R29 + 汇率 R30"),
                    Node("期末现金及现金等价物余额（R33）\n= 期初余额 R32 + 净增加额 R31"),
                    Node("10 月实例：2,808,624.72 = 2,070,517.55 + 738,107.17（三项差异均为 0）"),
                ],
            ),
            Node(
                "工具 ↔ M03 桥接（报告四项，差异必须为 0）",
                [
                    Node("经营流入：模板收入小计（第13行·实际列）↔ M03 R21"),
                    Node("流出合计：模板支出合计（第27行）↔ M03 R35 + R16 + R28"),
                    Node("非经营净额：工具排除净额 − 投资/筹资性质支出行 ↔ M03 R17 + R29 + R30"),
                    Node("净增加额：模板净现金流（第28行）↔ M03 R31"),
                ],
            ),
            Node(
                "影响勾稽的分类 / 抵消规则",
                [
                    Node("应收账款_内部单位 不排除 → 曲靖委托管理收入 72 万计入 R21"),
                    Node("收入类退还翻为负收入 → 预缴租金退还 20,950.73 冲减 R21"),
                    Node("保证金退还不翻转 → 47,000 + 2,466.80 保持 R35 流出"),
                    Node("内部划拨两端排除 → 非经营净额为 0，不影响 R31"),
                    Node("POS 镜像去重 → 双账合并防重复计入 R21"),
                ],
            ),
        ],
    )


# ---------------------------------------------------------------- 图 2：文件关系与取数计算

def tree_data_flow() -> Node:
    return Node(
        "文件关系与取数计算逻辑",
        [
            Node(
                "输入文件与发现规则",
                [
                    Node("银行辅助明细账（必选）\n关键字“银行存款辅助明细账”；落空走归一化 + “辅助明细账”兜底"),
                    Node("其他货币资金辅助账（推荐）\n含“其他货币资金”；与银行账合并并去 POS 镜像"),
                    Node("当月空白模板（必选）\n含“现金流量”+“滚动预测”，排除工具输出标记"),
                    Node("上月上报版（必选）\n带“上报版/上月/提交”标记；含“已填报”会被排除"),
                    Node("凭证列表（推荐）\n辅助分类核验 + 账簿覆盖门禁"),
                    Node("M03 现金流量表（推荐）\n对账基准（经营流入/净增加额）"),
                    Node("当期资金计划（推荐）\n刷新当月主表计划列 + 副表当月列"),
                    Node("分类规则列表.csv（可选层，根目录唯一权威版）\n一级规则 > 共享规则 > CSV 规则；未提供 CSV 时用内置规则"),
                    Node("rules_shared/classification_rules.json\n共享规则库 21 条（默认接入）"),
                ],
            ),
            Node(
                "取数链（实际列回填）",
                [
                    Node("读银行账（1002）+ 其他货币资金（1012）\n按 日期+核算账簿+凭证号+摘要+金额 合并去重"),
                    Node("凭证上下文增强（摘要 / 对方科目名称 / 编码）"),
                    Node("账簿过滤（--ledger-include / --ledger-exclude）"),
                    Node(
                        "四级分类（优先级从高到低）",
                        [
                            Node("① 排除层：内部单位 / 资金划拨\n（应付账款_内部单位、租赁付款额、应收账款_内部单位 三处 carve-out 除外）"),
                            Node("② 一级规则 PRIMARY_RULES（32 条，大小写敏感）"),
                            Node("③ 共享规则库（大小写不敏感）"),
                            Node("④ CSV 规则（根目录权威版）"),
                            Node("收入类退还先翻转为负收入；保证金退还不翻"),
                            Node("未分类 → 人工复核清单（不阻塞）"),
                        ],
                    ),
                    Node("回填“N月实际”列：元 ÷ 10000 → 万元（2 位小数）"),
                ],
            ),
            Node(
                "计划列链",
                [
                    Node("上月上报版 → 同月配对复制\n历史区同列复制；预测区同月列复制；新月份留空人工填"),
                    Node("资金计划 → 刷新当月主表计划列 + 副表当月列（黄色区）"),
                    Node("副表其余月份列 → 回归主表同月计划镜像（清上月底稿占位数）"),
                ],
            ),
            Node(
                "关键计算与模板公式",
                [
                    Node("模板公式（自动）：收入小计=SUM(行8:12)；支出合计=行24+25+26；净现金流=行13−行27"),
                    Node("净现金流勾稽：模板净现金流（行28）↔ M03 净增加额（R31）"),
                    Node("金额口径：万元 = 元 / 10000；差异预警阈值 1 元起、2 万标红"),
                ],
            ),
            Node(
                "对账链（M03 四项桥接）",
                [
                    Node("经营流入 ↔ 模板收入小计（行13）"),
                    Node("流出合计 ↔ 模板支出合计（行27）"),
                    Node("非经营净额 ↔ 投资净额 + 筹资净额 + 汇率"),
                    Node("净增加额 ↔ 模板净现金流（行28）"),
                    Node("任一项 >2 万 → 报告标红，按《费用分类与抵消规则》§6 排查"),
                ],
            ),
            Node(
                "输出三件套（带时间戳，不覆盖历史）",
                [
                    Node("现金流量滚动预测_已填报_*.xlsx\n模板副本 + 自动填报汇总/分类明细/排除/差异预警/人工复核 5 表"),
                    Node("现金流量滚动预测_计算取数复核_*.xlsx\n逐笔分类与取数回溯"),
                    Node("现金流量滚动预测填报报告_*.md\n滚动填充 + M03 对账 + 分类汇总 + 差异预警 + 复核清单"),
                ],
            ),
        ],
    )


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    render_svg(
        tree_cashflow_articulation(),
        "思维导图：现金流量表（M03）科目勾稽关系",
        "数据基准：2026 年 10 月 M03（云南云泰商业管理有限公司汇总）｜金额单位：元｜生成：生成思维导图.py",
        OUT_DIR / "思维导图-现流表科目勾稽关系.svg",
    )
    render_svg(
        tree_data_flow(),
        "思维导图：文件关系与取数计算逻辑",
        "现金流滚动预测表自动填报 V1｜输入文件 → 分类 → 回填/滚动 → 对账 → 输出｜生成：生成思维导图.py",
        OUT_DIR / "思维导图-文件关系与取数计算逻辑.svg",
    )


if __name__ == "__main__":
    main()
