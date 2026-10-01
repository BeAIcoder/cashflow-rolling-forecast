"""分类规则单一权威源同步脚本（2026-10-01 建立，方案丙/核心库化）

- 权威源（唯一可手改）：../费用分类汇总系统-v2.0/classification_rules.json
  （公开仓 BeAIcoder/expense-classification，规则数据化后的单一来源）
- 消费副本（自动生成）：本仓 rules_shared/classification_rules.json
- 只做字节复制 + 漂移检查。JSON 不支持注释，故同步状态写入
  rules_shared/.sync_state.json（源文件哈希 + 同步时间）。

用法：
    python sync_classification_rules.py          # 执行同步（覆盖消费副本）
    python sync_classification_rules.py --check  # 漂移检查（有差异退出码 1）

治理约定（详见 rules_shared/README.md）：
- 共享分类规则只允许改权威源，改完跑本脚本同步；
- V1 项目私有规则（乙方/甲方行键、工会划拨、待确认款项等）不进共享文件；
- 引擎接线（R-5，已默认开启——2026-10-01 裁决确认）：cashflow_autofill.py
  默认在一级规则与 CSV 规则之间插入共享规则 tier（--no-shared-rules 可关闭），
  详见 rules_shared/README.md；本脚本职责不变，仅保证副本不漂移。
"""

import hashlib
import json
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
SRC = HERE.parent.parent / "费用分类汇总系统-v2.0" / "classification_rules.json"
DST = HERE / "rules_shared" / "classification_rules.json"
STATE = HERE / "rules_shared" / ".sync_state.json"

HEADER_NOTE = (
    "【自动生成】由 V1/sync_classification_rules.py 从 "
    "../费用分类汇总系统-v2.0/classification_rules.json 同步，禁止手改；"
    "修改共享分类规则请改权威源后重新执行同步。"
)


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _write_state(digest: str) -> None:
    STATE.parent.mkdir(parents=True, exist_ok=True)
    STATE.write_text(json.dumps(
        {"source": str(SRC), "sha256": digest, "synced_at": datetime.now().isoformat(timespec="seconds"),
         "note": HEADER_NOTE},
        ensure_ascii=False, indent=2),
        encoding="utf-8")


def main() -> int:
    if not SRC.exists():
        print(f"权威源不存在: {SRC}\n（方案丙要求 v2.0 公开仓与本仓同级；"
              f"若目录结构不同请修改本脚本顶部的 SRC）")
        return 2

    if "--check" in sys.argv:
        if not DST.exists():
            print("消费副本不存在，需要执行一次同步")
            return 1
        src_d, dst_d = _sha256(SRC), _sha256(DST)
        if src_d != dst_d:
            print(f"检测到漂移: 权威源 {src_d[:12]} != 消费副本 {dst_d[:12]}，请执行同步")
            return 1
        print(f"分类规则副本无漂移（sha256 {src_d[:12]}）")
        return 0

    payload = SRC.read_bytes()
    # 先校验源是合法 JSON 再落盘副本：源损坏时不静默扩散
    json.loads(payload.decode("utf-8"))
    DST.parent.mkdir(parents=True, exist_ok=True)
    DST.write_bytes(payload)
    _write_state(_sha256(SRC))
    print(f"已同步: {SRC.name} -> {DST.relative_to(HERE)}（{DST.stat().st_size} 字节）")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
