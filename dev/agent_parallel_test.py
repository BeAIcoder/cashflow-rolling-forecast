"""
High-Agency Parallel Skill 验证测试
=====================================
模拟多 Agent 并行处理不同账簿数据的场景
"""

import concurrent.futures
import json
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from typing import Dict, List


@dataclass
class LedgerTask:
    """账簿处理任务"""
    ledger_name: str
    transactions: List[Dict]
    rules: List[Dict]


@dataclass
class LedgerResult:
    """账簿处理结果"""
    ledger_name: str
    status: str
    classified_count: int
    duration_ms: float
    error: str = ""


def classify_transactions(task: LedgerTask) -> LedgerResult:
    """模拟单个 Agent 处理一个账簿的分类任务"""
    start = time.time()

    try:
        # 模拟分类处理
        classified = 0
        for tx in task.transactions:
            for rule in task.rules:
                if rule["keyword"] in tx.get("summary", ""):
                    classified += 1
                    break

        # 模拟处理耗时
        time.sleep(0.1)

        duration = (time.time() - start) * 1000
        return LedgerResult(
            ledger_name=task.ledger_name,
            status="SUCCESS",
            classified_count=classified,
            duration_ms=duration
        )
    except Exception as e:
        duration = (time.time() - start) * 1000
        return LedgerResult(
            ledger_name=task.ledger_name,
            status="FAILED",
            classified_count=0,
            duration_ms=duration,
            error=str(e)
        )


def test_sequential_processing():
    """测试串行处理"""
    ledgers = [
        LedgerTask("茶马花街", [
            {"summary": "茶马花街租金收入", "amount": 10000},
            {"summary": "茶马花街物业费", "amount": 5000},
        ], [{"keyword": "租金"}, {"keyword": "物业"}]),
        LedgerTask("金阶", [
            {"summary": "金阶水电费", "amount": 3000},
            {"summary": "金阶工资", "amount": 20000},
        ], [{"keyword": "水电"}, {"keyword": "工资"}]),
        LedgerTask("园城", [
            {"summary": "园城消防改造", "amount": 15000},
            {"summary": "园城绿化养护", "amount": 8000},
        ], [{"keyword": "消防"}, {"keyword": "绿化"}]),
    ]

    start = time.time()
    results = [classify_transactions(l) for l in ledgers]
    duration = (time.time() - start) * 1000

    assert all(r.status == "SUCCESS" for r in results), "串行处理有失败任务"
    return f"串行处理完成: {len(results)}个账簿, 总耗时{duration:.1f}ms"


def test_parallel_processing():
    """测试并行处理（模拟 high-agency-parallel）"""
    ledgers = [
        LedgerTask("茶马花街", [
            {"summary": "茶马花街租金收入", "amount": 10000},
            {"summary": "茶马花街物业费", "amount": 5000},
            {"summary": "茶马花街POS手续费", "amount": 200},
        ], [{"keyword": "租金"}, {"keyword": "物业"}, {"keyword": "手续费"}]),
        LedgerTask("金阶", [
            {"summary": "金阶水电费", "amount": 3000},
            {"summary": "金阶工资", "amount": 20000},
            {"summary": "金阶公积金", "amount": 2400},
        ], [{"keyword": "水电"}, {"keyword": "工资"}, {"keyword": "公积金"}]),
        LedgerTask("园城", [
            {"summary": "园城消防改造", "amount": 15000},
            {"summary": "园城绿化养护", "amount": 8000},
            {"summary": "园城保洁费", "amount": 3500},
        ], [{"keyword": "消防"}, {"keyword": "绿化"}, {"keyword": "保洁"}]),
        LedgerTask("总部", [
            {"summary": "总部银行手续费", "amount": 150},
            {"summary": "总部信息系统成本", "amount": 12000},
            {"summary": "总部工会经费", "amount": 5000},
        ], [{"keyword": "手续费"}, {"keyword": "信息系统"}, {"keyword": "工会"}]),
    ]

    start = time.time()
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as executor:
        futures = {executor.submit(classify_transactions, l): l.ledger_name for l in ledgers}
        results = []
        for future in concurrent.futures.as_completed(futures):
            results.append(future.result())

    duration = (time.time() - start) * 1000

    assert len(results) == 4, f"期望4个结果,实际{len(results)}"
    assert all(r.status == "SUCCESS" for r in results), "并行处理有失败任务"

    total_classified = sum(r.classified_count for r in results)
    return f"并行处理完成: {len(results)}个账簿, 分类{total_classified}笔, 总耗时{duration:.1f}ms"


def test_error_isolation():
    """测试错误隔离：单个 Agent 失败不影响其他 Agent"""
    def risky_classify(task: LedgerTask) -> LedgerResult:
        if task.ledger_name == "故障账簿":
            raise ValueError("模拟异常账簿")
        return classify_transactions(task)

    ledgers = [
        LedgerTask("正常账簿A", [{"summary": "测试", "amount": 100}], [{"keyword": "测试"}]),
        LedgerTask("故障账簿", [{"summary": "异常", "amount": 200}], [{"keyword": "异常"}]),
        LedgerTask("正常账簿B", [{"summary": "测试2", "amount": 300}], [{"keyword": "测试2"}]),
    ]

    results = []
    for l in ledgers:
        try:
            results.append(risky_classify(l))
        except Exception as e:
            results.append(LedgerResult(
                ledger_name=l.ledger_name,
                status="FAILED",
                classified_count=0,
                duration_ms=0,
                error=str(e)
            ))

    success_count = sum(1 for r in results if r.status == "SUCCESS")
    failed_count = sum(1 for r in results if r.status == "FAILED")

    assert success_count == 2, f"期望2个成功,实际{success_count}"
    assert failed_count == 1, f"期望1个失败,实际{failed_count}"
    return f"错误隔离验证: {success_count}个成功, {failed_count}个失败, 失败不影响其他任务"


def test_result_merge():
    """测试结果合并：模拟主 Agent 汇总所有子 Agent 输出"""
    sub_results = [
        LedgerResult("茶马花街", "SUCCESS", 45, 120.5),
        LedgerResult("金阶", "SUCCESS", 32, 98.3),
        LedgerResult("园城", "SUCCESS", 28, 105.7),
        LedgerResult("总部", "SUCCESS", 15, 85.2),
    ]

    total_transactions = sum(r.classified_count for r in sub_results)
    avg_duration = sum(r.duration_ms for r in sub_results) / len(sub_results)
    all_success = all(r.status == "SUCCESS" for r in sub_results)

    merged_report = {
        "summary": {
            "total_ledgers": len(sub_results),
            "total_classified": total_transactions,
            "avg_duration_ms": round(avg_duration, 2),
            "all_success": all_success
        },
        "details": [
            {"ledger": r.ledger_name, "count": r.classified_count, "duration_ms": round(r.duration_ms, 2)}
            for r in sub_results
        ]
    }

    assert total_transactions == 120, f"期望120笔,实际{total_transactions}"
    assert all_success, "所有子任务应全部成功"
    return json.dumps(merged_report, ensure_ascii=False, indent=2)


def main():
    print("=" * 60)
    print("High-Agency Parallel Skill 验证测试")
    print("=" * 60)

    tests = [
        ("PAR-01 串行处理基准", test_sequential_processing),
        ("PAR-02 并行处理（4账簿）", test_parallel_processing),
        ("PAR-03 错误隔离", test_error_isolation),
        ("PAR-04 结果合并", test_result_merge),
    ]

    passed = 0
    failed = 0

    for name, func in tests:
        print(f"\n执行: {name}")
        try:
            result = func()
            print(f"  结果: {result}")
            passed += 1
        except Exception as e:
            print(f"  失败: {type(e).__name__}: {e}")
            failed += 1

    print("\n" + "=" * 60)
    print("并行测试总结")
    print("=" * 60)
    print(f"总计: {len(tests)}, 通过: {passed}, 失败: {failed}")
    print(f"通过率: {passed/len(tests)*100:.1f}%")

    return 0 if failed == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
