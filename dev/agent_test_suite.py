"""
Trae 智能体 Solo Code 调用测试套件
=====================================
测试目标：验证智能体能够正常通过 solo code 调用执行各类任务
"""

import json
import sys
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Callable


class TestResult:
    """测试结果记录器"""
    def __init__(self, test_name: str):
        self.test_name = test_name
        self.status = "PENDING"
        self.start_time = None
        self.end_time = None
        self.duration_ms = 0
        self.expected = None
        self.actual = None
        self.error = None
        self.details = []

    def start(self):
        self.start_time = datetime.now()
        self.status = "RUNNING"

    def pass_test(self, actual: Any, details: str = ""):
        self.end_time = datetime.now()
        self.duration_ms = (self.end_time - self.start_time).total_seconds() * 1000
        self.status = "PASSED"
        self.actual = actual
        if details:
            self.details.append(details)

    def fail_test(self, error: Exception, actual: Any = None):
        self.end_time = datetime.now()
        self.duration_ms = (self.end_time - self.start_time).total_seconds() * 1000
        self.status = "FAILED"
        self.error = str(error)
        self.actual = actual
        self.details.append(traceback.format_exc())

    def to_dict(self) -> Dict:
        return {
            "test_name": self.test_name,
            "status": self.status,
            "duration_ms": round(self.duration_ms, 2),
            "expected": self.expected,
            "actual": self.actual,
            "error": self.error,
            "details": self.details
        }


class AgentTestSuite:
    """智能体测试套件"""

    def __init__(self):
        self.results: List[TestResult] = []
        self.summary = {
            "total": 0,
            "passed": 0,
            "failed": 0,
            "pending": 0,
            "start_time": datetime.now().isoformat(),
            "end_time": None
        }

    def run_test(self, test_name: str, test_func: Callable, *args, **kwargs) -> TestResult:
        """执行单个测试用例"""
        result = TestResult(test_name)
        result.start()
        self.summary["total"] += 1

        try:
            actual = test_func(*args, **kwargs)
            result.pass_test(actual, f"函数 {test_func.__name__} 执行成功")
            self.summary["passed"] += 1
        except Exception as e:
            result.fail_test(e)
            self.summary["failed"] += 1

        self.results.append(result)
        return result

    def generate_report(self) -> str:
        """生成测试报告"""
        self.summary["end_time"] = datetime.now().isoformat()

        report_lines = [
            "=" * 60,
            "Trae 智能体 Solo Code 调用测试报告",
            "=" * 60,
            f"测试时间: {self.summary['start_time']}",
            f"总计测试: {self.summary['total']}",
            f"通过: {self.summary['passed']}",
            f"失败: {self.summary['failed']}",
            f"通过率: {self.summary['passed']/max(self.summary['total'],1)*100:.1f}%",
            "=" * 60,
            ""
        ]

        for result in self.results:
            report_lines.extend([
                f"\n【{result.test_name}】",
                f"状态: {result.status}",
                f"耗时: {result.duration_ms}ms",
            ])
            if result.error:
                report_lines.append(f"错误: {result.error}")
            if result.actual is not None:
                report_lines.append(f"实际结果: {result.actual}")
            if result.details:
                report_lines.append("详细日志:")
                for detail in result.details:
                    report_lines.append(f"  - {detail}")

        report_lines.extend([
            "",
            "=" * 60,
            "测试结束",
            "=" * 60
        ])

        return "\n".join(report_lines)


# ==================== 测试用例函数 ====================

def test_simple_math():
    """测试用例 1: 简单数学运算"""
    a, b = 10, 20
    result = a + b
    assert result == 30, f"期望 30, 实际 {result}"
    return result


def test_string_manipulation():
    """测试用例 2: 字符串处理"""
    text = "  Hello Trae Agent  "
    result = text.strip().upper().replace("AGENT", "智能体")
    assert "智能体" in result, f"字符串处理失败: {result}"
    return result


def test_list_comprehension():
    """测试用例 3: 列表推导式复杂逻辑"""
    numbers = list(range(1, 101))
    primes = [n for n in numbers if n > 1 and all(n % i != 0 for i in range(2, int(n**0.5) + 1))]
    assert len(primes) == 25, f"期望 25 个质数, 实际 {len(primes)}"
    assert primes[:5] == [2, 3, 5, 7, 11], f"前5个质数不匹配: {primes[:5]}"
    return primes


def test_dict_nested_logic():
    """测试用例 4: 嵌套字典复杂逻辑"""
    data = {
        "users": [
            {"name": "Alice", "age": 30, "scores": [85, 90, 88]},
            {"name": "Bob", "age": 25, "scores": [78, 82, 80]},
            {"name": "Charlie", "age": 35, "scores": [92, 95, 94]}
        ]
    }

    avg_scores = {
        user["name"]: sum(user["scores"]) / len(user["scores"])
        for user in data["users"]
    }

    top_performer = max(avg_scores, key=avg_scores.get)
    assert top_performer == "Charlie", f"期望 Charlie, 实际 {top_performer}"
    assert avg_scores["Charlie"] == 93.66666666666667, f"平均分计算错误"
    return avg_scores


def test_file_io_simulation():
    """测试用例 5: 文件 I/O 逻辑模拟"""
    import tempfile
    import os

    test_data = {"key": "value", "numbers": [1, 2, 3], "nested": {"a": 1}}

    with tempfile.NamedTemporaryFile(mode='w', suffix='.json', delete=False, encoding='utf-8') as f:
        json.dump(test_data, f, ensure_ascii=False)
        temp_path = f.name

    try:
        with open(temp_path, 'r', encoding='utf-8') as f:
            loaded = json.load(f)
        assert loaded == test_data, f"数据不一致: {loaded}"
        return loaded
    finally:
        os.unlink(temp_path)


def test_error_handling():
    """测试用例 6: 错误处理机制"""
    def risky_operation(divisor: int) -> float:
        if divisor == 0:
            raise ValueError("除数不能为零")
        return 100 / divisor

    try:
        risky_operation(0)
        assert False, "应该抛出异常"
    except ValueError as e:
        assert str(e) == "除数不能为零"
        return str(e)


def test_recursive_logic():
    """测试用例 7: 递归逻辑"""
    def fibonacci(n: int) -> int:
        if n <= 1:
            return n
        return fibonacci(n - 1) + fibonacci(n - 2)

    result = fibonacci(10)
    assert result == 55, f"期望 55, 实际 {result}"
    return result


def test_lambda_map_filter():
    """测试用例 8: Lambda + Map + Filter 复杂组合"""
    data = [
        {"name": "product_a", "price": 100, "category": "A"},
        {"name": "product_b", "price": 200, "category": "B"},
        {"name": "product_c", "price": 150, "category": "A"},
        {"name": "product_d", "price": 300, "category": "C"}
    ]

    # 过滤 category A, 价格增加 10%, 提取名称
    result = list(map(
        lambda x: x["name"].upper(),
        filter(lambda x: x["category"] == "A", data)
    ))

    expected = ["PRODUCT_A", "PRODUCT_C"]
    assert result == expected, f"期望 {expected}, 实际 {result}"
    return result


def test_class_instantiation():
    """测试用例 9: 类实例化与方法调用"""
    class Calculator:
        def __init__(self):
            self.history = []

        def add(self, a: int, b: int) -> int:
            result = a + b
            self.history.append(f"{a} + {b} = {result}")
            return result

        def get_history(self) -> List[str]:
            return self.history.copy()

    calc = Calculator()
    result = calc.add(5, 3)
    assert result == 8, f"期望 8, 实际 {result}"
    assert len(calc.get_history()) == 1, "历史记录数量不匹配"
    return calc.get_history()


def test_generator_expression():
    """测试用例 10: 生成器表达式大数据处理"""
    gen = (x * x for x in range(1000000) if x % 2 == 0)
    first_ten = [next(gen) for _ in range(10)]
    expected = [0, 4, 16, 36, 64, 100, 144, 196, 256, 324]
    assert first_ten == expected, f"生成器结果不匹配: {first_ten}"
    return first_ten


# ==================== 主程序 ====================

def main():
    print("=" * 60)
    print("Trae 智能体 Solo Code 调用测试启动")
    print("=" * 60)

    suite = AgentTestSuite()

    # 基础功能测试
    suite.run_test("TC-01 简单数学运算", test_simple_math)
    suite.run_test("TC-02 字符串处理", test_string_manipulation)
    suite.run_test("TC-03 列表推导式", test_list_comprehension)

    # 复杂逻辑测试
    suite.run_test("TC-04 嵌套字典逻辑", test_dict_nested_logic)
    suite.run_test("TC-05 文件 I/O 模拟", test_file_io_simulation)
    suite.run_test("TC-06 错误处理机制", test_error_handling)
    suite.run_test("TC-07 递归逻辑", test_recursive_logic)
    suite.run_test("TC-08 Lambda组合", test_lambda_map_filter)
    suite.run_test("TC-09 类实例化", test_class_instantiation)
    suite.run_test("TC-10 生成器表达式", test_generator_expression)

    # 生成并输出报告
    report = suite.generate_report()
    print(report)

    # 保存报告到文件
    report_path = f"agent_test_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
    with Path(report_path).open('w', encoding='utf-8') as f:
        json.dump({
            "summary": suite.summary,
            "results": [r.to_dict() for r in suite.results]
        }, f, ensure_ascii=False, indent=2)

    print(f"\n详细报告已保存至: {report_path}")

    # 返回退出码
    return 0 if suite.summary["failed"] == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
