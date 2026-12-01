# -*- coding: utf-8 -*-
"""统一测试入口：同时执行 unittest.TestCase 与函数式 test_* 测试。

背景（2026-12-01 复盘）：本仓库混用两种测试写法，`python -m unittest discover`
只收集 TestCase 类，test_final_gate.py / test_build_three_papers.py 等文件里的
模块级 `test_*` 函数根本没被执行——于是"34/34 通过"掩盖了门禁测试没跑的事实。
交付前一律用本脚本，禁止只靠 unittest discover。
"""
import importlib.util
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TESTS = ROOT / "tests"
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))


def run_unittest_cases():
    suite = unittest.defaultTestLoader.discover(
        str(TESTS), pattern="test_*.py", top_level_dir=str(TESTS))
    result = unittest.TextTestRunner(verbosity=0).run(suite)
    failures = [f"{t}: {e}" for t, e in
                result.failures + result.errors]
    return result.testsRun, failures


def run_function_tests():
    total = 0
    failures = []
    for path in sorted(TESTS.glob("test_*.py")):
        if not re.search(r"^def test_", path.read_text(encoding="utf-8"), re.M):
            continue
        module_name = "_gate_fn_" + path.stem
        spec = importlib.util.spec_from_file_location(module_name, path)
        module = importlib.util.module_from_spec(spec)
        sys.modules[module_name] = module
        spec.loader.exec_module(module)
        for name in sorted(dir(module)):
            if not name.startswith("test_"):
                continue
            fn = getattr(module, name)
            if not callable(fn):
                continue
            total += 1
            try:
                fn()
            except Exception as exc:  # noqa: BLE001 - 测试失败要全部报出
                failures.append(f"{path.name}::{name}: {type(exc).__name__}: {exc}")
    return total, failures


def main():
    n1, f1 = run_unittest_cases()
    n2, f2 = run_function_tests()
    failures = f1 + f2
    print(f"unittest TestCase: {n1}  |  函数式 test_*: {n2}  |  合计: {n1 + n2}")
    for item in failures:
        print("FAIL", item)
    if failures:
        print(f"结论：FAIL（{len(failures)} 项未通过）")
        return 1
    print("结论：PASS — 全部测试通过")
    return 0


if __name__ == "__main__":
    sys.exit(main())
