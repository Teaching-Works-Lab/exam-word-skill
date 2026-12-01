#!/usr/bin/env python3
"""学习通题库导入前的难度分布门禁（依据校字〔2026〕71号）。

71号文件「试题难易度控制」硬性比例：
  基本理论知识要求（易）  70%-75%
  中等难度（中）          20%-25%
  难度较大（难）           5%-10%
A/B 两套试卷在题量、题型及难易程度等方面基本一致。

背景：学习通 Word 智能导入会把整卷题全部标成默认 0.8（易），
这是"客观题碰巧合格、主观题全错"的假象；必须按 71 号比例逐题重新分布。

输入 JSON 两种形式：
  [{"no":1,"difficulty":"易","type":"单选题"}, ...]
  {"questions":[{"no":1,"difficulty":"易","type":"单选题"}, ...]}

输出 JSON：verdict / distribution / ratios / expected_ranges / groups / violations。
退出码：PASS=0，FAIL=1，输入错误=2。
"""
from __future__ import annotations

import argparse
import json
import math
import sys
from collections import Counter, OrderedDict
from pathlib import Path

VALID = ("易", "中", "难")
# 71号文件：易 70-75%，中 20-25%，难 5-10%
RANGES = {"易": (0.70, 0.75), "中": (0.20, 0.25), "难": (0.05, 0.10)}


def load_questions(path: Path):
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise ValueError(f"cannot parse JSON: {exc}")
    if isinstance(data, dict):
        data = data.get("questions")
    if not isinstance(data, list) or not data:
        raise ValueError("expected a non-empty list of questions")
    normalized = []
    for i, item in enumerate(data, 1):
        if not isinstance(item, dict):
            raise ValueError(f"item {i} is not an object")
        no = item.get("no", i)
        if not isinstance(no, int):
            raise ValueError(f"item {i}: no must be int")
        normalized.append({
            "no": no,
            "difficulty": str(item.get("difficulty", "")).strip(),
            "type": str(item.get("type", "")).strip(),
            "stem": str(item.get("stem", "")).strip(),
        })
    return normalized


def expected_counts(total):
    """71号比例在给定题数下的整数可行区间 [ceil(low*n), floor(high*n)]。"""
    out = {}
    for level, (low, high) in RANGES.items():
        lo = math.ceil(low * total - 1e-9)
        hi = math.floor(high * total + 1e-9)
        out[level] = [lo, hi]
    return out


def check(questions):
    violations = []
    nos = [q["no"] for q in questions]
    if len(set(nos)) != len(nos):
        violations.append("duplicate question numbers")
    if sorted(nos) != list(range(min(nos), min(nos) + len(nos))):
        violations.append("question numbers are not consecutive")
    bad = [q["no"] for q in questions if q["difficulty"] not in VALID]
    if bad:
        violations.append(f"invalid difficulty on questions: {bad}")

    valid = [q for q in questions if q["difficulty"] in VALID]
    counts = Counter(q["difficulty"] for q in valid)
    dist = {k: counts.get(k, 0) for k in VALID}
    total = len(valid)
    ratios = {k: round(dist[k] / total, 4) if total else 0 for k in VALID}
    ranges = expected_counts(total)

    for level in VALID:
        lo, hi = ranges[level]
        if not (lo <= dist[level] <= hi):
            violations.append(
                f"{level} count {dist[level]} outside 71号 requirement "
                f"[{lo}, {hi}] of {total} ({ratios[level]:.1%})"
            )

    groups = OrderedDict()
    for level in VALID:
        groups[level] = [q["no"] for q in valid if q["difficulty"] == level]

    return {
        "verdict": "FAIL" if violations else "PASS",
        "standard": "校字〔2026〕71号 试题难易度控制",
        "total": total,
        "distribution": dist,
        "ratios": ratios,
        "expected_counts": ranges,
        "groups": groups,
        "violations": violations,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="学习通题库导入难度分布门禁（71号文件）")
    ap.add_argument("plan", type=Path, help="题目难度方案 JSON")
    args = ap.parse_args(argv)
    try:
        questions = load_questions(args.plan)
    except Exception as exc:
        print(json.dumps({"verdict": "ERROR", "error": str(exc)}, ensure_ascii=False, indent=2))
        return 2
    result = check(questions)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if result["verdict"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
