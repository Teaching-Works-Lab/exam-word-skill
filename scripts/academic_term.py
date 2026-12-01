# -*- coding: utf-8 -*-
"""按当前日期自动推算学年学期——禁止沿用模板默认值。

规则（中国高校常规学期划分）：
  * 9 月 1 日 – 次年 1 月 31 日：秋季 → 第一学期
  * 2 月 1 日 – 8 月 31 日：春季 → 第二学期

例：2026-12-01 → 2026－2027学年第一学期
    2026-03-15 → 2025－2026学年第二学期
    2026-09-01 → 2026－2027学年第一学期
    2027-01-20 → 2026－2027学年第一学期
    2026-08-20 → 2025－2026学年第二学期

用法：
    python scripts/academic_term.py                # 打印今天应写的学期
    python scripts/academic_term.py 2026-12-01     # 打印指定日期的学期
    from academic_term import current_term, check_term_in_text
"""
import argparse
import datetime as _dt
import re
import sys

TERM_RE = re.compile(
    r"(20\d{2})\s*[－—–-]\s*(20\d{2})\s*学年第\s*([一二12])\s*学期")


def term_for(date):
    """返回 date（date/datetime/ISO 字符串）对应的学期字符串。"""
    if isinstance(date, str):
        date = _dt.date.fromisoformat(date[:10])
    elif isinstance(date, _dt.datetime):
        date = date.date()
    if not isinstance(date, _dt.date):
        raise TypeError(f"Unsupported date: {date!r}")
    if date.month >= 9 or date.month == 1:
        start = date.year if date.month >= 9 else date.year - 1
        return f"{start}－{start + 1}学年第一学期"
    start = date.year - 1
    return f"{start}－{start + 1}学年第二学期"


def current_term(today=None):
    return term_for(today or _dt.date.today())


def parse_term(text):
    """从卷头文本中解析学期，返回 (start_year, end_year, 1|2)；无匹配返回 None。"""
    m = TERM_RE.search(str(text or ""))
    if not m:
        return None
    n = 1 if m.group(3) in ("一", "1") else 2
    return int(m.group(1)), int(m.group(2)), n


def check_term_in_text(text, today=None):
    """校验文本里的学期是否等于 today 应写的学期。

    返回 (ok, found, expected)：文本里没有学期时 ok=True（导入版无卷头），
    有学期但不符时 ok=False。
    """
    found = parse_term(text)
    expected = parse_term(current_term(today))
    if found is None:
        return True, None, expected
    return found == expected, found, expected


def main(argv=None):
    ap = argparse.ArgumentParser(description="按日期推算学年学期（禁止沿用模板默认值）")
    ap.add_argument("date", nargs="?", help="ISO 日期，如 2026-12-01；不传则用今天")
    ap.add_argument("--check", metavar="TEXT", help="校验文本中的学期是否与当天一致")
    args = ap.parse_args(argv)
    date = args.date or _dt.date.today()
    expected = term_for(date)
    if args.check is not None:
        ok, found, _ = check_term_in_text(args.check, date)
        print(f"卷头学期={found[0]}－{found[1]}学年第{'一' if found[2] == 1 else '二'}学期"
              if found else "卷头学期=（未找到）")
        print(f"应为={expected}")
        print("PASS" if ok else "FAIL")
        return 0 if ok else 1
    print(expected)
    return 0


if __name__ == "__main__":
    sys.exit(main())
