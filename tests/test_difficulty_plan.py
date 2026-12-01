import json
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "check_difficulty_plan.py"


def run(records):
    with tempfile.TemporaryDirectory() as d:
        plan = Path(d) / "plan.json"
        plan.write_text(json.dumps(records, ensure_ascii=False), encoding="utf-8")
        p = subprocess.run([sys.executable, str(SCRIPT), str(plan)], capture_output=True, text=True)
        return p.returncode, p.stdout


def make(n, easy, mid, hard):
    out = []
    for i in range(1, n + 1):
        lv = "易" if i <= easy else ("中" if i <= easy + mid else "难")
        out.append({"no": i, "difficulty": lv, "type": "综合应用题" if lv == "难" else "单选题"})
    return out


def test_71_ratio_25_7_2_passes():
    """34题 25/7/2 = 73.5%/20.6%/5.9%，符合71号文件。"""
    code, out = run(make(34, 25, 7, 2))
    assert code == 0, out
    assert '"verdict": "PASS"' in out


def test_71_ratio_24_8_2_passes():
    code, out = run(make(34, 24, 8, 2))
    assert code == 0, out


def test_71_ratio_24_7_3_passes():
    code, out = run(make(34, 24, 7, 3))
    assert code == 0, out


def test_all_easy_default_fails():
    code, out = run(make(34, 34, 0, 0))
    assert code == 1
    assert '易 count 34 outside' in out


def test_too_many_hard_fails():
    code, out = run(make(34, 14, 11, 9))
    assert code == 1
    assert '难 count 9 outside' in out
    assert '中 count 11 outside' in out


def test_easy_below_70_fails():
    code, out = run(make(34, 23, 8, 3))
    assert code == 1
    assert '易 count 23 outside' in out


def test_invalid_difficulty_rejected():
    records = make(34, 25, 7, 2)
    records[0]["difficulty"] = "很难"
    code, out = run(records)
    assert code == 1
    assert "invalid difficulty" in out
