# -*- coding: utf-8 -*-
"""最终交付强制门禁（§15.6 长约束 / 最后一道保险）。

定位：**独立于生成时清理**。生成脚本负责"产出时 clean"，本门禁负责
"交付前 verify"——直接读成品 DOCX 的卷面文本，任何 Markdown/HTML 残留或
AI 痕迹都让整条流水线 fail-fast。这样即使换了生成路径、历史文件、人工
粘贴，只要卷面带残留就过不了关。

检查项（全部从成品 DOCX 客观读取，不依赖生成过程）
------------------------------------------------
1. ``no_backtick``      卷面无反引号 `（Markdown 行内代码标记误印）
2. ``no_html_escape``   无 &lt; &gt; &amp; &quot; &#39; 等 HTML 转义残留
3. ``no_md_bold``       无 ** / __ 强调标记残留
4. ``no_bullet``        自然语言段落无行首 "- " / "* " 列表标记
5. ``no_ai_stamp``      无"作为AI/以下是/希望这些对你/Ok, here"等 AI 痕迹
6. ``self_contained``   答案无外部引用（参见答案册 Txx / 详见评分细则 / 见另册）
7. ``no_reference_word`` 答案块标签不带"参考"二字（暗示另有一份更权威答案）
8. ``no_placeholder``   答案块无指向式占位（参考 4 条 / 提示词链：2；2；1 / 可指出的点）
9. ``score_table_labels`` 卷首得分表行标签为「题号 / 得分 / 阅卷人」（模板固定值，§3）
10. ``academic_term_current`` 卷头学期按当天日期自动推算，不许沿用模板旧学期（§18）
空段落/空白页由 check_pdf_pages.py 单独把关（表格布局需要空段，此处不查）。
检查 6-8 只针对**答案类文档**（文件名含"答案/标注/评分"或 --answer-key 显式指定），
学生卷不含答案、题干中出现"参考教材"属正常，不参与这三项。

豁免：C 代码段落（含 ``#include`` / ``int main`` / ``w:br`` 软换行的段）
不参与 1-5 检查——代码里的 ``*``、``/* */``、``#`` 都是合法 C 语法。
代码排版由 check_code_layout.py 单独把关，职责不重叠。

用法
----
    python check_final_gate.py paper.docx
    python check_final_gate.py paper-answer.docx --json report.json
    # 批量
    for f in *.docx; do python check_final_gate.py "$f" || exit 1; done

退出码：0=PASS；1=发现残留（FAIL）；2=文件不可读/无内容。
"""
import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

BACKTICK = re.compile(r"`")
HTML_ESC = re.compile(r"&(?:lt|gt|amp|quot|nbsp|apos|#\d+);", re.I)
MD_BOLD = re.compile(r"\*\*|__")
BULLET = re.compile(r"^\s*[-+*]\s+\S")
AI_STAMP = re.compile(
    r"(作为(?:一个)?AI|我是AI|以下(?:是|为)[^。\n]{0,12}(?:试卷|答案|内容)|"
    r"希望(?:这|以上)[^。\n]{0,10}(?:帮助|有用)|祝你|Here(?:'s| is)|Ok[, ]|"
    r"注[：:]?\s*本(?:试卷|答案)[^。\n]{0,20}(?:由|经)AI)", re.I)

CHECKS = ("no_backtick", "no_html_escape", "no_md_bold",
          "no_bullet", "no_ai_stamp", "self_contained",
          "no_reference_word", "no_placeholder", "score_table_labels",
          "academic_term_current")
ANSWER_CHECKS = ("self_contained", "no_reference_word", "no_placeholder")

# 外部引用：指向另一份文档才能判卷（§15.7）
EXTERNAL_REF = re.compile(
    r"(参见|详见|另见|见)\s*(答案册|评分细则|另册|参考答案|标准答案|另卷|附件)"
    r"|参见\s*[A-Z]?\d+|见另册|答案另附|另附答案|详见配套")
# 答案块标签里的"参考"二字：暗示另有权威答案（§15.7 用户硬规则）
# 只匹配"参考答案[:：]"这种标签形态，不误伤正文"参考教材第3章"
REFERENCE_LABEL = re.compile(r"^\s*参考答案(?:与评分(?:要点|细则|标准))?\s*[:：]\s*$")
# 指向式占位：给线索不给答案（§15.9）
PLACEHOLDER = re.compile(
    r"参考\s*[一二三四五六七八九十\d]+\s*条|参考拆法|参考写法|提示词链\s*[:：]\s*[\d；;]+"
    r"|可指出的点|见下表|答案略|略$|此处省略|按上述方法|如前所述")


def is_code_para(p):
    """代码段豁免：含软换行或典型 C 语法标记。"""
    if any(True for _ in p.iter(qn("w:br"))):
        return True
    t = "".join(x.text or "" for x in p.iter(qn("w:t")))
    return any(k in t for k in ("#include", "int main", "#define", "printf(", "scanf("))


def audit(docx_path, answer_key=False):
    doc = Document(str(docx_path))
    answer_mode = answer_key or any(k in Path(docx_path).name for k in ('答案', '标注', '评分'))
    findings = {k: [] for k in CHECKS}
    for idx, p in enumerate(doc.element.body.iter(qn("w:p"))):
        text = "".join(t.text or "" for t in p.iter(qn("w:t")))
        if not text.strip():
            continue
        if is_code_para(p):
            continue
        for name, pat in (("no_backtick", BACKTICK), ("no_html_escape", HTML_ESC),
                          ("no_md_bold", MD_BOLD), ("no_ai_stamp", AI_STAMP)):
            if pat.search(text):
                findings[name].append({"para": idx, "text": text[:90]})
        if BULLET.match(text):
            findings["no_bullet"].append({"para": idx, "text": text[:90]})
        if answer_mode:
            if EXTERNAL_REF.search(text):
                findings["self_contained"].append({"para": idx, "text": text[:90]})
            if REFERENCE_LABEL.match(text):
                findings["no_reference_word"].append({"para": idx, "text": text[:90]})
            if PLACEHOLDER.search(text.strip()):
                findings["no_placeholder"].append({"para": idx, "text": text[:90]})

    # 卷头学期（§18）：按当天日期自动推算，禁止沿用模板默认值
    from academic_term import check_term_in_text
    header_text = "\n".join(p.text for p in doc.paragraphs[:8])
    term_ok, found, expected = check_term_in_text(header_text)
    if not term_ok:
        findings["academic_term_current"].append({
            "para": -2,
            "text": f"卷头学期={found[0]}－{found[1]}学年第{'一' if found[2] == 1 else '二'}学期；"
                    f"按今天应为 {expected[0]}－{expected[1]}学年第{'一' if expected[2] == 1 else '二'}学期"})

    # 得分表行标签（§3）：模板固定「题号/得分/阅卷人」，spec 写成「分数/得分」会覆盖错
    if doc.tables:
        first = doc.tables[0]
        labels = [row.cells[0].text.strip() for row in first.rows]
        if labels and labels[0] == "题号" and labels != ["题号", "得分", "阅卷人"]:
            findings["score_table_labels"].append(
                {"para": -1, "text": "得分表行标签：%s（应为 题号/得分/阅卷人）" % " / ".join(labels)})

    checks = {k: {"pass": len(v) == 0, "count": len(v), "samples": v[:6]}
              for k, v in findings.items()}
    passed = all(c["pass"] for c in checks.values())
    return {"file": str(docx_path), "passed": passed,
            "verdict": "PASS" if passed else "FAIL", "checks": checks}


def main(argv=None):
    ap = argparse.ArgumentParser(description="最终交付强制门禁：卷面 Markdown/HTML/AI 残留扫描")
    ap.add_argument("docx", nargs="+", help="待检查的 DOCX（可多个）")
    ap.add_argument("--json", dest="json_out", help="JSON 报告输出路径")
    ap.add_argument("--answer-key", action="store_true", help="强制按答案类文档检查 6-8 项（默认按文件名判断）")
    args = ap.parse_args(argv)

    reports = []
    for f in args.docx:
        try:
            reports.append(audit(f, answer_key=args.answer_key))
        except Exception as e:  # noqa: BLE001
            reports.append({"file": f, "passed": False, "verdict": "ERROR",
                            "error": f"{type(e).__name__}: {e}", "checks": {}})

    all_pass = all(r["passed"] for r in reports)
    print("=" * 64)
    print("最终交付强制门禁（§15.6 长约束）")
    print("=" * 64)
    for r in reports:
        print(f"\n[{r['verdict']}] {Path(r['file']).name}")
        if r["verdict"] == "ERROR":
            print("   ", r["error"])
            continue
        for name, c in r["checks"].items():
            mark = "✔" if c["pass"] else "✘"
            print(f"  {mark} {name:18s} {c['count']} 处")
            for s in c["samples"][:3]:
                print(f"        p{s['para']}: {s['text']}")
    print("\n结论：" + ("PASS — 全部卷面干净" if all_pass else "FAIL — 存在残留，禁止交付"))

    if args.json_out:
        Path(args.json_out).write_text(
            json.dumps(reports, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if all_pass else 1


if __name__ == "__main__":
    sys.exit(main())
