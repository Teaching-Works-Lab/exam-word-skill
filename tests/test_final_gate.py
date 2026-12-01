# -*- coding: utf-8 -*-
"""check_final_gate.py 与 clean_markdown 回归测试（不依赖 pytest）。"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from derive_answer_keyed_from_docx import clean_markdown  # noqa: E402
import check_final_gate as gate  # noqa: E402


def test_clean_backtick():
    assert clean_markdown("输出：`sum=10`") == "输出：sum=10"


def test_clean_multiple_backticks():
    assert clean_markdown("`x << 1` 左移，`x >> 1` 右移") == "x << 1 左移，x >> 1 右移"


def test_clean_bold_and_bullet():
    assert clean_markdown("- （2 分）**输出：9**") == "（2 分）输出：9"


def test_clean_html_escape():
    assert clean_markdown("若 a &lt; b 则 a &amp; 1") == "若 a < b 则 a & 1"


def test_clean_preserves_c_code_text():
    # 自然语言里出现的 C 表达式不应被破坏
    s = "s[1] = s[0] 是结构体整体赋值"
    assert clean_markdown(s) == s


def test_gate_detects_backtick():
    """门禁正则确实命中反引号（单元级，不造 docx）。"""
    assert gate.BACKTICK.search("输出：`sum=10`")
    assert not gate.BACKTICK.search("输出：sum=10")


def test_gate_detects_html_and_ai():
    assert gate.HTML_ESC.search("a &lt; b")
    assert gate.AI_STAMP.search("作为一个AI，我为你生成了试卷")
    assert not gate.HTML_ESC.search("a < b")


def test_gate_checks_list_complete():
    assert set(gate.CHECKS) == {"no_backtick", "no_html_escape", "no_md_bold",
                                "no_bullet", "no_ai_stamp", "self_contained",
                                "no_reference_word", "no_placeholder",
                                "score_table_labels"}


def test_gate_detects_external_ref():
    """§15.7 外部引用：指向另一份文档才能判卷。"""
    assert gate.EXTERNAL_REF.search("参见答案册 T30")
    assert gate.EXTERNAL_REF.search("详见评分细则")
    assert gate.EXTERNAL_REF.search("见另册")
    assert not gate.EXTERNAL_REF.search("数据增强：对原图做旋转扩充样本")


def test_gate_detects_reference_label_but_not_body():
    """§15.8 只禁答案块标签行的"参考"，不误伤正文正常引用。"""
    assert gate.REFERENCE_LABEL.match("参考答案与评分要点：")
    assert gate.REFERENCE_LABEL.match("参考答案：")
    assert not gate.REFERENCE_LABEL.match("依据教材参考答案核对第3章")
    assert not gate.REFERENCE_LABEL.match("答案与评分要点：")


def test_gate_detects_placeholder():
    """§15.9 指向式占位：给线索不给答案。"""
    assert gate.PLACEHOLDER.search("参考 4 条")
    assert gate.PLACEHOLDER.search("提示词链：2；2；1")
    assert gate.PLACEHOLDER.search("可指出的点")
    assert gate.PLACEHOLDER.search("见下表")
    assert not gate.PLACEHOLDER.search("（3 分）数据增强：对原图做旋转、裁剪扩充样本")




def test_gate_score_table_labels():
    """§3 得分表行标签必须是 题号/得分/阅卷人（模板固定值）。"""
    import tempfile
    from docx import Document
    with tempfile.TemporaryDirectory() as d:
        f = Path(d) / "paper.docx"
        doc = Document()
        t = doc.add_table(rows=3, cols=2)
        t.rows[0].cells[0].text = "题号"
        t.rows[1].cells[0].text = "分数"   # 错误标签
        t.rows[2].cells[0].text = "得分"   # 错误标签
        doc.save(f)
        r = gate.audit(f)
        assert r["checks"]["score_table_labels"]["count"] == 1
        # 正确标签不命中
        t.rows[1].cells[0].text = "得分"
        t.rows[2].cells[0].text = "阅卷人"
        doc.save(f)
        assert gate.audit(f)["checks"]["score_table_labels"]["count"] == 0


if __name__ == "__main__":
    fns = [n for n in dir() if n.startswith("test_") and callable(globals()[n])]
    ok = 0
    for n in fns:
        try:
            globals()[n]()
            print("PASS", n)
            ok += 1
        except AssertionError as e:
            print("FAIL", n, e)
    print(f"{ok}/{len(fns)} passed")
    sys.exit(0 if ok == len(fns) else 1)
