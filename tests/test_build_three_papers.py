# -*- coding: utf-8 -*-
"""build_three_papers.py 格式兼容回归测试（不依赖 pytest）。"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import build_three_papers as btp  # noqa: E402


MD = """# 参考答案与评分标准

### 四、简答题

#### 第 1 题（U26，5 分）参考

**参考答案**
（2 分）输出：sum=10
（3 分）循环取个位。
**评分要点**
- （2 分）输出正确
- （3 分）说明循环

### 五、综合应用题

#### 第 2 题（U30，10 分）参考

**参考答案**
（4 分）指出错误。
（3 分）修正语句。
（3 分）测试用例。
**评分要点**
- （4 分）错误
- （3 分）修正
- （3 分）用例
"""

SPEC = {
    "pages": [
        {"blocks": [
            {"type": "heading", "text": "一、单项选择题"},
            {"type": "question", "text": "1、客观题（　）"},
            {"type": "heading", "text": "四、程序阅读题（共 1 题，5 分）"},
            {"type": "question", "text": "1、（5 分）阅读程序"},
            {"type": "code", "text": "int main(void) { return 0; }"},
            {"type": "heading", "text": "五、程序查错与测试题（共 1 题，10 分）"},
            {"type": "question", "text": "2、（10 分）找 bug"},
        ]}
    ]
}


def test_parse_subjective_accepts_sectioned_answer_md():
    parsed = btp.parse_subjective(MD)
    assert len(parsed) == 2
    assert "sum=10" in parsed[0][0]
    assert "测试用例" in parsed[1][0]


def test_subjective_stems_accepts_named_chapters():
    stems = btp.subjective_stems(SPEC)
    assert len(stems) == 2
    assert "阅读程序" in stems[0]
    assert "找 bug" in stems[1]
    assert "客观题" not in "".join(stems)


def test_subjective_stems_recognizes_yingyongti_chapter():
    """应用题是主观题大题的常见标题，漏识会让三卷同出断言失败。"""
    spec = {"pages": [{"blocks": [
        {"type": "heading", "text": "三、判断题（共10题）"},
        {"type": "question", "text": "1．客观题（　）"},
        {"type": "heading", "text": "四、简答题（共5题）"},
        {"type": "question", "text": "1．简述机器学习"},
        {"type": "heading", "text": "五、应用题（共4题）"},
        {"type": "question", "text": "1．某场景要用RAG，请设计流程"},
    ]}]}
    stems = btp.subjective_stems(spec)
    assert len(stems) == 2, stems
    assert "简述机器学习" in stems[0]
    assert "RAG" in stems[1]
    assert "客观题" not in "".join(stems)


def test_pipeline_template_tracks_template_and_scripts():
    cfg = json.loads((ROOT / "assets" / "pipeline.template.json").read_text(encoding="utf-8"))
    inputs = cfg["render"]["inputs"]
    assert "assets/reference.docx" in inputs
    assert "scripts/*.py" in inputs


def test_chaoxing_import_global_numbering_and_clean_answer(tmp=None):
    """导入版主观题必须全局连续编号，答案不得留反引号/列表符。"""
    import tempfile
    from docx import Document

    obj = [{"type": "单选题", "stem": "客观1（　）", "options": ["A. 甲", "B. 乙"],
            "answer": "A"}]
    md = """### 四、简答题
#### 第 1 题（U1，5 分）参考
**参考答案**
（2 分）输出：`sum=10`
（3 分）用 `%10` 取个位。
**评分要点**
- （2 分）输出正确
- （3 分）说明取个位

### 五、综合应用题
#### 第 2 题（U2，5 分）参考
**参考答案**
（5 分）找 bug。
**评分要点**
- （5 分）指出错误
"""
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "import.docx"
        btp.build_chaoxing_import(obj, SPEC, md, out)
        paras = [p.text for p in Document(out).paragraphs if p.text.strip()]
    import re
    nums = [int(m.group(1)) for p in paras if (m := re.match(r"^(\d+)\.【", p))]
    assert nums == list(range(1, len(nums) + 1)), nums  # 全局连续 1..N
    alltext = "\n".join(paras)
    assert "`" not in alltext and "**" not in alltext
    assert "sum=10" in alltext  # 反引号去掉但内容保留


def test_chaoxing_import_bracket_not_read_as_fill_blank():
    """导入版客观题题干不得留全角空格空括号「（　）」，否则学习通误判为填空题。"""
    import tempfile
    from docx import Document
    obj = [
        {"type": "单选题", "stem": "图灵测试关注的是机器能否（\u3000）。",
         "options": ["A. 甲", "B. 乙"], "answer": "A"},
        {"type": "判断题", "stem": "模型上线后仍要关注分布变化。（\u3000）",
         "options": ["A. 正确", "B. 错误"], "answer": "A"},
    ]
    md = """### 四、程序阅读题
#### 第 1 题（U1，5 分）参考
**参考答案**
（5 分）答要点。
**评分要点**
- （5 分）正确

### 五、程序查错与测试题
#### 第 2 题（U2，10 分）参考
**参考答案**
（10 分）找 bug。
**评分要点**
- （10 分）正确
"""
    with tempfile.TemporaryDirectory() as d:
        out = Path(d) / "import.docx"
        btp.build_chaoxing_import(obj, SPEC, md, out)
        paras = [p.text for p in Document(out).paragraphs if p.text.strip()]
    stems = [p for p in paras if p.startswith("1.") or p.startswith("2.")]
    assert len(stems) == 2
    for p in stems:
        assert "（\u3000）" not in p and "（" not in p and "(" not in p, p  # 空括号彻底删除
    assert stems[0].endswith("？"), stems[0]  # 疑问式改问号，题干通顺
    assert stems[1].endswith("。"), stems[1]  # 判断题保留句号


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
