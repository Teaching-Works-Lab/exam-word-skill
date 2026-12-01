# -*- coding: utf-8 -*-
"""按 exam-word-skill §11 从 C&C++ A 卷学生卷派生卷面标注答案卷。

三改：①卷头「（A 卷）」→「（A 卷）答案」；②客观题答案填入题干原括号；
③主观题答题留白换成统一标签 + 逐条带分值要点。保留学号栏与得分表（留空）。
"""
import sys, json, re, shutil
from pathlib import Path
from copy import deepcopy
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SKILL = Path("/Users/aa/.workbuddy/skills/exam-word-skill")
sys.path.insert(0, str(SKILL / "scripts"))
import build_from_spec as bfs

STUDENT = Path("/Users/aa/WorkBuddy/2026-11-24-06-41-18/outputs/学习通_C&C++Ⅰ_期末试卷_v1_标准卷.docx")
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("answer-keyed.docx")
TMPL = SKILL / "assets/reference.docx"

# ① 客观题答案：按卷面位置（一、1~10；二、1~5；三、1~10），来自答案 md 速查表
OBJ = {
    "一": ["B","B","B","A","C","B","C","B","B","C"],
    "二": ["ABC","ABC","ABC","ABC","ABC"],
    "三": ["√","×","√","√","√","×","√","√","√","×"],
}
SUBJ_HEADS = {"四": "四、", "五": "五、", "六": "六、"}

# ③ 主观题要点：来自答案 md 的参考答案/评分细则；每项 (分值, 文本)
# 每题各要点分值合计 == 满分
RUBRIC = {
 "四": [
   [  # 四、1 (5分)
     (2, "输出：sum=10"),
     (3, "计算整数 1234 的各位数字之和（1+2+3+4=10）；通过 %10 取个位、/10 去掉个位循环实现。"),
   ],
   [  # 四、2 (5分)
     (2, "输出：s=15"),
     (3, "筛选出主对角线元素 a[0][0]、a[1][1]、a[2][2]，即 1、5、9（和为 15）。"),
   ],
   [  # 四、3 (5分)
     (3, "输出：24 6"),
     (2, "x<<1 左移一位相当于乘 2（12→24）；x>>1 右移一位相当于整除 2（12→6）。"),
   ],
   [  # 四、4 (5分)
     (3, "输出：(3,4) (13,4)"),
     (2, "s[1]=s[0] 是结构体整体赋值，把 s[0] 的成员值复制给 s[1]；两者是不同变量，改 s[1].x 不影响 s[0]。"),
   ],
 ],
 "五": [
   [  # 五、1 (10分)
     (4, "三处 bug：①`#define SQUARE(x) x*x` 缺括号，展开 2+1*2+1=5≠9（纯文本替换）；②`doubleIt` 值传递，改形参副本不影响实参 n；③`add` 声明返回 int 却无 `return t;`。三处都指出且原因准确再给满 4 分。"),
     (3, "修正关键语句：`#define SQUARE(x) ((x) * (x))`；`int doubleIt(int x){ return x*2; }` 且 `n = doubleIt(n);`；`int add(int a,int b){ int t=a+b; return t; }`（每处 1 分）。"),
     (3, "测试用例：①直接运行 main 期望 `r=9, s=7, n=10`；②`SQUARE(3)` 期望 9；③`SQUARE(1+2)` 期望 9（表达式入参不出现优先级错误）。任意 2 个给 2 分，覆盖表达式入参再给 1 分。"),
   ],
   [  # 五、2 (10分)
     (4, "两处 bug 及后果：①`for (c=0; c<=W; c++)` 越界，W=10 时合法列下标 0～9，`c=10` 访问 board[row][10]；②`if (x>=0 || x<W)` 逻辑运算符写反，条件恒真致越界写入，应为 `&&`。每处指出 1 分 + 后果 1 分。"),
     (3, "修正关键语句：`for (c = 0; c < W; c++)`；`if (x >= 0 && x < W)`。每处 1 分共 2 分，两处都写完整再加 1 分。"),
     (3, "测试用例三类：正常（第 0 行全为 1 调 isFull(0) 返回 1）；边界（仅第 9 列为 0 返回 0；put(0,0)、put(9,0) 成功）；异常（put(-1,0)、put(10,0) 不写入）。每类 1 分，需含预期结果。"),
   ],
 ],
 "六": [
   [  # 六、1 (15分)
     (8, "完整提示词六要素（①角色与任务 1 分；②输入输出规格 1 分；③规则与约束 1 分；④边界与异常处理 1 分；⑤明确要求测试用例 2 分；⑥写清验收标准 2 分）。⑤⑥是本课重点，只字未提测试与验收最多 4 分。"),
     (3, "评析缺失（每处 1 分，最多 3 分）：没说清规则、没说输入输出与交互、没提边界异常、没提测试与验收、没限定语言范围、「帮我完成」无可执行信息。"),
     (4, "改进版提示词：包含上述任意 4 项且可操作给 4 分；3 项给 3 分；2 项给 2 分；1 项给 1 分；无实质改进 0 分。"),
   ],
   [  # 六、2 (15分)
     (4, "任务拆解（每子任务 1 分）：①输入与合法性（非法重输）；②电脑随机出拳；③胜负规则（胜/负/平）；④循环控制与统计（多轮、计胜负、询问继续）。"),
     (5, "提示词链：第一条要求生成代码且写清任务/输入输出/约束（2 分）；第二条要求测试或改进（2 分）；说明每条目的/递进关系（1 分）。"),
     (3, "测试设计（每类 1 分）：合法（玩家 1、电脑 2 → 玩家胜）；非法（输入 0 或字母 → 提示重输不计轮次）；边界（双方都出 1 → 平局；连续 3 轮统计无误）。需含预期输出。"),
     (3, "验收标准（写出 4 条可检验标准给 3 分；3 条 2 分；2 条 1 分）：能编译运行无报错、三种手势判定全对含平局、非法输入不崩溃不死循环、有中文注释且结构清晰可修改。"),
   ],
 ],
}
LABEL = "答案与评分要点："


def set_line(doc_para, pt):
    doc_para.paragraph_format.line_spacing = Pt(pt)
    doc_para.paragraph_format.keep_together = True


def add_answer_para(paragraph, text, pt=18, left=283, first=-283, after_el=None):
    """在指定段落之后插入一个新段落；after_el 指定插入点元素（如表后）。"""
    new_p = OxmlElement("w:p")
    (after_el if after_el is not None else paragraph._p).addnext(new_p)
    from docx.text.paragraph import Paragraph
    para = Paragraph(new_p, paragraph._parent)
    pf = para.paragraph_format
    pf.left_indent = Pt(left / 20)
    pf.first_line_indent = Pt(first / 20)
    pf.line_spacing = Pt(pt)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.keep_together = True
    run = para.add_run(text)
    run.font.size = Pt(10.5)
    rPr = run._r.get_or_add_rPr()
    rf = rPr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rPr.append(rf)
    rf.set(qn("w:ascii"), "Times New Roman")
    rf.set(qn("w:eastAsia"), "宋体")
    return para


def main():
    doc = Document(STUDENT)
    paras = list(doc.paragraphs)

    # ② 客观题：卷头三道大题内，按章计数填括号
    section = None
    counters = {"一": 0, "二": 0, "三": 0}
    obj_filled = 0
    for p in paras:
        t = p.text
        m0 = re.match(r"^([一二三])、", t.strip())
        if m0:
            section = m0.group(1)
            continue
        if re.match(r"^[四五]、", t.strip()):
            section = None
            continue
        if section and re.match(r"^\d+[、.]", t.strip()):
            ans = OBJ[section][counters[section]]
            counters[section] += 1
            # 找到最后一个 （　）/（  ）/ (  ) 填答案
            runs = p.runs
            full = "".join(r.text for r in runs)
            matches = list(re.finditer(r"([（(])\s*[\u3000 ]*\s*([)）])", full))
            if not matches:
                raise ValueError(f"题干无空括号: {full[:50]}")
            last = matches[-1]
            newtext = full[:last.start()] + last.group(1) + ans + last.group(2) + full[last.end():]
            # 整体写回第一个 run，清空其余
            if runs:
                runs[0].text = newtext
                for r in runs[1:]:
                    r.text = ""
            else:
                p.add_run(newtext)
            obj_filled += 1
    assert obj_filled == 25, f"客观题填答 {obj_filled}"

    # ③ 主观题：定位每道主观题题干段落，在其后插入答案块；
    #    题干后原有的答题留白（紧随的空白段/大 space_after）压缩
    # 先收集各主观题题干段落（左缩进 283 且以「N、」开头的题号段）
    subject_starts = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if re.match(r"^[1-9]、", t) and p.paragraph_format.left_indent is not None:
            li = p.paragraph_format.left_indent.twips
            if li == 283 and ("（5 分）" in t or "（10 分）" in t or "（15 分）" in t):
                subject_starts.append(p)
    assert len(subject_starts) == 8, f"主观题题干 {len(subject_starts)}"

    # 按文档顺序确定每题属于四/五/六
    chapter = None
    chapter_of = []
    for p in subject_starts:
        # 向上找最近的大题标题
        el = p._p.getprevious()
        while el is not None:
            t = "".join(x.text or "" for x in el.iter(qn("w:t"))).strip()
            mm = re.match(r"^([四五六])、", t)
            if mm:
                chapter = mm.group(1)
                break
            el = el.getprevious()
        chapter_of.append(chapter)

    idx_in_chapter = {"四": 0, "五": 0, "六": 0}
    # 每题的插入锚点 = 该题最后一个元素（下一题题干之前 / 文末）。
    # 从后往前插入，避免元素位置漂移。
    body = doc.element.body
    all_paras = list(doc.paragraphs)
    start_els = {id(p._p) for p in subject_starts}
    inserted = 0
    plan = []  # (anchor_para, ch, n)
    for i, (p, ch) in enumerate(zip(subject_starts, chapter_of)):
        n = idx_in_chapter[ch]
        idx_in_chapter[ch] += 1
        # 找该题结束：下一主观题题干之前、或文档末尾（表格元素视为题目内容）
        if i + 1 < len(subject_starts):
            nxt = subject_starts[i + 1]._p
        else:
            nxt = None
        cur = p._p.getnext()
        last = p._p
        while cur is not None and cur is not nxt:
            tcur = "".join(x.text or "" for x in cur.iter(qn("w:t"))).strip()
            if re.match(r"^[一二三四五六]、", tcur):   # 章标题属于下一章，停止
                break
            if cur.tag == qn("w:p") or cur.tag == qn("w:tbl"):
                last = cur
            cur = cur.getnext()
        plan.append((p, last, ch, n))

    for anchor, last_el, ch, n in reversed(plan):
        points = RUBRIC[ch][n]
        a = add_answer_para(anchor, LABEL, pt=18, left=0, first=0, after_el=last_el)
        for r in a.runs:
            r.bold = True
        a.paragraph_format.keep_with_next = True
        inserted += 1
        for mark, text in points:
            a = add_answer_para(a, f"（{mark} 分）{text}", pt=18)
            inserted += 1

    # ① 卷头：（A 卷）→（A 卷）答案
    for p in doc.paragraphs[:6]:
        if "（A 卷）" in p.text and "答案" not in p.text:
            full = "".join(r.text for r in p.runs)
            newtext = full.replace("（A 卷）", "（A 卷）答案", 1)
            if p.runs:
                p.runs[0].text = newtext
                for r in p.runs[1:]:
                    r.text = ""
            break

    # 保存（用临时文件），再恢复模板保留部件
    tmp = Path("/tmp/_keyed_cpp_raw.docx")
    doc.save(tmp)
    preserved = bfs._restore_parts(TMPL, tmp)
    shutil.copy(tmp, OUT)
    print(json.dumps({
        "output": str(OUT),
        "objective_filled": obj_filled,
        "subjective_blocks": inserted,
        "rubric_points": sum(len(v) for ch in RUBRIC.values() for q in ch for v in q),
        "preserved_parts": len(preserved),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
