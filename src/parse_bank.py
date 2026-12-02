# -*- coding: utf-8 -*-
"""解析 C题库 -> questions.json"""
import docx, openpyxl, json, os, re, sys

BASE = r"C:\Users\Kevin\Desktop\C题库"
OUT = r"C:\Users\Kevin\Doubao\chats\2026-12-02\new-chat\questions.json"

# ---------- 1. 选择题 ----------
wb = openpyxl.load_workbook(os.path.join(BASE, "C语言程序设计-单项选择2022-11-17 082748.xlsx"), data_only=True)
ws = wb.active
choice = []
for row in ws.iter_rows(min_row=2, values_only=True):
    qid, stem, a, b, c, d, ans, diff, blocked, chapter = row[:10]
    if qid is None and stem is None:
        continue
    if blocked is not None and str(blocked).strip() == "是":
        continue
    if not stem:
        continue
    choice.append({
        "id": str(qid or "").strip(),
        "stem": str(stem).strip(),
        "options": [str(x).strip() if x is not None else "" for x in (a, b, c, d)],
        "answer": str(ans or "").strip().upper(),
        "difficulty": str(diff or "").strip(),
        "chapter": str(chapter or "").strip(),
    })

# ---------- 通用 docx 解析 ----------
def read_paras(fn):
    d = docx.Document(os.path.join(BASE, fn))
    return [p.text.rstrip() for p in d.paragraphs]

def split_questions(paras):
    """按 '题号：' 切分，返回 [(id, [lines...]), ...]"""
    questions = []
    cur_id = None
    cur_lines = []
    for line in paras:
        if line.strip().startswith("题号："):
            if cur_id is not None:
                questions.append((cur_id, cur_lines))
            cur_id = line.strip().split("题号：", 1)[1].strip()
            cur_lines = []
        else:
            cur_lines.append(line)
    if cur_id is not None:
        questions.append((cur_id, cur_lines))
    return questions

BLANK_POS = re.compile(r'_+[①②③④⑤⑥⑦⑧⑨⑩]_+')

# ---------- 2. 填空 ----------
def parse_fill():
    paras = read_paras("程序填空-带答案.docx")
    qs = split_questions(paras)
    out = []
    for qid, lines in qs:
        # 找答案分割
        ans_idx = None
        for i, l in enumerate(lines):
            if l.strip() == "答案：":
                ans_idx = i
                break
        body = lines[:ans_idx] if ans_idx is not None else lines
        ans_lines = lines[ans_idx+1:] if ans_idx is not None else []
        # 答案：位置 N: + 值
        answers = {}
        cur_pos = None
        for l in ans_lines:
            m = re.match(r'^位置\s*(\d+)\s*[:：]\s*(.*)$', l.strip())
            if m:
                cur_pos = int(m.group(1))
                tail = m.group(2).strip()
                answers[cur_pos] = tail if tail else ""
            elif cur_pos is not None and l.strip():
                if answers.get(cur_pos):
                    answers[cur_pos] += "\n" + l.strip()
                else:
                    answers[cur_pos] = l.strip()
        # 代码 = body 里从第一个 /* 开始到末尾
        body_text = "\n".join(body).strip()
        # 空白编号
        blanks = [m.group(0) for m in BLANK_POS.finditer(body_text)]
        out.append({
            "id": qid,
            "type": "fill",
            "body": body_text,
            "blanks": blanks,
            "answers": {str(k): v for k, v in sorted(answers.items())},
        })
    return out

# ---------- 3. 改错 ----------
def parse_error():
    paras = read_paras("程序改错-带答案.docx")
    qs = split_questions(paras)
    out = []
    for qid, lines in qs:
        ans_idx = None
        for i, l in enumerate(lines):
            if l.strip() == "答案：":
                ans_idx = i
                break
        body = lines[:ans_idx] if ans_idx is not None else lines
        ans_lines = lines[ans_idx+1:] if ans_idx is not None else []
        answers = {}
        cur_pos = None
        for l in ans_lines:
            m = re.match(r'^位置\s*(\d+)\s*[:：]\s*(.*)$', l.strip())
            if m:
                cur_pos = int(m.group(1))
                tail = m.group(2).strip()
                answers[cur_pos] = tail if tail else ""
            elif cur_pos is not None and l.strip():
                if answers.get(cur_pos):
                    answers[cur_pos] += "\n" + l.strip()
                else:
                    answers[cur_pos] = l.strip()
        body_text = "\n".join(body).strip()
        out.append({
            "id": qid,
            "type": "error",
            "body": body_text,
            "answers": {str(k): v for k, v in sorted(answers.items())},
        })
    return out

# ---------- 4. 设计 ----------
def parse_design():
    paras = read_paras("程序设计-带答案.docx")
    qs = split_questions(paras)
    out = []
    for qid, lines in qs:
        ans_idx = None
        for i, l in enumerate(lines):
            if l.strip() == "示例代码：" or l.strip().startswith("示例代码"):
                ans_idx = i
                break
        body = lines[:ans_idx] if ans_idx is not None else lines
        ref = lines[ans_idx+1:] if ans_idx is not None else []
        body_text = "\n".join(body).strip()
        ref_text = "\n".join(ref).strip()
        out.append({
            "id": qid,
            "type": "design",
            "body": body_text,
            "reference": ref_text,
        })
    return out

fill = parse_fill()
error = parse_error()
design = parse_design()

data = {
    "choice": choice,
    "fill": fill,
    "error": error,
    "design": design,
}

with open(OUT, "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, indent=1)

print("choice:", len(choice))
print("fill:", len(fill), "blanks total:", sum(len(q["blanks"]) for q in fill))
print("error:", len(error), "ans positions:", sum(len(q["answers"]) for q in error))
print("design:", len(design))
print("written:", OUT)
