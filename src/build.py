# -*- coding: utf-8 -*-
"""把 data/questions.json 注入 src/app_template.html，生成成品 C语言刷题平台.html。

用法（路径基于脚本自身位置解析，可在仓库根目录或任意目录执行）：
    python src/build.py

输入：
    data/questions.json
    src/app_template.html（其中含 __BANK_JSON__ 占位符）

输出：
    C语言刷题平台.html（仓库根目录）
"""
import json, os

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
Q = os.path.join(ROOT, "data", "questions.json")
TPL = os.path.join(HERE, "app_template.html")
OUT = os.path.join(ROOT, "C语言刷题平台.html")

data = json.load(open(Q, encoding="utf-8"))
js = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

html = open(TPL, encoding="utf-8").read()
assert "__BANK_JSON__" in html, "占位符缺失"
out = html.replace("__BANK_JSON__", js)

open(OUT, "w", encoding="utf-8").write(out)
print("questions total:", sum(len(data[k]) for k in data))
print("output size KB:", round(len(out.encode('utf-8'))/1024, 1))
print("written:", OUT)
