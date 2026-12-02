# -*- coding: utf-8 -*-
"""把 questions.json 注入 app_template.html，生成桌面单文件应用"""
import json, os

BASE = r"C:\Users\Kevin\Doubao\chats\2026-12-02\new-chat"
Q = os.path.join(BASE, "questions.json")
TPL = os.path.join(BASE, "app_template.html")
OUT = r"C:\Users\Kevin\Desktop\C语言刷题平台.html"

data = json.load(open(Q, encoding="utf-8"))
js = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

html = open(TPL, encoding="utf-8").read()
assert "__BANK_JSON__" in html, "占位符缺失"
out = html.replace("__BANK_JSON__", js)

open(OUT, "w", encoding="utf-8").write(out)
print("questions total:", sum(len(data[k]) for k in data))
print("output size KB:", round(len(out.encode('utf-8'))/1024, 1))
print("written:", OUT)
