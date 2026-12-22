# -*- coding: utf-8 -*-
"""生成 v2 知识库 md：每个条款块开头带《文件名》第X条 标题，块与块之间用 ### 分隔。"""
import json, pathlib, sys

BASE = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\评测")
SRC = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\知识库原始文档\拆分版")
OUT = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\知识库原始文档\v2_带条号前缀")
OUT.mkdir(exist_ok=True)

sys.path.insert(0, str(BASE / "scripts"))
from dump_candidates import SEG_NAME  # noqa  # 会顺带执行原脚本的导出，不影响

d = json.loads((BASE / "中间数据" / "clauses_raw.json").read_text(encoding="utf-8"))
clauses = d["clauses"]

by_file = {}
for c in clauses:
    by_file.setdefault(c["file"], []).append(c)

maxlen = 0
for f, cs in sorted(by_file.items()):
    fn = cs[0]["file_name"]
    blocks = []
    for c in cs:
        doc = SEG_NAME.get((c["file"], c["seg"]), "?")
        body = c["text"].strip()
        # 去掉正文开头重复的“第X条”
        if body.startswith(c["tiao"]):
            body = body[len(c["tiao"]):].lstrip(" ”“、.：:　")
        block = f"《{doc}》{c['tiao']}\n{body}"
        maxlen = max(maxlen, len(block))
        blocks.append(block)
    sep = "\n###\n"
    (OUT / fn).write_text(sep.join(blocks) + "\n", encoding="utf-8")
    print(fn, len(blocks), "blocks")

print("max block chars:", maxlen)
print("unknown seg:", sorted({(c["file"], c["seg"]) for c in clauses if (c["file"], c["seg"]) not in SEG_NAME}))
print("contains ###:", sum("###" in c["text"] for c in clauses))