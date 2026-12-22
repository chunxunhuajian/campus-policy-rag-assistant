# -*- coding: utf-8 -*-
"""粗筛可出题条款：含数字/时限/金额/比例/条件/禁止/罚则等可验证要点。"""
import json, re, pathlib, sys

BASE = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\评测\中间数据")
data = json.loads((BASE / 'clauses_raw.json').read_text(encoding='utf-8'))
clauses = data['clauses']

NUM = re.compile(r'(\d+|[一二三四五六七八九十百零]+)\s*(个工作日|工作日|个月|学期|学年|年|月|日|天|周|小时|分钟|学分|元|万元|%|％|次|门|人|名|分|周内|日以内)')
KEY = re.compile(r'不得|不能|不予|禁止|取消|开除|退学|警告|严重警告|记过|留校察看|处分|比例|不低于|不超过|以上|以下|条件|资格|公示期|期限|申请|标准|等级|档次|限额')
NEG = re.compile(r'负责解释|自发布之日起施行|自.*施行|解释权|未尽事宜')

cand = []
for c in clauses:
    t = c['text']
    has_num = bool(NUM.search(t))
    has_key = bool(KEY.search(t))
    if has_num and not (NEG.search(t[:60]) and len(t) < 60):
        cand.append(c)

print('total', len(clauses), 'candidates', len(cand))
from collections import Counter
print(Counter(c['file'] for c in cand))
# 打印每个候选的 id/条/前 n 字，便于人工过目
n = int(sys.argv[1]) if len(sys.argv) > 1 else 90
for c in cand:
    txt = c['text'].replace(c['tiao'], '', 1).strip()
    print(f"{c['id']}|{c['tiao']}|{c['chars']}|{txt[:n]}")