# -*- coding: utf-8 -*-
"""把拆分版 7 份 md 按行首“第X条”切成条款单元，输出 JSON 供人工标注。
用法: python parse_clauses.py
"""
import json, re, pathlib, sys

SRC = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\知识库原始文档\拆分版")
OUT = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\评测\中间数据\clauses_raw.json")

CN_NUM = {'零':0,'〇':0,'一':1,'二':2,'三':3,'四':4,'五':5,'六':6,'七':7,'八':8,'九':9}

def cn2int(s):
    s = s.strip()
    if s.isdigit():
        return int(s)
    if '百' in s:
        a, _, b = s.partition('百')
        h = CN_NUM.get(a, 1) if a else 1
        rest = b.lstrip('零〇')
        return h * 100 + (cn2int(rest) if rest else 0)
    if '十' in s:
        a, _, b = s.partition('十')
        t = CN_NUM.get(a, 1) if a else 1
        u = CN_NUM.get(b, 0) if b else 0
        return t * 10 + u
    v = 0
    for ch in s:
        v = v * 10 + CN_NUM.get(ch, 0)
    return v

CLAUSE_RE = re.compile(r'^\s*(?:#+\s*)?\**\s*(第[一二三四五六七八九十百零〇0-9]+条)')

files = sorted(SRC.glob('*.md'))
clauses = []
segments = []
cid = 0

for f in files:
    prefix = f.name[:2]
    lines = f.read_text(encoding='utf-8').splitlines()
    starts = []
    for i, ln in enumerate(lines):
        m = CLAUSE_RE.match(ln)
        if m:
            starts.append((i, m.group(1)))
    # 分段：条号回到 1 即新子文档
    seg_idx = -1
    prev = None
    for k, (i, tiao) in enumerate(starts):
        s = tiao[1:-1]
        try:
            n = cn2int(s)
        except Exception:
            n = -1
        if n == 1 or prev is None or (prev is not None and n != prev + 1 and n <= prev):
            seg_idx += 1
            # 段首上下文：本条之前的非空行（最多向上 3 行）
            ctx = []
            j = i - 1
            while j >= 0 and len(ctx) < 3:
                t = lines[j].strip()
                if t and not CLAUSE_RE.match(t):
                    ctx.insert(0, t)
                j -= 1
            segments.append({
                'file': prefix,
                'seg': seg_idx,
                'first_line': i + 1,
                'first_tiao': tiao,
                'ctx': ' / '.join(c[-120:] for c in ctx)[-200:],
            })
        prev = n
        end = starts[k + 1][0] - 1 if k + 1 < len(starts) else len(lines) - 1
        body_lines = [lines[i]] + [l for l in lines[i + 1:end + 1]]
        text = ' '.join(x.strip() for x in body_lines if x.strip())
        text = re.sub(r'\s+', ' ', text)
        cid += 1
        clauses.append({
            'id': f'{prefix}-{cid:03d}',
            'file': prefix,
            'file_name': f.name,
            'seg': seg_idx,
            'tiao': tiao,
            'tiao_int': n,
            'line_start': i + 1,
            'line_end': end + 1,
            'text': text,
            'chars': len(text),
        })

OUT.write_text(json.dumps({'segments': segments, 'clauses': clauses}, ensure_ascii=False, indent=1), encoding='utf-8')

print('clauses', len(clauses), 'segments', len(segments))
for f in files:
    prefix = f.name[:2]
    segs = [s for s in segments if s['file'] == prefix]
    print('\n====', f.name, 'segments:', len(segs))
    for s in segs:
        cs = [c for c in clauses if c['file'] == prefix and c['seg'] == s['seg']]
        print(f"  [seg{s['seg']}] line{s['first_line']} 条数={len(cs)} ctx: {s['ctx'][:150]}")