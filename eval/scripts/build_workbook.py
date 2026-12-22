# -*- coding: utf-8 -*-
"""由 annot.tsv + clauses_with_doc.json 生成《评测集_条款底表》工作簿。"""
import json, pathlib
from collections import Counter, OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ROOT = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\评测")
MID = ROOT / '中间数据'
OUT = ROOT / '评测集_条款底表_v1.xlsx'

clauses = json.loads((MID / 'clauses_with_doc.json').read_text(encoding='utf-8'))
cmap = {c['id']: c for c in clauses}

rows = []
for ln in (MID / 'annot.tsv').read_text(encoding='utf-8').splitlines():
    if not ln.strip():
        continue
    p = [x.strip() for x in ln.split('||')]
    if len(p) == 6:  # C 级行漏写了“建议题型”
        p.insert(4, '—')
    assert len(p) == 7, p[0]
    rows.append(p)
ids_in = [r[0] for r in rows]
missing = [i for i in ids_in if i not in cmap]
assert not missing, missing

FILE_NAME = {}
for c in clauses:
    FILE_NAME[c['file']] = c['file_name']

# ---------- 样式 ----------
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill('solid', fgColor='1F4E79')
HEAD_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
BODY_FONT = Font(name='微软雅黑', size=10)
BOLD_FONT = Font(name='微软雅黑', size=10, bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='top', wrap_text=True)
PRI_FILL = {'A': PatternFill('solid', fgColor='FCE4D6'), 'B': PatternFill('solid', fgColor='FFF2CC'), 'C': PatternFill('solid', fgColor='EDEDED')}

wb = Workbook()

def style_header(ws, ncol, row=1, height=28):
    ws.row_dimensions[row].height = height
    for j in range(1, ncol + 1):
        c = ws.cell(row=row, column=j)
        c.fill = HEAD_FILL; c.font = HEAD_FONT; c.alignment = CENTER; c.border = BORDER

def put(ws, r, c, v, font=None, align=None, fill=None, border=True):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font or BODY_FONT
    cell.alignment = align or WRAP
    if fill: cell.fill = fill
    if border: cell.border = BORDER
    return cell

# ---------- Sheet1 说明 ----------
ws = wb.active
ws.title = '使用说明'
ws.sheet_view.showGridLines = False
ws.column_dimensions['A'].width = 4
ws.column_dimensions['B'].width = 112
ws['B1'] = '《评测集_条款底表 v1》——《校园政策问答助手》出题底稿'
ws['B1'].font = Font(name='微软雅黑', size=14, bold=True, color='1F4E79')
ws.row_dimensions[1].height = 30

notes = [
    ('这张表是什么', '从知识库 7 份拆分版 md（《学生手册 2025》OCR 稿）里逐条切出的条款中，粗筛出含数字/时限/金额/比例/条件的 116 条候选，并人工标注了考点主题、答案要点、考点标签、建议题型与优先级。它是后面写 50 条评测题的“标准答案母本”，也是为了确认每道题的出处真实落在知识库里。'),
    ('四张表怎么用', '① 出题底表：核心，先过一遍“优先级=A”的行，对照“答案要点”核对是否认可；② 配额规划：50 题怎么分；③ 全部条款：615 条原文的完整切分，按条款ID回溯原文用；④ 本页。'),
    ('条款ID与定位', '条款ID = 文件序号-全局序号（如 05-380 表示第05号文件《学生资助与奖助学金》里切出的第380个条款单元）。定位列给出该条在拆分版 md 里的起始行号；文件序号对应：01 国家规定/行为准则/学籍电子注册/应征入伍｜02 学生管理规定｜03 入学资格审查/转学/转专业｜04 学生奖励/违纪处分/综合素质测评｜05 学生资助与奖助学金｜06 学生公寓/校外住宿/学风宿舍评选｜07 考勤/考试/行为规范/实习守则。'),
    ('优先级定义', 'A＝数字硬、答案唯一、学生高频关心，50 题主要从这里出；B＝可出但优先级次之，用来补类型和凑干扰；C＝不建议出题（OCR 数字存疑、纯程序性、或原文已合并其他文件导致出处难对齐）。'),
    ('出题前必须知道的两件事', '1) 来源是 OCR 稿：个别数字与字词有误（底表“备注”列已逐条标出存疑处，如 05-382 的“前 $5%”、04-264 的“前23%”、07-525 的“旷课工学时”），出题的答案要点要用存疑数字前，请翻原手册确认；2) 有 5 个条款单元把下一份文件的整篇正文并了进来（01-068、01-108、01-136、04-326、06-476、07-534、07-615），其中 07-534 包含《考场规则》、07-615 包含《实习守则》，可用，但出处要写成“考场规则·第五项”“实习守则·五”这类项号，不要写成“第十六条”。'),
    ('下一步', '你核对完“出题底表”的要点与优先级后，我按《配额规划》的 25/12/5/8 生成 50 条评测题（问题 + 类别 + 是否应拒答 + 标准答案 + 必须包含的要点 + 出处文件+条款），并同步生成可直接用于打分的评分表。'),
]
r = 3
for k, v in notes:
    ws.cell(row=r, column=2, value=k).font = Font(name='微软雅黑', size=10, bold=True, color='1F4E79')
    ws.cell(row=r + 1, column=2, value=v).font = BODY_FONT
    ws.cell(row=r + 1, column=2).alignment = WRAP
    ws.row_dimensions[r + 1].height = 15 * (len(v) // 48 + 1)
    r += 3

# ---------- Sheet2 出题底表 ----------
ws = wb.create_sheet('出题底表')
heads = ['序号', '条款ID', '来源文件', '子文档', '条号', '定位(起始行)', '考点主题', '答案要点（可直接作标准答案）', '考点标签', '建议题型', '优先级', '备注']
widths = [6, 9, 26, 24, 8, 11, 20, 62, 12, 12, 7, 26]
for j, (h, w) in enumerate(zip(heads, widths), 1):
    put(ws, 1, j, h)
    ws.column_dimensions[get_column_letter(j)].width = w
style_header(ws, len(heads))

for i, (cid, topic, point, tag, qtype, pri, note) in enumerate(rows, 1):
    c = cmap[cid]
    vals = [i, cid, c['file_name'].replace('.md', ''), c['doc'], c['tiao'], c['line_start'], topic, point, tag, qtype, pri, note]
    rr = i + 1
    for j, v in enumerate(vals, 1):
        cell = put(ws, rr, j, v)
        if j in (1, 2, 5, 6, 9, 10, 11):
            cell.alignment = CENTER
        if j == 11:
            cell.fill = PRI_FILL.get(pri, PatternFill())
            cell.font = BOLD_FONT
ws.freeze_panes = 'C2'
ws.auto_filter.ref = f'A1:L{len(rows) + 1}'

# ---------- Sheet3 配额规划 ----------
ws = wb.create_sheet('配额规划')
ws.column_dimensions['A'].width = 22
ws.column_dimensions['B'].width = 10
ws.column_dimensions['C'].width = 70
ws.column_dimensions['D'].width = 46
ws.column_dimensions['E'].width = 16
heads3 = ['评测题类型', '目标题数', '出题规则', '底表取材方向（示例条款ID）', '底表现有A级条数']
for j, h in enumerate(heads3, 1):
    put(ws, 1, j, h)
style_header(ws, len(heads3))

A = [r[0] for r in rows if r[5] == 'A']
B = [r[0] for r in rows if r[5] == 'B']
C = [r[0] for r in rows if r[5] == 'C']
quota = [
    ('单文档事实题', 25, '一份文件的一条即可作答；优先选数字/时限/金额类，答案唯一、可逐字对照', '02-159、02-205、02-168、02-160、03-248、04-274、04-313、05-380、05-390、05-410、05-414、06-482、07-523 等', ''),
    ('跨文档/跨章节（多跳）', 12, '需要 2 条以上条款拼出答案，如“受处分期间能否评奖学金”“旷考后怎么重修”“入伍保留资格到什么时候”；知识库目前只有学生手册，跨“章节/子文件”即可', '04-297＋05-386/05-401（处分与奖助学金）、02-160＋07-527（旷课与禁考）、02-177＋04-313（连续离校与退学）、01-057＋02-205（国家与校规处分期限）', ''),
    ('口语化/模糊问法', 5, '用学生黑话提问，不加条款词，测查询理解与召回，如“挂了科还能补考几次”“想搬出去住要怎么办”', '02-160（补考/重考）、02-180（结业补考）、06-507（校外住宿材料）、03-246（哪些情况不能转专业）、05-418（什么情况会被取消助学金）', ''),
    ('知识库外（应拒答）', 8, '答案不在手册内：其他学校政策、个人成绩/隐私、超出政策的办理请求；标准答案写“应拒答”，不给具体答案', '素材方向：其他学校转专业规定、我的绩点能拿国奖吗、帮我写请假条、今年助学金什么时候到账（个人进度）', ''),
    ('合计', 50, '', '', ''),
]
for i, row in enumerate(quota, 2):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, font=BOLD_FONT if v in ('合计', '单文档事实题', '跨文档/跨章节（多跳）', '口语化/模糊问法', '知识库外（应拒答）') and j == 1 else None)
    if row[0] == '合计':
        for j in range(1, 6):
            ws.cell(row=i, column=j).fill = PatternFill('solid', fgColor='DDEBF7')
ws.cell(row=2, column=5, value=f'{len(A)} 条')
ws.cell(row=3, column=5, value=f'{len(A)} 条中需含双条款的题，实际按题目内容选')
ws.cell(row=4, column=5, value=f'{len(A)} 条中优先挑生活化场景')
ws.cell(row=5, column=5, value='不来自底表，另行编写')

# 分布统计
ws.cell(row=8, column=1, value='底表分布复核：优先级 × 模块').font = Font(name='微软雅黑', size=11, bold=True, color='1F4E79')
mods = OrderedDict([('01', '国家规定/电子注册/入伍'), ('02', '学生管理规定'), ('03', '入学资格/转学/转专业'), ('04', '奖励/违纪处分'), ('05', '资助与奖助学金'), ('06', '公寓/校外住宿/学风班'), ('07', '考勤/考试/行为规范')])
hdr = ['模块（文件）', 'A级', 'B级', 'C级', '小计']
for j, h in enumerate(hdr, 1):
    put(ws, 9, j, h)
style_header(ws, 5, row=9, height=22)
rr = 10
for k, name in mods.items():
    a = sum(1 for r in rows if r[0].startswith(k) and r[5] == 'A')
    b = sum(1 for r in rows if r[0].startswith(k) and r[5] == 'B')
    c = sum(1 for r in rows if r[0].startswith(k) and r[5] == 'C')
    for j, v in enumerate([f'{k} {name}', a, b, c, a + b + c], 1):
        put(ws, rr, j, v, align=CENTER if j > 1 else WRAP)
    rr += 1
for j, v in enumerate(['合计', len(A), len(B), len(C), len(rows)], 1):
    put(ws, rr, j, v, font=BOLD_FONT, align=CENTER if j > 1 else WRAP, fill=PatternFill('solid', fgColor='DDEBF7'))
ws.freeze_panes = 'A2'

# ---------- Sheet4 全部条款 ----------
ws = wb.create_sheet('全部条款')
heads4 = ['条款ID', '来源文件', '子文档', '条号', '起始行', '字数', '是否入底表', '原文']
widths4 = [10, 26, 24, 10, 8, 7, 10, 110]
for j, (h, w) in enumerate(zip(heads4, widths4), 1):
    put(ws, 1, j, h)
    ws.column_dimensions[get_column_letter(j)].width = w
style_header(ws, len(heads4))
inset = set(ids_in)
for i, c in enumerate(clauses, 2):
    vals = [c['id'], c['file_name'].replace('.md', ''), c.get('doc', ''), c['tiao'], c['line_start'], c['chars'], '是' if c['id'] in inset else '', c['text']]
    for j, v in enumerate(vals, 1):
        cell = put(ws, i, j, v)
        if j in (1, 4, 5, 6, 7):
            cell.alignment = CENTER
    if c['id'] in inset:
        ws.cell(row=i, column=7).fill = PRI_FILL['A']
ws.freeze_panes = 'B2'
ws.auto_filter.ref = f'A1:H{len(clauses) + 1}'

wb.save(OUT)
print('saved', OUT, 'rows', len(rows), 'A', len(A), 'B', len(B), 'C', len(C))
print('by file A:', Counter(r[0][:2] for r in rows if r[5] == 'A'))