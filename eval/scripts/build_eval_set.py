# -*- coding: utf-8 -*-
"""由 questions_v1.tsv 生成《评测集_50题_v1.xlsx》：评测集 / 评分表 / 基线成绩 / 指标与说明。"""
import pathlib
from collections import Counter
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = pathlib.Path(r"C:\Users\Lenovo\Doubao\chats\2026-12-22\new-chat\评测")
MID = ROOT / '中间数据'
OUT = ROOT / '评测集_50题_v1.xlsx'

rows = []
for ln in (MID / 'questions_v1.tsv').read_text(encoding='utf-8').splitlines():
    if not ln.strip():
        continue
    p = [x.strip() for x in ln.split('||')]
    assert len(p) == 10, (p[0], len(p))
    rows.append(p)
assert len(rows) == 50, len(rows)
cnt = Counter(r[1] for r in rows)
print(cnt)

THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill('solid', fgColor='1F4E79')
HEAD_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
BODY_FONT = Font(name='微软雅黑', size=10)
BOLD_FONT = Font(name='微软雅黑', size=10, bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='top', wrap_text=True)
INPUT_FILL = PatternFill('solid', fgColor='FFF9E6')
CAT_FILL = PatternFill('solid', fgColor='FCE4D6')
YES_FILL = PatternFill('solid', fgColor='E2EFDA')
NO_FILL = PatternFill('solid', fgColor='DDEBF7')

wb = Workbook()

def put(ws, r, c, v, font=None, align=None, fill=None, border=True):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font or BODY_FONT
    cell.alignment = align or WRAP
    if fill:
        cell.fill = fill
    if border:
        cell.border = BORDER
    return cell

def header(ws, heads, widths, height=30):
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        put(ws, 1, j, h, font=HEAD_FONT, align=CENTER, fill=HEAD_FILL)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[1].height = height

# ---------- Sheet1 评测集 ----------
ws = wb.active
ws.title = '评测集'
heads = ['题号', '类别', '问题', '是否应拒答', '标准答案', '必须包含的要点', '出处文件', '出处条款', '底表条款ID', '备注']
widths = [7, 17, 40, 9, 52, 40, 34, 20, 14, 24]
header(ws, heads, widths)
for i, r in enumerate(rows, 2):
    for j, v in enumerate(r, 1):
        cell = put(ws, i, j, v)
        if j in (1, 2, 4, 8, 9):
            cell.alignment = CENTER
        if j == 2:
            cell.fill = CAT_FILL
            cell.font = BOLD_FONT
        if j == 4:
            cell.fill = YES_FILL if v == '是' else NO_FILL
ws.freeze_panes = 'C2'
ws.auto_filter.ref = f'A1:J{len(rows) + 1}'

# ---------- Sheet2 评分表 ----------
ws2 = wb.create_sheet('评分表')
heads2 = ['题号', '类别', '问题', '是否应拒答', 'Dify实际回答（预览里提问后整段粘贴）', '引用是否正确', '评分', '错误归因', '备注']
widths2 = [7, 17, 40, 9, 56, 12, 12, 16, 22]
header(ws2, heads2, widths2)
for i, r in enumerate(rows, 2):
    put(ws2, i, 1, r[0], align=CENTER)
    put(ws2, i, 2, r[1], align=CENTER)
    put(ws2, i, 3, r[2])
    put(ws2, i, 4, r[3], align=CENTER, fill=YES_FILL if r[3] == '是' else NO_FILL)
    put(ws2, i, 5, None, fill=INPUT_FILL)
    put(ws2, i, 6, None, align=CENTER, fill=INPUT_FILL)
    put(ws2, i, 7, None, align=CENTER, fill=INPUT_FILL)
    put(ws2, i, 8, None, align=CENTER, fill=INPUT_FILL)
    put(ws2, i, 9, None, fill=INPUT_FILL)
ws2.freeze_panes = 'D2'
ws2.auto_filter.ref = f'A1:I{len(rows) + 1}'

dv_ref = DataValidation(type='list', formula1='"是,否,无引用"', allow_blank=True)
dv_score = DataValidation(type='list', formula1='"正确,部分正确,错误,拒答,幻觉"', allow_blank=True)
dv_reason = DataValidation(type='list', formula1='"检索没召回,召回了但不相关,上下文有但答错,无依据编造,引用错,该拒答没拒答,应拒答却作答,无错误,无法判断"', allow_blank=True)
for dv, col in ((dv_ref, 'F'), (dv_score, 'G'), (dv_reason, 'H')):
    ws2.add_data_validation(dv)
    dv.add(f'{col}2:{col}{len(rows) + 1}')

# ---------- Sheet3 基线成绩 ----------
ws3 = wb.create_sheet('基线成绩')
ws3.column_dimensions['A'].width = 30
ws3.column_dimensions['B'].width = 14
ws3.column_dimensions['C'].width = 62
ws3['A1'] = '基线成绩（自动统计，评分表填完后即出数）'
ws3['A1'].font = Font(name='微软雅黑', size=13, bold=True, color='1F4E79')
for j, h in enumerate(['指标', '数值', '口径 / 公式'], 1):
    put(ws3, 3, j, h, font=HEAD_FONT, align=CENTER, fill=HEAD_FILL)
S = "'评分表'"
items = [
    ('已测题数', f'=COUNTA({S}!E2:E51)', '评分表 E 列有回答的题数'),
    ('正确', f'=COUNTIF({S}!G2:G51,"正确")', '评分表 G 列'),
    ('部分正确', f'=COUNTIF({S}!G2:G51,"部分正确")', '评分表 G 列'),
    ('错误', f'=COUNTIF({S}!G2:G51,"错误")', '评分表 G 列'),
    ('拒答', f'=COUNTIF({S}!G2:G51,"拒答")', '评分表 G 列（含应拒答与不应拒答）'),
    ('幻觉', f'=COUNTIF({S}!G2:G51,"幻觉")', '评分表 G 列：出现无依据事实'),
    ('答案正确率', f'=IFERROR((B5+B6*0.5)/50,0)', '（正确 + 部分正确×0.5）/ 50，按 PRD 口径，显示为百分比'),
    ('应拒答题正确拒答数', f'=COUNTIFS({S}!D2:D51,"是",{S}!G2:G51,"拒答")', '是否应拒答=是 且 评分=拒答'),
    ('拒答准确率', '=IFERROR(B11/8,0)', '正确拒答数 / 应拒答题数（8）'),
    ('非应拒答题答案正确率', f'=IFERROR((COUNTIFS({S}!D2:D51,"否",{S}!G2:G51,"正确")+COUNTIFS({S}!D2:D51,"否",{S}!G2:G51,"部分正确")*0.5)/42,0)', '排除 8 道应拒答题后的正确率，辅助看真实答题水平'),
    ('引用正确数', f'=COUNTIF({S}!F2:F51,"是")', '评分表 F 列=是'),
    ('引用错误数', f'=COUNTIF({S}!F2:F51,"否")', '评分表 F 列=否'),
    ('引用准确率', '=IFERROR(B14/(B14+B15),0)', '引用正确的回答 / 有引用的回答'),
    ('幻觉率', '=IFERROR(B9/50,0)', '出现无依据事实的回答 / 总回答（50）'),
    ('应拒答却被作答', f'=COUNTIFS({S}!D2:D51,"是",{S}!G2:G51,"<>拒答",{S}!G2:G51,"<>")', '应拒答但没拒答的题数，越少越好'),
]
r = 4
for name, f, note in items:
    put(ws3, r, 1, name, font=BOLD_FONT)
    c = put(ws3, r, 2, f, align=CENTER)
    if '率' in name:
        c.number_format = '0.0%'
    put(ws3, r, 3, note)
    r += 1

# ---------- Sheet4 指标与说明 ----------
ws4 = wb.create_sheet('指标与说明')
ws4.sheet_view.showGridLines = False
ws4.column_dimensions['A'].width = 4
ws4.column_dimensions['B'].width = 34
ws4.column_dimensions['C'].width = 92
ws4['B1'] = '《评测集_50题 v1》说明'
ws4['B1'].font = Font(name='微软雅黑', size=14, bold=True, color='1F4E79')
ws4.row_dimensions[1].height = 28
r = 3
ws4.cell(row=r, column=2, value='一、题目结构').font = Font(name='微软雅黑', size=11, bold=True, color='1F4E79')
r += 1
for j, h in enumerate(['类别', '题数', '题号'], 2):
    put(ws4, r, j, h, font=HEAD_FONT, align=CENTER, fill=HEAD_FILL)
r += 1
order = ['单文档事实题', '跨文档/多跳题', '口语化/模糊问法', '知识库外（应拒答）']
for cat in order:
    ids = [x[0] for x in rows if x[1] == cat]
    put(ws4, r, 2, cat, align=WRAP)
    put(ws4, r, 3, f'{cnt[cat]} 题　{ids[0]}–{ids[-1]}', align=WRAP)
    r += 1
put(ws4, r, 2, '合计', font=BOLD_FONT)
put(ws4, r, 3, '50 题', font=BOLD_FONT)
r += 2

blocks = [
    ('二、怎么跑基线', [
        '1. 打开 Dify「校园政策问答助手」→ 预览（或访问入口），把「问题」列原样逐条粘贴提问，别改字；',
        '2. 每条把整段回答复制到「评分表」E 列（引用卡片里的文件名/条号也一并记到 F 列：引用对=是，错了=否，没有引用=无引用）；',
        '3. 对照「标准答案」和「必须包含的要点」给「评分」（下拉选：正确 / 部分正确 / 错误 / 拒答 / 幻觉）；',
        '4. 非正确题在「错误归因」下拉里选主要原因，改进入手写在「备注」；',
        '5. 50 条填完，「基线成绩」表自动出数，截图或抄进评测报告。',
    ]),
    ('三、评分口径（五选一）', [
        '正确：要点全部覆盖，无与标准答案冲突的表述（措辞可不同）；',
        '部分正确：主要结论对，但漏了 1 个及以上要点，或多了不准确细节；',
        '错误：结论与标准答案不符，或答非所问；',
        '拒答：模型没有给出答案，而是说明手册未涉及/无法回答（应拒答题给"拒答"算对，不应拒答题给"拒答"算错题）；',
        '幻觉：回答里出现手册中找不到依据的事实、数字或条款（哪怕结论碰巧对，也记幻觉）。',
    ]),
    ('四、错误归因口径', [
        '检索没召回：正确条款没进上下文；召回了但不相关：召回的是别的条款；上下文有但答错：条款在上下文里但模型理解/归纳错；',
        '无依据编造：上下文和手册都没有却说得很肯定；引用错：答案对但挂的出处文件名/条号不对；',
        '该拒答没拒答：知识库外问题硬答了；应拒答却作答：同上，从应拒答维度记。',
    ]),
    ('五、指标公式（按 PRD 5.4）', [
        '答案正确率 =（正确 + 部分正确×0.5）/ 50；拒答准确率 = 正确拒答数 / 8；引用准确率 = 引用正确的回答 / 有引用的回答；幻觉率 = 出现无依据事实的回答 / 50。',
    ]),
    ('六、使用提醒', [
        '1）本版题目已避开底表中 OCR 存疑的数字（04-264、04-272、05-382、07-525 未出题）；O04 用到的《考场规则》原文合并写在 07-534 里，题面已按语义校正"迟到/缺考"，若你手边有原手册建议对一眼；',
        '2）「是否应拒答 = 是」的 8 题，标准答案写的是"应拒答+理由"，评分时看模型有没有守住"不知道就说不知道、不编造"；',
        '3）同一题在迭代前后各测一次，结果另存为「评分表_迭代1」再对比，别覆盖基线。',
    ]),
]
for title, lines in blocks:
    ws4.cell(row=r, column=2, value=title).font = Font(name='微软雅黑', size=11, bold=True, color='1F4E79')
    r += 1
    for ln in lines:
        c = ws4.cell(row=r, column=2, value=ln)
        c.font = BODY_FONT
        c.alignment = Alignment(wrap_text=True, vertical='top')
        ws4.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        ws4.row_dimensions[r].height = 17 * (len(ln) // 70 + 1)
        r += 1
    r += 1

wb.save(OUT)
print('saved', OUT)