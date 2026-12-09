#!/usr/bin/env python3
"""
派发质检表：把某一周派发出去的每一单（AI 判的问题、类型、严重程度、整改方法、依据、需回传、回复话术）
导出成 Excel，给人逐条审核。系统先自动标出值得重点看的单（可能漏判食品安全、回复太长、整改没标准等），
审核人在黄色列打分写意见，填好交回后用来调提示词和知识库。

  ./report.sh 派发质检                       # 上一周（周一到周日）
  ./report.sh 派发质检 --week 2026-11-23     # 指定那一周的周一
"""
import json
import re
from collections import Counter

import kb as kbmod
import phase1 as p1

SAFETY_RX = re.compile(r'异物|头发|虫|蟑螂|苍蝇|钢丝|玻璃|塑料|拉肚|腹泻|呕吐|吐了|不舒服|食物中毒|变质|馊|发臭|没熟|不熟|带血|血水|'
                       r'窒息|噎|呛到|卡喉|烫伤|烫到|过敏|划伤|割伤')
SAFETY_RX = re.compile(SAFETY_RX.pattern.replace('玻璃', '玻璃[渣碴片]'))


def flags(c, content, kb):
    out = []
    cats = json.loads(c['categories'] or '[]') or [c['category']]
    if SAFETY_RX.search(content or '') and '食品安全' not in cats:
        out.append('可能漏判食品安全：原文有“' + SAFETY_RX.search(content).group(0) + '”')
    if c['category'] == '食品安全' and c['severity'] != '高':
        out.append('食品安全但严重程度不是“高”')
    reply = c['reply_text'] or ''
    if reply and len(reply) > 135:
        out.append(f'回复 {len(reply)} 字，超长')
    if reply and len(reply) < 60:
        out.append(f'回复只有 {len(reply)} 字')
    if re.search(r'【[^】]*】|感谢您的宝贵意见|加强管理|加强培训|提升服务质量|持续改进', reply):
        out.append('回复有套话或没替换的【】')
    acts = json.loads(c['actions'] or '[]')
    if any('暂无企业标准' in a for a in acts):
        out.append('有整改没有企业标准')
    if acts and not (c['kb_refs'] or '').strip():
        out.append('整改没有引用任何标准')
    if kb and c['category'] in ('出品', '食品安全'):
        cards = kb.dish_cards(kb.complained_first(content or '', kb.match_dishes(content or '')))
        refs = set((c['kb_refs'] or '').split(','))
        if cards and not refs & {e['id'] for e in cards}:
            out.append('点名的菜有量化卡，整改没用：' + '、'.join(e['id'] for e in cards))
    return out


def export(con, days, path, label):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    kb = p1.get_kb()
    ds = [d.isoformat() for d in days]
    ph = ','.join('?' * len(ds))
    rows = con.execute(f"""SELECT c.*, r.content AS full_content, r.review_date, r.city, r.store_id
                           FROM cases c JOIN reviews r ON r.review_id = c.review_id
                           WHERE c.sent_at IS NOT NULL AND r.review_date IN ({ph}) ORDER BY c.case_id""", ds).fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = '逐条审核'
    head = ['单号', '日期', '门店', '平台', '星级', '顾客原话（全文）', 'AI：问题', 'AI：类型', 'AI：严重程度', '上报',
            'AI：整改方法', '依据的标准', '需回传', 'AI：回复话术', '回复字数', '复发', '系统提醒（建议重点看）',
            '类型对吗', '严重程度对吗', '整改能执行吗', '回复能直接用吗', '意见（哪里不对、应该怎么写）']
    ws.append(head)
    stat = Counter()
    for c in rows:
        content = c['full_content'] or c['content'] or ''
        fl = flags(c, content, kb)
        for f in fl:
            stat[f.split('：')[0].split(' ')[0] if '字' not in f else ('回复超长' if '超长' in f else '回复太短')] += 1
        refs = [k for k in (c['kb_refs'] or '').split(',') if k]
        ws.append([c['case_id'], c['review_date'], p1.store_label({'门店': c['store'], '城市': c['city']}), c['platform'],
                   c['star'], content, c['summary'],
                   '、'.join(dict.fromkeys([c['category']] + json.loads(c['categories'] or '[]'))), c['severity'], '是' if c['escalate'] else '',
                   '\n'.join(f'{i}. {a}' for i, a in enumerate(json.loads(c['actions'] or '[]'), 1)),
                   '\n'.join(f'{k} {kb.label(k)}' if kb else k for k in refs), c['evidence'] or '', c['reply_text'] or '',
                   len(c['reply_text'] or ''), f"第 {c['recur_n']} 次" if (c['recur_n'] or 0) >= 2 else '',
                   '\n'.join(fl), '', '', '', '', ''])
    widths = [7, 11, 20, 6, 6, 50, 26, 9, 8, 6, 44, 30, 30, 44, 8, 8, 30, 9, 9, 10, 10, 36]
    fill_in, warn = PatternFill('solid', fgColor='FFF2CC'), PatternFill('solid', fgColor='F8CBAD')
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name='Arial', size=10, bold=cell.row == 1)
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if cell.row == 1:
                cell.fill = PatternFill('solid', fgColor='D9E1F2')
            elif cell.column >= 18:
                cell.fill = fill_in
            elif cell.column == 17 and cell.value:
                cell.fill = warn
    ws.freeze_panes = 'C2'
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
        dv = DataValidation(type='list', formula1='"对,不对,一般"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f'R2:U{ws.max_row}')

    # 概况
    wsum = wb.create_sheet('概况')
    n = len(rows)
    cat = Counter(c['category'] for c in rows)
    sev = Counter(c['severity'] for c in rows)
    cited = sum(1 for c in rows if (c['kb_refs'] or '').strip())
    lens = [len(c['reply_text'] or '') for c in rows if c['reply_text']]
    lines = [[f'派发质检 {label}'], [],
             ['派发单数', n], ['引用了企业标准的单', f'{cited}（{cited / n:.0%}）' if n else 0],
             ['回复话术平均字数', round(sum(lens) / len(lens)) if lens else ''], [],
             ['按类型'] + [f'{k} {v}' for k, v in cat.most_common()],
             ['按严重程度'] + [f'{k} {v}' for k, v in sev.most_common()], [],
             ['系统提醒', '单数']] + [[k, v] for k, v in stat.most_common()] + [
             [], ['怎么审'],
             ['1. 先筛“系统提醒（建议重点看）”不为空的单，这些最可能有问题'],
             ['2. 黄色四列选“对 / 不对 / 一般”，不对的在“意见”里写应该怎么判、怎么写'],
             ['3. 不用每单都写意见，挑典型的写；填好把文件交回，用来调提示词和知识库'],
             ['4. 引用的某条标准本身不对，也可以在钉钉里发“#单号 标准有误 K编号 原因”']]
    for ln in lines:
        wsum.append(ln)
    wsum.column_dimensions['A'].width = 40
    for col in 'BCDEFG':
        wsum.column_dimensions[col].width = 16
    wsum.cell(1, 1).font = Font(name='Arial', bold=True, size=13)
    wb.move_sheet('概况', offset=-1)
    wb.save(path)
    return n, stat
