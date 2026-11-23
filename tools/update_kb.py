#!/usr/bin/env python3
"""
把品牌部《差评问题类型与解决办法》和研发《菜品量化及制作流程》并入现有知识库（knowledge/知识库.xlsx）。

不需要原始的运营手册、四色卡等资料：在现有表上追加或更新条目，已有编号和营运的审核结果都不动。
同一来源、同一标题的条目再次导入时原地更新内容（编号不变），所以资料有新版直接重跑即可。

用法（仓库根目录）：
  python3 tools/update_kb.py --kb knowledge/知识库.xlsx \
      --methods 差评问题类型与解决办法.xlsx --recipes 菜品量化及制作流程.xlsx
不写 -o 时覆盖 --kb 指定的文件（会先备份成 .bak.xlsx）。
"""
import argparse
import re
import shutil
import sys
from copy import copy
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'server'))
from kb import TYPES  # noqa: E402

METHOD_SOURCE = '品牌部·差评处理办法'
RECIPE_SOURCE = '出品量化卡'
RECIPE_TYPES = [f'B{i}' for i in range(1, 14)]        # 出品类问题都可能用到量化卡


def s(v):
    return '' if v is None else str(v).strip()


def from_methods(path):
    """品牌部填写表 → 每个问题编码一条：操作方法 + 需回传证据 + 回复顾客参考。另返回回复写作要求。"""
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True, data_only=True)['问题类型']
    rows = list(ws.iter_rows(values_only=True))
    head = [s(h) for h in rows[0]]

    def col(prefix):
        return next(i for i, h in enumerate(head) if h.startswith(prefix))

    cc, cn = col('编码'), col('问题类型')
    cm, cr, ce, cp = col('操作方法（请填写'), col('负责岗位'), col('需回传证据'), col('回复顾客参考')
    entries, guide = [], ''
    for r in rows[1:]:
        g = lambda i: s(r[i]) if i < len(r) else ''
        code = g(cc)
        if code not in TYPES:
            continue
        for extra in r[cp + 1:]:                       # 表右侧空表头列里写的回复要求（只写在一行里）
            if s(extra) and len(s(extra)) > len(guide):
                guide = s(extra)
        method = re.sub(r'\n{2,}', '\n', g(cm))
        if not method:
            continue
        parts = ['操作方法：' + method]
        if g(ce):
            parts.append('需回传证据：' + g(ce))
        if g(cp):
            parts.append('回复顾客参考：' + g(cp))
        note = ''
        if not g(cr) or len(method) < 15:
            note = '品牌部只写了简要说明，具体操作和负责岗位待补充'
        entries.append({'source': METHOD_SOURCE, 'title': f'{code} {g(cn)}', 'content': '\n'.join(parts),
                        'types': [code], 'role': g(cr) or '店长', 'dishes': '', 'note': note})
    return entries, guide


def from_recipes(path):
    """量化表：每个工作表一道菜，按“产品名称”拆成组件（酱汁、腌制、出品等），每个组件一条。"""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        dish = re.sub(r'量化及制作流程$', '', ws.title).strip()
        comp, items, steps = None, [], ''

        def flush():
            if comp and (items or steps):
                body = []
                if items:
                    body.append('原料及量化：' + '、'.join(f'{a} {b}'.strip() for a, b in items))
                if steps:
                    body.append('制作过程：\n' + steps)
                out.append({'source': RECIPE_SOURCE, 'title': f'{dish}｜{comp}', 'content': '\n'.join(body),
                            'types': list(RECIPE_TYPES), 'role': '厨师长', 'dishes': dish, 'note': ''})

        for r in ws.iter_rows(values_only=True):
            a, b, c = (s(x) for x in (list(r) + [None] * 3)[:3])
            if not (a or b or c):
                continue
            if a == '产品名称':
                flush()
                comp, items, steps = b, [], ''
            elif a == '制作过程':
                steps = b
            elif comp is None:
                continue                                # 标题行
            elif b:
                items.append((b, c))                    # 原材料（第一行 A 列是“原材料及量化”）
        flush()
    return out


def merge(kb_path, new_entries, guide, out_path):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = load_workbook(kb_path)
    ws = wb['知识条目']
    head = [s(c.value) for c in ws[1]]
    if '适用菜品' not in head:
        ws.cell(1, len(head) + 1, '适用菜品')
        ws.cell(1, len(head) + 1)._style = copy(ws.cell(1, 1)._style)
        ws.column_dimensions[ws.cell(1, len(head) + 1).column_letter].width = 16
        head.append('适用菜品')
    ix = {h: i + 1 for i, h in enumerate(head)}
    existing = {}
    max_no = 0
    for row in range(2, ws.max_row + 1):
        kid = s(ws.cell(row, ix['编号']).value)
        if not kid:
            continue
        max_no = max(max_no, int(kid[1:]))
        existing[(s(ws.cell(row, ix['来源']).value), s(ws.cell(row, ix['标题']).value))] = row
    tpl = 2
    added = updated = 0
    ids = {}
    for e in new_entries:
        key = (e['source'], e['title'])
        if key in existing:
            row = existing[key]
            updated += 1
        else:
            max_no += 1
            row = ws.max_row + 1
            ws.cell(row, ix['编号'], f'K{max_no:03d}')
            for c in range(1, len(head) + 1):
                ws.cell(row, c)._style = copy(ws.cell(tpl, c)._style)
            added += 1
        vals = {'来源': e['source'], '标题': e['title'], '内容': e['content'], '适用问题编码': ','.join(e['types']),
                '适用问题': '、'.join(TYPES[c][1] for c in e['types'] if c in TYPES), '负责岗位': e['role'],
                '适用菜品': e['dishes']}
        if e['note'] and not s(ws.cell(row, ix['备注']).value):
            vals['备注'] = e['note']
        for k, v in vals.items():
            ws.cell(row, ix[k], v)
        ws.cell(row, ix['适用菜品']).alignment = Alignment(wrap_text=True, vertical='top')
        ids[key] = s(ws.cell(row, ix['编号']).value)
    dv = DataValidation(type='list', formula1='"对,改,删"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{ws.cell(1, ix['审核']).column_letter}2:{ws.cell(1, ix['审核']).column_letter}{ws.max_row}")
    ws.auto_filter.ref = ws.dimensions

    # 问题对照：品牌部的处理办法放在每个问题首选标准的第一位
    wq = wb['问题对照'] if '问题对照' in wb.sheetnames else None
    for row in range(2, wq.max_row + 1 if wq is not None else 2):
        code = s(wq.cell(row, 1).value)
        kid = next((v for (src, title), v in ids.items() if src == METHOD_SOURCE and title.split(' ')[0] == code), '')
        if not kid:
            continue
        cur = re.findall(r'K\d{3}', s(wq.cell(row, 4).value))
        if kid not in cur:
            wq.cell(row, 4, ','.join([kid] + cur))
            title = next(t for (src, t), v in ids.items() if v == kid)
            wq.cell(row, 5, '\n'.join(x for x in (f'{kid} {METHOD_SOURCE}·{title}', s(wq.cell(row, 5).value)) if x))
        if '暂无企业标准' in s(wq.cell(row, 6).value):
            wq.cell(row, 6, '只有品牌部处理办法，暂无检查标准')

    # 回复顾客的写作要求：原样存档（程序暂未读取）
    if guide:
        if '回复顾客要求' in wb.sheetnames:
            del wb['回复顾客要求']
        wg = wb.create_sheet('回复顾客要求')
        wg.append(['品牌部：回复顾客的写作要求（来自《差评问题类型与解决办法》）'])
        wg.append([guide])
        wg.cell(1, 1).font = Font(name='Arial', bold=True, size=13)
        wg.cell(2, 1).alignment = Alignment(wrap_text=True, vertical='top')
        wg.cell(2, 1).font = Font(name='Arial')
        wg.column_dimensions['A'].width = 110

    # 菜品表：标出有量化卡的菜
    if '菜品' in wb.sheetnames:
        wd = wb['菜品']
        dh = [s(c.value) for c in wd[1]]
        if '量化卡' not in dh:
            wd.cell(1, len(dh) + 1, '量化卡')
            wd.cell(1, len(dh) + 1)._style = copy(wd.cell(1, 1)._style)
            dh.append('量化卡')
        cq, cn = dh.index('量化卡') + 1, dh.index('菜名') + 1
        have = {e['dishes'] for e in new_entries if e['dishes']}
        for row in range(2, wd.max_row + 1):
            if s(wd.cell(row, cn).value) in have:
                wd.cell(row, cq, '有')
        missing = have - {s(wd.cell(r, cn).value) for r in range(2, wd.max_row + 1)}
        for m in sorted(missing):
            print('  ⚠ 量化卡里的菜在“菜品”表里没有：', m)

    wi = wb['填写说明'] if '填写说明' in wb.sheetnames else None
    marker = '“适用菜品”列'
    if wi is not None and not any(marker in s(c.value) for c in wi['A']):
        for t in ['“来源”为“品牌部·差评处理办法”的条目：品牌部填写的每类差评处理办法，派发时排在首选标准第一位。',
                  '“来源”为“出品量化卡”的条目带“适用菜品”列：只有顾客提到这道菜、且是出品类问题时才会引用。',
                  '“回复顾客要求”表：品牌部写的回复话术要求，原样存档。']:
            wi.append([t])
            wi.cell(wi.max_row, 1).font = Font(name='Arial')
    wb.save(out_path)
    return added, updated


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--kb', required=True)
    ap.add_argument('--methods')
    ap.add_argument('--recipes')
    ap.add_argument('-o', '--out')
    a = ap.parse_args()
    entries, guide = [], ''
    if a.methods:
        m, guide = from_methods(a.methods)
        print(f'品牌部处理办法：{len(m)} 条')
        entries += m
    if a.recipes:
        r = from_recipes(a.recipes)
        print(f'出品量化卡：{len(r)} 条，{len({e["dishes"] for e in r})} 道菜')
        entries += r
    out = a.out or a.kb
    if out == a.kb:
        shutil.copy(a.kb, re.sub(r'\.xlsx$', '', a.kb) + '.bak.xlsx')
    added, updated = merge(a.kb, entries, guide, out)
    print(f'新增 {added} 条，更新 {updated} 条 → {out}')


if __name__ == '__main__':
    main()
