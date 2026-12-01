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
    """品牌部填写表 / 每周知识库待补清单 → 每个问题编码一条：操作方法 + 需回传证据 + 回复顾客参考。
    返回 (条目, 回复写作要求, 不跟进的项)。

    待补清单（有“缺口类型”列）的规则：
      处理意见选“不跟进”→ 记进“不跟进”表，以后清单不再列；选“下周再看”或没填操作方法 → 跳过
      补处理办法 → 这个编码的主办法；办法没覆盖 → 同编码的补充条目（不覆盖原办法，排在原办法后面）
      新问题 → 处理意见里写了归入的编码（如“归入 A2”）就作为那个编码的补充条目；没写编码的提示出来，不导入
    """
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True, data_only=True)['问题类型']
    rows = list(ws.iter_rows(values_only=True))
    head = [s(h) for h in rows[0]]

    def col(prefix):
        return next((i for i, h in enumerate(head) if h.startswith(prefix)), None)

    cc, cn = col('编码'), col('问题类型')
    cm, cr, ce, cp = col('操作方法（请填写'), col('负责岗位'), col('需回传证据'), col('回复顾客参考')
    ck, cd, cid = col('缺口类型'), col('处理意见'), col('清单编号')
    entries, guide, skips, fixes = [], '', [], []
    for r in rows[1:]:
        g = lambda i: s(r[i]) if i is not None and i < len(r) else ''
        code, kind, opinion = g(cc), g(ck), g(cd)
        for i in range(cp + 1, len(r)):                # 表右侧空表头列里写的回复要求（只写在一行里）
            if not (head[i] if i < len(head) else '') and s(r[i]) and len(s(r[i])) > len(guide):
                guide = s(r[i])
        if kind == '条目有误':                         # 改或删已有条目：写进原条目的“审核 / 修改后内容”
            mk = re.match(r'\s*(K\d{3})', g(cn))
            if not mk or '下周' in opinion:
                continue
            if '不跟进' in opinion:
                skips.append((mk.group(1), kind, g(cn)))
            elif '删除' in opinion:
                fixes.append((mk.group(1), '删', '', '', ''))
            elif g(cm):
                fixes.append((mk.group(1), '改', re.sub(r'\n{2,}', '\n', g(cm)), g(ce), g(cp)))
            continue
        if kind:                                       # 每周待补清单
            if '不跟进' in opinion:
                key = code if kind in ('补处理办法', '办法没覆盖') else re.sub(r'（被吐槽.*$', '', g(cn))
                skips.append((key, kind, g(cn)))
                continue
            if '下周' in opinion or kind == '补量化卡':
                continue
            if kind == '新问题':
                m = re.search(r'[A-G]\d{1,2}', opinion.upper())
                if not m or m.group(0) not in TYPES:
                    if g(cm):
                        print(f'  ⚠ 新问题“{g(cn)}”没写归入哪个编码，没有导入（需要新建问题编码的，请告诉开发加编码）')
                    continue
                code = m.group(0)
        if code not in TYPES:
            continue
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
        supplement = kind in ('办法没覆盖', '新问题')
        title = f'{code} {g(cn)}'
        if supplement:                                 # 补充条目单独成条，标题带清单编号，重复导入同一张表原地更新
            title = f'{code} {TYPES[code][1]}（补充：{g(cn)[:20]}{"，" + g(cid) if g(cid) else ""}）'
        entries.append({'source': METHOD_SOURCE, 'title': title, 'content': '\n'.join(parts),
                        'types': [code], 'role': g(cr) or '店长', 'dishes': '', 'note': note,
                        'supplement': supplement})
    from_methods.fixes = fixes
    return entries, guide, skips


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


def merge(kb_path, new_entries, guide, out_path, skips=(), fixes=()):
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
    # 补充条目排在原办法后面
    sup_keys = {(e['source'], e['title']) for e in new_entries if e.get('supplement')}
    wq = wb['问题对照'] if '问题对照' in wb.sheetnames else None
    for row in range(2, wq.max_row + 1 if wq is not None else 2):
        code = s(wq.cell(row, 1).value)
        mine = [(k, v) for k, v in ids.items() if k[0] == METHOD_SOURCE and k[1].split(' ')[0] == code]
        if not mine:
            continue
        cur = re.findall(r'K\d{3}', s(wq.cell(row, 4).value))
        names = [x for x in s(wq.cell(row, 5).value).split('\n') if x]
        for (src, title), kid in sorted(mine, key=lambda x: x[0] in sup_keys):
            if kid in cur:
                continue
            pos = 0
            if (src, title) in sup_keys:              # 放在已有的品牌部条目后面
                brand_ids = [k for k in cur if any(n.startswith(f'{k} {METHOD_SOURCE}') for n in names)]
                pos = cur.index(brand_ids[-1]) + 1 if brand_ids else 0
            cur.insert(pos, kid)
            names.insert(min(pos, len(names)), f'{kid} {METHOD_SOURCE}·{title}')
        wq.cell(row, 4, ','.join(cur))
        wq.cell(row, 5, '\n'.join(names))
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

    # 条目有误：改 → 审核“改”+修改后内容；删 → 审核“删”（原内容保留，方便回查）
    if fixes:
        rowof = {s(ws.cell(r, ix['编号']).value): r for r in range(2, ws.max_row + 1)}
        if '修改后内容' not in ix:
            raise SystemExit('知识条目表没有“修改后内容”列')
        for kid, act, method, ev, rep in fixes:
            r = rowof.get(kid)
            if not r:
                print(f'  ⚠ 条目有误：知识库里没有 {kid}，跳过')
                continue
            ws.cell(r, ix['审核'], act)
            if act == '改':
                old = s(ws.cell(r, ix['内容']).value)
                if s(ws.cell(r, ix['来源']).value).startswith('品牌部'):   # 品牌部条目保持“操作方法/需回传证据/回复顾客参考”格式
                    part = lambda name: (re.search(name + r'：(.+?)(?=\n(?:操作方法|需回传证据|回复顾客参考)：|\Z)', old, re.S) or [None, ''])[1]
                    new = '\n'.join(x for x in ('操作方法：' + method,
                                                ('需回传证据：' + (ev or part('需回传证据'))) if (ev or part('需回传证据')) else '',
                                                ('回复顾客参考：' + (rep or part('回复顾客参考'))) if (rep or part('回复顾客参考')) else '') if x)
                else:
                    new = method
                ws.cell(r, ix['修改后内容'], new)
            print(f'  条目有误 → {kid} {"已改" if act == "改" else "已删（不再使用）"}')

    # 不跟进：待补清单里选了“不跟进”的，以后不再列出
    if skips:
        if '不跟进' not in wb.sheetnames:
            wn = wb.create_sheet('不跟进')
            wn.append(['编码或菜名或关键词', '缺口类型', '说明', '登记日期'])
            for c in wn[1]:
                c.font = Font(name='Arial', bold=True)
            for col, w in zip('ABCD', (20, 12, 40, 12)):
                wn.column_dimensions[col].width = w
        wn = wb['不跟进']
        have = {s(r[0]) for r in wn.iter_rows(values_only=True)}
        import datetime as _dt
        for key, kind, desc in skips:
            if key and key not in have:
                wn.append([key, kind, desc, _dt.date.today().isoformat()])
                have.add(key)
                print(f'  不跟进：{key}（{desc}）')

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
    entries, guide, skips = [], '', []
    if a.methods:
        m, guide, skips = from_methods(a.methods)
        print(f'品牌部处理办法：{len(m)} 条')
        entries += m
    if a.recipes:
        r = from_recipes(a.recipes)
        print(f'出品量化卡：{len(r)} 条，{len({e["dishes"] for e in r})} 道菜')
        entries += r
    out = a.out or a.kb
    if out == a.kb:
        shutil.copy(a.kb, re.sub(r'\.xlsx$', '', a.kb) + '.bak.xlsx')
    added, updated = merge(a.kb, entries, guide, out, skips, getattr(from_methods, 'fixes', []))
    print(f'新增 {added} 条，更新 {updated} 条 → {out}')


if __name__ == '__main__':
    main()
