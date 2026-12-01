#!/usr/bin/env python3
"""
知识库待补清单：每周一统计上周差评，找出知识库里还没有处理办法的地方，派给品牌总、运营总补充。

四类缺口（都从已有数据算，不用另外登记）：
  补处理办法   这个问题编码在知识库里还没有品牌部处理办法
  办法没覆盖   已有处理办法，但派发时 AI 仍标了“暂无企业标准”（顾客说的情况办法里没写到）
  新问题       AI 拆分时归到 H9“其他”的问题：问题清单里还没有这一类
  补量化卡     被吐槽的菜还没有出品量化卡
  条目有误     店长或品牌部在钉钉里反馈“#单号 标准有误 K编号 原因”（不设门槛，有反馈就列）

门槛：食品安全（A 类）出现 1 次就列；其他一周 ≥3 次或 ≥2 家店。量化卡每周最多 5 道，新问题最多 10 条。
不再跟进的：知识库“不跟进”表里登记（编码、菜名或新问题关键词），清单里不再出现。
同一项连续几周没补上，清单里标“第 N 次列出”。

负责人：出品、食品安全、价格团购、新问题、量化卡 → 品牌总；上菜排队、服务、卫生、设施 → 运营总。
填好的清单交回后，用 tools/update_kb.py --methods 导入（格式和品牌部填过的《差评问题类型与解决办法》一致）。
"""
import datetime as dt
import json
import re
from collections import defaultdict
from pathlib import Path

import analyze
import kb as kbmod
import phase1 as p1

OWNER_BY_BIG = {'A': '品牌总', 'B': '品牌总', 'G': '品牌总', 'H': '品牌总',
                'C': '运营总', 'D': '运营总', 'E': '运营总', 'F': '运营总'}
MIN_COUNT, MIN_STORES = 3, 2
MAX_DISHES, MAX_NEW = 5, 10
GAP_MARK = '（暂无企业标准）'
KINDS = ['补处理办法', '办法没覆盖', '条目有误', '新问题', '补量化卡']


def owner_of(code):
    return OWNER_BY_BIG.get((code or 'H')[0], '品牌总')


def load_skip(path):
    """知识库“不跟进”表：第一列写编码（如 E3）、菜名或新问题关键词。"""
    out = set()
    if not path or not Path(path).exists():
        return out
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    if '不跟进' not in wb.sheetnames:
        return out
    for r in list(wb['不跟进'].iter_rows(values_only=True))[1:]:
        if r and r[0] and str(r[0]).strip():
            out.add(str(r[0]).strip())
    return out


def _hit(n, stores, code):
    return n >= 1 if (code or ' ')[0] == 'A' else (n >= MIN_COUNT or stores >= MIN_STORES)


def collect(con, days, kb, skip=()):
    """返回缺口列表，每项：kind, key, owner, code, title, count, stores, samples[(门店, 原文)], temp_actions, practices。"""
    analyze.ensure_tables(con)
    ds = [d.isoformat() for d in days]
    ph = ','.join('?' * len(ds))
    rows = con.execute(f"""SELECT i.review_id, i.store, i.star, i.code, i.dish, i.detail, r.content
                           FROM issues i LEFT JOIN reviews r ON r.review_id = i.review_id
                           WHERE i.review_date IN ({ph})""", ds).fetchall()
    cases = {c['review_id']: c for c in con.execute(
        f"SELECT c.* FROM cases c JOIN reviews r ON r.review_id = c.review_id WHERE r.review_date IN ({ph})", ds)}
    brand = {c for e in kb.entries if e['source'].startswith('品牌部') for c in e['types']}
    has_card = {n for e in kb.entries for n in e.get('dishes', ())}

    by_code = defaultdict(list)
    for r in rows:
        by_code[r['code']].append(r)

    def samples(rs, k=3):
        seen, out = set(), []
        for r in sorted(rs, key=lambda r: r['star'] or 5):
            if r['review_id'] in seen or not r['content']:
                continue
            seen.add(r['review_id'])
            out.append((r['store'], str(r['content'])[:150]))
            if len(out) >= k:
                break
        return out

    def case_bits(rs):
        """这些评价派发时 AI 写的临时做法（标了暂无企业标准的），以及门店回传的实际做法（已验收优先）。"""
        temp, prac = [], []
        for rid in dict.fromkeys(r['review_id'] for r in rs):
            c = cases.get(rid)
            if not c:
                continue
            for a in json.loads(c['actions'] or '[]'):
                if GAP_MARK in a and a.replace(GAP_MARK, '') not in temp:
                    temp.append(a.replace(GAP_MARK, ''))
            if (c['manager_reply'] or '').strip():
                prac.append((c['status'] == '已验收', c['store'], c['manager_reply'].strip()[:120]))
        prac.sort(key=lambda x: not x[0])
        return temp[:3], [f"{s}：{t}" + ('（已验收）' if ok else '') for ok, s, t in prac[:2]]

    gaps = []
    for code, rs in by_code.items():
        if code not in kbmod.TYPES or code in skip:
            continue
        n, st = len({r['review_id'] for r in rs}), len({r['store'] for r in rs})
        if not _hit(n, st, code):
            continue
        name = kbmod.TYPES[code][1]
        if code not in brand:
            temp, prac = case_bits(rs)
            gaps.append({'kind': '补处理办法', 'key': f'办法:{code}', 'code': code, 'title': f'{code} {name}',
                         'count': n, 'stores': st, 'samples': samples(rs), 'temp_actions': temp, 'practices': prac})
            continue
        # 已有办法：看派发时有没有被标“暂无企业标准”
        gap_rs = [r for r in rs if cases.get(r['review_id']) and (cases[r['review_id']]['kb_gaps'] or 0) > 0]
        gn, gst = len({r['review_id'] for r in gap_rs}), len({r['store'] for r in gap_rs})
        if gap_rs and _hit(gn, gst, code):
            temp, prac = case_bits(gap_rs)
            if temp:
                gaps.append({'kind': '办法没覆盖', 'key': f'覆盖:{code}', 'code': code, 'title': f'{code} {name}',
                             'count': gn, 'stores': gst, 'samples': samples(gap_rs), 'temp_actions': temp,
                             'practices': prac})

    # 新问题：H9，按描述逐条列（食品安全相关排前）
    safety = re.compile(r'没熟|不熟|生的|带血|血水|发粉|中毒|过敏|异物|变质|拉肚|呕吐')
    new = [r for r in by_code.get('H9', []) if (r['star'] or 5) <= p1.STAR_MUST or safety.search(r['detail'] or '')]
    new = [r for r in new if not any(k in (r['detail'] or '') + (r['content'] or '') for k in skip)]
    new.sort(key=lambda r: (not safety.search((r['detail'] or '') + (r['content'] or '')), r['star'] or 5))
    seen = set()
    for r in new:
        det = (r['detail'] or '').strip() or str(r['content'] or '')[:30]
        if det in seen or len(seen) >= MAX_NEW:
            continue
        seen.add(det)
        temp, prac = case_bits([r])
        gaps.append({'kind': '新问题', 'key': f'新:{det}', 'code': 'H9', 'title': det, 'count': 1, 'stores': 1,
                     'samples': samples([r], 1), 'temp_actions': temp, 'practices': prac,
                     'safety': bool(safety.search(det + str(r['content'] or '')))})

    # 量化卡：出品类问题里点名的菜，按知识库菜单对上标准菜名
    dish_rs = defaultdict(list)
    for r in rows:
        if not r['code'].startswith('B') or not (r['dish'] or '').strip():
            continue
        m = kb.match_dishes(r['dish'], limit=1) or kb.match_dishes(r['detail'] or '', limit=1)
        name = m[0]['name'] if m else ''
        if name and name not in has_card and name not in skip:
            dish_rs[name].append(r)
    ranked = []
    for name, rs in dish_rs.items():
        n, st = len({r['review_id'] for r in rs}), len({r['store'] for r in rs})
        if _hit(n, st, 'B'):
            probs = defaultdict(int)
            for r in rs:
                probs[kbmod.TYPES.get(r['code'], ('', r['code']))[1]] += 1
            ranked.append((n, st, name, rs, '、'.join(f'{k}{v}' for k, v in sorted(probs.items(), key=lambda x: -x[1]))))
    for n, st, name, rs, probs in sorted(ranked, key=lambda x: (-x[0], -x[1]))[:MAX_DISHES]:
        gaps.append({'kind': '补量化卡', 'key': f'卡:{name}', 'code': 'B', 'title': name, 'count': n, 'stores': st,
                     'samples': samples(rs, 2), 'temp_actions': [], 'practices': [], 'probs': probs})

    gaps += wrong_entries(con, kb, skip)
    for g in gaps:
        g['owner'] = owner_of(g['code'])
    order = {k: i for i, k in enumerate(KINDS)}
    gaps.sort(key=lambda g: (g['code'][0] != 'A' and not g.get('safety'), order[g['kind']], -g['count']))
    return gaps


def wrong_entries(con, kb, skip=()):
    """店长、品牌部反馈的“标准有误”。条目已改、已删或登记了不跟进的，自动算处理完。有反馈就列，不设门槛。"""
    import hashlib
    con.execute('''CREATE TABLE IF NOT EXISTS kb_feedback(id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER,
                   kb_id TEXT, who TEXT, role TEXT, reason TEXT, entry_hash TEXT, created_at TEXT, status TEXT DEFAULT '待处理')''')
    by = defaultdict(list)
    for f in con.execute("SELECT * FROM kb_feedback WHERE status='待处理' ORDER BY id").fetchall():
        e = kb.by_id.get(f['kb_id'])
        if e is None or f['kb_id'] in skip or (f['entry_hash'] and hashlib.md5(e['content'].encode()).hexdigest() != f['entry_hash']):
            con.execute("UPDATE kb_feedback SET status='已处理' WHERE id=?", (f['id'],))
            continue
        by[f['kb_id']].append(f)
    con.commit()
    out = []
    for kid, fs in by.items():
        e = kb.by_id[kid]
        cases = [con.execute('SELECT store, content FROM cases WHERE case_id=?', (f['case_id'],)).fetchone() for f in fs]
        cases = [c for c in cases if c]
        code = next((c for c in e['types'] if c in kbmod.TYPES), 'H9')
        out.append({'kind': '条目有误', 'key': f'有误:{kid}', 'code': code, 'title': f"{kid} {e['source']}·{e['title']}",
                    'count': len(fs), 'stores': len({c['store'] for c in cases}),
                    'samples': [(c['store'], str(c['content'] or '')[:150]) for c in cases[:2]],
                    'temp_actions': ['现在的内容：' + e['content'][:300]],
                    'practices': [f"{f['who']}（{f['role']}，#{f['case_id']}）：{f['reason']}" for f in fs[:4]]})
    return out


def remember(con, gaps, label):
    """记下每项第几次列出；本周没再出现的（已补上或不再高发）从记录里清掉。"""
    con.execute('CREATE TABLE IF NOT EXISTS kb_gap_items(key TEXT PRIMARY KEY, first_label TEXT, last_label TEXT, times INTEGER)')
    keep = set()
    for g in gaps:
        row = con.execute('SELECT * FROM kb_gap_items WHERE key=?', (g['key'],)).fetchone()
        if row and row['last_label'] == label:
            g['times'] = row['times']
        elif row:
            g['times'] = row['times'] + 1
            con.execute('UPDATE kb_gap_items SET last_label=?, times=? WHERE key=?', (label, g['times'], g['key']))
        else:
            g['times'] = 1
            con.execute('INSERT INTO kb_gap_items VALUES(?,?,?,1)', (g['key'], label, label))
        keep.add(g['key'])
    for (k,) in con.execute('SELECT key FROM kb_gap_items').fetchall():
        if k not in keep:
            con.execute('DELETE FROM kb_gap_items WHERE key=?', (k,))
    con.commit()


def write_xlsx(gaps, path, label, due):
    """和品牌部填过的《差评问题类型与解决办法》同一套列，填好可直接用 update_kb.py --methods 导入。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook()
    ws = wb.active
    ws.title = '问题类型'                     # 表名和列名不要改：导入时按这个找
    head = ['排名', '编码', '缺口类型', '问题类型', '出现次数', '涉及门店数', '第几次列出', '负责人', '典型差评（原文）',
            '系统临时做法（AI 写的；条目有误时是现在的内容）', '门店实际做法（回传；条目有误时是反馈原因）',
            '操作方法（请填写）', '负责岗位（请填写）', '需回传证据（请填写）', '回复顾客参考（请填写）',
            '处理意见（采纳填写 / 不跟进 / 下周再看 / 删除）', '清单编号']
    ws.append(head)
    thin = Side(style='thin', color='BFBFBF')
    for i, g in enumerate(gaps, 1):
        title = g['title']
        if g['kind'] == '补量化卡':
            title = f"{g['title']}（被吐槽：{g.get('probs', '')}）"
        ws.append([i, g['code'] if g['code'] in kbmod.TYPES else ('H9' if g['kind'] == '新问题' else ''),
                   g['kind'], title.split(' ', 1)[-1] if g['code'] in kbmod.TYPES and g['kind'] != '条目有误' else title,
                   g['count'], g['stores'], g.get('times', 1), g['owner'],
                   '\n'.join(f'{s}：{t}' for s, t in g['samples']),
                   '\n'.join(g['temp_actions']), '\n'.join(g['practices']),
                   '请把研发的量化及制作流程表（和已交的 10 道菜同格式）一起交回' if g['kind'] == '补量化卡' else
                   ('请写改正后的完整内容；不用改选“不跟进”，要删选“删除”' if g['kind'] == '条目有误' else
                   ('新问题：请写处理办法，并在“处理意见”里写归入哪个现有问题，或新建问题名称' if g['kind'] == '新问题' else '')),
                   '', '', '', '', f'{label}#{i:02d}'])
    widths = [5, 6, 11, 22, 8, 8, 8, 8, 50, 36, 36, 40, 12, 30, 34, 20, 14]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    fill_in = PatternFill('solid', fgColor='FFF2CC')
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name='Arial', bold=c.row == 1, size=10)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
            if c.row == 1:
                c.fill = PatternFill('solid', fgColor='D9E1F2')
            elif 12 <= c.column <= 16:
                c.fill = fill_in
    ws.freeze_panes = 'C2'
    dv = DataValidation(type='list', formula1='"采纳填写,不跟进,下周再看,删除"', allow_blank=True)
    ws.add_data_validation(dv)
    if ws.max_row > 1:
        dv.add(f'P2:P{ws.max_row}')
    wi = wb.create_sheet('填写说明')
    for t in [f'知识库待补清单（{label}）  请于 {due} 前交回',
              '',
              '这张表列的是上周差评里、知识库还没有处理办法的地方。黄色列请填写，其余列是系统统计，供参考。',
              '缺口类型：',
              '  补处理办法：这类问题还没有处理办法',
              '  办法没覆盖：已有处理办法，但顾客说的情况办法里没写到（看“系统临时做法”就知道 AI 是怎么凑的）',
              '  新问题：问题清单里还没有这一类，请写处理办法，并在“处理意见”里写归入哪个现有问题或新建问题名称',
              '  补量化卡：被吐槽的菜还没有出品量化卡，请转研发提供',
              '  条目有误：店长或品牌部反馈某条标准不对或做不到。黄色列写改正后的完整内容；不用改选“不跟进”，要删除选“删除”',
              '门槛：食品安全出现 1 次就列；其他一周 ≥3 次或 ≥2 家店。连续几周没补上的，“第几次列出”会累加。',
              '不需要补的：“处理意见”选“不跟进”，以后不再列出。',
              '写法和上次填的《差评问题类型与解决办法》一样：写清谁做、查什么、改什么；有数字就写数字，没写的数字 AI 不会编。']:
        wi.append([t])
    wi.column_dimensions['A'].width = 110
    for c in wi['A']:
        c.font = Font(name='Arial', bold=c.row == 1, size=12 if c.row == 1 else 10)
    wb.save(path)


def summary(gaps, owner, label, due, fname):
    mine = [g for g in gaps if g['owner'] == owner]
    if not mine:
        return ''
    cnt = defaultdict(int)
    for g in mine:
        cnt[g['kind']] += 1
    lines = [f'#### 知识库待补清单（{label}）', f'**{owner}** 本周 {len(mine)} 项：' +
             '，'.join(f'{k} {cnt[k]} 项' for k in KINDS if cnt[k]), '']
    for g in mine[:8]:
        warn = '⚠ ' if g['code'][0] == 'A' or g.get('safety') else ''
        again = f"（第 {g['times']} 次列出）" if g.get('times', 1) > 1 else ''
        lines.append(f"- {warn}{g['kind']}｜{g['title']}：{g['count']} 次，{g['stores']} 家店{again}")
    if len(mine) > 8:
        lines.append(f'- ……共 {len(mine)} 项，见表格')
    lines += ['', f'请在表格黄色列填写，**{due}前**交回。表格：{fname}']
    return '\n'.join(lines)
