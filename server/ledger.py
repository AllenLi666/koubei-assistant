#!/usr/bin/env python3
"""
门店问题台账、复发判定和门店绩效。

复发：同一家店、同一个问题编码（出品类再看是不是同一道菜），在上一单之后 RECUR_DAYS 天（默认 30）内又出现。
      派发消息里写明第几次、上一单的编号和回传，抄送区域经理；第 3 次起照常走累计升级。
台账：每单一行（问题、派发、回传、验收、复发、归属），按周导出 Excel 发品牌部、品牌总、运营总。
绩效：按月算，分执行（店长可控）和结果两部分。门店管不了的问题（定价份量、空调装修、团购）、
      疑似恶意、品牌部同意剔除的单不计入。初版发出后门店有 3 天申诉，品牌部处理后锁定为定版。

绩效规则（.env 可改，以下为建议值，待品牌确认）：
  PERF_W_EXEC=40  PERF_W_RESULT=60                 执行、结果权重
  执行分 = 50×按时回传率 + 50×一次通过率 − PERF_OVERDUE_PTS(5)×逾期单数（0–100；还在处理期内的单不算）
  结果分 = 100 − PERF_RATE_PTS(4)×差评率% − PERF_RECUR_PTS(10)×复发次数 − PERF_FS_PTS(20)×食品安全次数（0–100）
  PERF_FS_VETO=1 时食品安全一票否决（总分记 0）
  当月评价少于 PERF_MIN_REVIEWS(20) 条：只看执行分，不参与结果排名
"""
import datetime as dt
import json
from collections import defaultdict

import analyze
import kb as kbmod
import phase1 as p1

ENV = p1.ENV
RECUR_DAYS = int(ENV.get('RECUR_DAYS') or 30)
W_EXEC = float(ENV.get('PERF_W_EXEC') or 40)
W_RESULT = float(ENV.get('PERF_W_RESULT') or 60)
OVERDUE_PTS = float(ENV.get('PERF_OVERDUE_PTS') or 5)
RATE_PTS = float(ENV.get('PERF_RATE_PTS') or 4)
RECUR_PTS = float(ENV.get('PERF_RECUR_PTS') or 10)
FS_PTS = float(ENV.get('PERF_FS_PTS') or 20)
FS_VETO = (ENV.get('PERF_FS_VETO') or '0').strip() == '1'
MIN_REVIEWS = int(ENV.get('PERF_MIN_REVIEWS') or 20)
APPEAL_DAYS = 3
HQ = analyze.HQ_CODES | {'H1'}           # 总部负责 + 疑似恶意：不算门店的账


def ensure(con):
    analyze.ensure_tables(con)
    have = {r[1] for r in con.execute('PRAGMA table_info(cases)')}
    for col, typ in [('recur_n', 'INTEGER DEFAULT 0'), ('recur_prev', 'INTEGER'), ('recur_key', 'TEXT'),
                     ('perf_appeal', 'TEXT'), ('perf_appeal_note', 'TEXT'), ('perf_excluded', 'INTEGER DEFAULT 0')]:
        if col not in have:
            con.execute(f'ALTER TABLE cases ADD COLUMN {col} {typ}')
    con.commit()


# ---------------- 复发 ----------------
_DISH = {}


def _dish(name):
    """菜名统一成菜单上的标准名（叉烧 → 炭烧蜜汁叉烧），对不上就用原名。"""
    name = (name or '').strip()
    if not name:
        return ''
    if name not in _DISH:
        kb = p1.get_kb()
        m = kb.match_dishes(name, limit=1) if kb else []
        _DISH[name] = m[0]['name'] if m else name
    return _DISH[name]


def review_info(con, rid):
    r = con.execute('SELECT * FROM reviews WHERE review_id=?', (rid,)).fetchone()
    issues = con.execute('SELECT code, dish, detail FROM issues WHERE review_id=? ORDER BY id', (rid,)).fetchall()
    return r, issues


def store_key(r, case=None):
    if r is not None and (r['store_id'] or '').strip():
        return str(r['store_id'])
    return (r['store'] if r is not None else case['store']) or ''


def keys_of(issues):
    """门店要负责的问题：(编码, 菜品)。出品类带菜名，其他类菜名为空。"""
    out = []
    for i in issues:
        c = i['code']
        if c not in kbmod.TYPES or c in HQ or c == 'ALL':
            continue
        k = (c, _dish(i['dish']) if c.startswith('B') else '')
        if k not in out:
            out.append(k)
    return out


def key_label(k):
    code, dish = k
    name = kbmod.TYPES.get(code, ('', code))[1]
    return f'{code} {name}' + (f'·{dish}' if dish else '')


def recurrence(con, case):
    """返回 (第几次, 上一单, 命中的问题)。第 1 次时上一单为 None。派发时调用（只查同一家店）。"""
    analyze.ensure_tables(con)
    r, issues = review_info(con, case['review_id'])
    keys = keys_of(issues)
    if not keys or r is None:
        return 1, None, None
    day = dt.date.fromisoformat(r['review_date'])
    start = (day - dt.timedelta(days=RECUR_DAYS)).isoformat()
    # 试点/正式后，测试期的单没发给过门店，不能算“上一次”（和台账口径一致）
    live_only = " AND c.mode = 'live'" if p1.MODE in ('live', 'pilot') else ''
    prior = con.execute("""SELECT c.*, r.review_date FROM cases c JOIN reviews r ON r.review_id = c.review_id
                           WHERE c.case_id < ? AND c.sent_at IS NOT NULL AND c.status != '仅回复' AND r.review_date >= ? AND r.review_date <= ?
                           AND COALESCE(NULLIF(r.store_id, ''), r.store) = ?""" + live_only + ' ORDER BY c.case_id DESC',
                        (case['case_id'], start, day.isoformat(), store_key(r))).fetchall()
    pk = {c['case_id']: keys_of(review_info(con, c['review_id'])[1]) for c in prior}
    best = (1, None, None)
    for k in keys:
        prev = [c for c in prior if k in pk[c['case_id']]]
        if prev and len(prev) + 1 > best[0]:
            best = (len(prev) + 1, prev[0], k)
    return best


def recurrence_all(items):
    """台账用：items 按单号排好，每项有 case_id、skey、day(date)、keys。返回 {case_id: (第几次, 上一单号, 问题)}。"""
    by_store = defaultdict(list)
    out = {}
    for it in items:
        best = (1, None, None)
        start = it['day'] - dt.timedelta(days=RECUR_DAYS)
        prior = [p for p in by_store[it['skey']] if start <= p['day'] <= it['day']]
        for k in it['keys']:
            prev = [p for p in prior if k in p['keys']]
            if prev and len(prev) + 1 > best[0]:
                best = (len(prev) + 1, prev[-1]['case_id'], k)
        out[it['case_id']] = best
        by_store[it['skey']].append(it)
    return out


def recur_line(n, prev, k):
    if n < 2 or prev is None:
        return ''
    reply = (prev['manager_reply'] or '').replace('\n', ' ')
    reply = (reply[:60] + '……') if len(reply) > 60 else reply
    return (f"**⚠ 复发**：本店 {RECUR_DAYS} 天内第 {n} 次出现“{key_label(k)}”，上次 #{prev['case_id']}"
            f"（{prev['review_date'][5:]}）" + (f"回传：{reply}" if reply else '，上次没有回传')
            + '。请说明这次为什么没管住，已抄送区域经理。')


# ---------------- 台账 ----------------
def status_of(c, now_iso):
    s = c['status']
    if s == '已验收':
        return '通过'
    if s == '已提交':
        return '待验收'
    if s == '已退回':
        return '退回待重交'
    if s == '待处理':
        return '逾期未回传' if (c['deadline'] or '9') < now_iso else '处理中'
    return s or ''


def ledger_rows(con, since=None, until=None):
    ensure(con)
    roster = p1.load_roster()
    now_iso = dt.datetime.now(p1.TZ).isoformat(timespec='minutes')
    q = "SELECT * FROM cases WHERE sent_at IS NOT NULL AND status != '仅回复'"
    args = []
    if p1.MODE in ('live', 'pilot'):          # 正式上线/试点后，测试期间（及非试点门店）派发的单不进台账和绩效
        q += " AND mode = 'live'"

    if since:
        q += ' AND substr(sent_at,1,10) >= ?'
        args.append(since)
    if until:
        q += ' AND substr(sent_at,1,10) <= ?'
        args.append(until)
    # 复发要看之前的单，所以先把全部已派发的单建好索引（不受 since 限制）
    items, cache = [], {}
    for c in con.execute("SELECT * FROM cases WHERE sent_at IS NOT NULL AND status != '仅回复'" + (" AND mode = 'live'" if p1.MODE in ('live', 'pilot') else '')
                         + ' ORDER BY case_id').fetchall():
        r, issues = review_info(con, c['review_id'])
        cache[c['case_id']] = (r, issues)
        day = r['review_date'] if r is not None else (c['review_time'] or c['sent_at'])[:10].replace('/', '-')
        items.append({'case_id': c['case_id'], 'skey': store_key(r, c), 'day': dt.date.fromisoformat(day),
                      'keys': keys_of(issues)})
    rec = recurrence_all(items)
    out = []
    for c in con.execute(q + ' ORDER BY case_id', args).fetchall():
        r, issues = cache[c['case_id']]
        info = p1.roster_get(roster, c['store'], (r['store_id'] if r is not None else '') or '') or {}
        codes = [i['code'] for i in issues if i['code'] in kbmod.TYPES or i['code'].startswith('H')]
        ks = keys_of(issues)
        n, prev, k = rec[c['case_id']]
        back = con.execute("SELECT content FROM events WHERE case_id=? AND type='退回' ORDER BY id DESC LIMIT 1",
                           (c['case_id'],)).fetchone()
        on_time = bool(c['submitted_at'] and c['deadline'] and c['submitted_at'][:16] <= c['deadline'][:16])
        hq_only = bool(codes) and all(x in HQ for x in codes)
        out.append({
            '单号': c['case_id'], '日期': (r['review_date'] if r is not None else (c['review_time'] or '')[:10]),
            '门店': p1.store_label({'门店': c['store'], '城市': r['city'] if r is not None else ''}),
            '门店键': store_key(r, c), '区域': info.get('region', ''), '平台': c['platform'] or '', '星级': c['star'],
            '问题编码': '、'.join(dict.fromkeys(codes)),
            '问题': '、'.join(dict.fromkeys(kbmod.TYPES.get(x, ('', '其他'))[1] for x in codes)) or (c['category'] or ''),
            '菜品': '、'.join(dict.fromkeys(i['dish'] for i in issues if i['dish'])),
            '顾客原话': (c['content'] or '').replace('\n', ' ')[:100],
            '类型': c['category'] or '', '发给': c['sent_to'] or '', '派发时间': (c['sent_at'] or '')[:16].replace('T', ' '),
            '截止': (c['deadline'] or '')[:16].replace('T', ' '),
            '整改要求': '\n'.join(json.loads(c['actions'] or '[]')), '依据标准': c['kb_refs'] or '',
            '回传内容': c['manager_reply'] or '', '照片张数': len(json.loads(c['reply_photos'] or '[]')),
            '提交时间': (c['submitted_at'] or '')[:16].replace('T', ' '), '按时': '是' if on_time else ('否' if c['submitted_at'] else ''),
            '结果': status_of(c, now_iso), '退回次数': c['returned_count'] or 0, '退回原因': back['content'] if back else '',
            '逾期次数': c['overdue_count'] or 0,
            '复发': f'第 {n} 次' if n >= 2 else '', '复发问题': key_label(k) if n >= 2 else '',
            '上一单': prev if n >= 2 else '', '_recur_n': n,
            '归属': '总部' if hq_only else '门店',
            '绩效申诉': c['perf_appeal'] or '', '剔除': '是' if c['perf_excluded'] else '',
            '_keys': ks, '_case': c,
        })
    return out


LEDGER_COLS = ['单号', '日期', '门店', '区域', '平台', '星级', '问题编码', '问题', '菜品', '顾客原话', '发给', '派发时间', '截止',
               '整改要求', '依据标准', '回传内容', '照片张数', '提交时间', '按时', '结果', '退回次数', '退回原因', '逾期次数',
               '复发', '复发问题', '上一单', '归属', '绩效申诉', '剔除']
WIDTHS = {'单号': 7, '日期': 11, '门店': 22, '区域': 8, '平台': 6, '星级': 6, '问题编码': 10, '问题': 16, '菜品': 14,
          '顾客原话': 40, '发给': 14, '派发时间': 16, '截止': 16, '整改要求': 40, '依据标准': 12, '回传内容': 40,
          '照片张数': 8, '提交时间': 16, '按时': 6, '结果': 10, '退回次数': 8, '退回原因': 24, '逾期次数': 8, '复发': 8,
          '复发问题': 20, '上一单': 8, '归属': 6, '绩效申诉': 10, '剔除': 6}


def _sheet(wb, title, head, rows, widths, first=False):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.active if first else wb.create_sheet(title)
    ws.title = title
    ws.append(head)
    for r in rows:
        ws.append(r)
    for i, h in enumerate(head, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = widths.get(h, 12) if isinstance(widths, dict) else widths[i - 1]
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name='Arial', size=10, bold=c.row == 1)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if c.row == 1:
                c.fill = PatternFill('solid', fgColor='D9E1F2')
    ws.freeze_panes = 'B2'
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions
    return ws


def write_ledger(con, path, until_label):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    rows = ledger_rows(con)
    wb = Workbook()
    ws = _sheet(wb, '明细', LEDGER_COLS, [[r[k] for k in LEDGER_COLS] for r in reversed(rows)], WIDTHS, first=True)
    hi = {'逾期未回传': 'F8CBAD', '退回待重交': 'FFE699', '通过': 'E2EFDA'}
    col_res, col_rec = LEDGER_COLS.index('结果') + 1, LEDGER_COLS.index('复发') + 1
    for row in ws.iter_rows(min_row=2):
        if row[col_res - 1].value in hi:
            row[col_res - 1].fill = PatternFill('solid', fgColor=hi[row[col_res - 1].value])
        if row[col_rec - 1].value:
            row[col_rec - 1].fill = PatternFill('solid', fgColor='F8CBAD')

    # 门店汇总：本月 + 累计
    month = dt.datetime.now(p1.TZ).strftime('%Y-%m')
    agg = defaultdict(lambda: defaultdict(int))
    names, regions, top = {}, {}, defaultdict(lambda: defaultdict(int))
    for r in rows:
        k = r['门店键']
        names[k], regions[k] = r['门店'], r['区域']
        for scope in ('累计', '本月') if r['派发时间'][:7] == month else ('累计',):
            a = agg[(k, scope)]
            a['单数'] += 1
            a['按时'] += r['按时'] == '是'
            a['一次通过'] += r['结果'] == '通过' and r['退回次数'] == 0
            a['逾期'] += r['结果'] == '逾期未回传' or r['逾期次数'] > 0
            a['复发'] += r['_recur_n'] >= 2
            a['食品安全'] += r['类型'] == '食品安全'
        if r['_recur_n'] >= 2:
            top[k][r['复发问题']] += 1
    pct = lambda a, b: f'{a / b:.0%}' if b else ''
    srows = []
    for k in sorted(names, key=lambda k: (-agg[(k, '累计')]['复发'], -agg[(k, '累计')]['单数'])):
        m, t = agg[(k, '本月')], agg[(k, '累计')]
        worst = max(top[k].items(), key=lambda x: x[1])[0] if top[k] else ''
        srows.append([names[k], regions[k], m['单数'], pct(m['按时'], m['单数']), pct(m['一次通过'], m['单数']), m['逾期'],
                      m['复发'], m['食品安全'], t['单数'], pct(t['按时'], t['单数']), pct(t['一次通过'], t['单数']),
                      t['逾期'], t['复发'], t['食品安全'], worst])
    _sheet(wb, '门店汇总', ['门店', '区域', '本月单数', '本月按时率', '本月一次通过率', '本月逾期', '本月复发', '本月食品安全',
                        '累计单数', '累计按时率', '累计一次通过率', '累计逾期', '累计复发', '累计食品安全', '复发最多的问题'],
           srows, [22, 8, 9, 10, 12, 9, 9, 11, 9, 10, 12, 9, 9, 11, 24])

    # 复发清单：每个复发的问题，把历次单排在一起
    chains = defaultdict(list)
    for r in rows:
        for k in r['_keys']:
            chains[(r['门店键'], k)].append(r)
    crow = []
    for (sk, k), rs in sorted(chains.items(), key=lambda x: (-len(x[1]), names.get(x[0][0], ''))):
        if not any(x['_recur_n'] >= 2 for x in rs):
            continue
        for i, x in enumerate(rs, 1):
            crow.append([names[sk], key_label(k), i, x['单号'], x['日期'], x['顾客原话'], x['回传内容'], x['结果']])
    _sheet(wb, '复发清单', ['门店', '问题', '第几次', '单号', '日期', '顾客原话', '回传内容', '结果'], crow,
           [22, 24, 7, 7, 11, 40, 40, 10])
    wi = wb.create_sheet('说明')
    for t in [f'门店问题台账（截至 {until_label}）',
              '数据来自系统自动记录：派发、店长回传、品牌部验收都会自动进入台账。请不要在这张表里改数据，有误请走申诉，由品牌部在系统里处理。',
              f'复发：同一家店、同一个问题（出品类看同一道菜），{RECUR_DAYS} 天内又出现。复发的单派发时会写明第几次，并抄送区域经理。',
              '结果：处理中 / 逾期未回传 / 待验收 / 退回待重交 / 通过。按时 = 第一次提交在截止前。一次通过 = 通过且没有被退回。',
              '归属：定价份量、空调装修、团购、疑似恶意属于总部，不计入门店绩效。',
              '照片在监督群里按单号可以找到，服务器上保存在 data/photos/单号/。']:
        wi.append([t])
    wi.column_dimensions['A'].width = 110
    wb.save(path)
    return rows


# ---------------- 绩效 ----------------
def month_days(month):
    y, m = map(int, month.split('-'))
    d0 = dt.date(y, m, 1)
    d1 = dt.date(y + (m == 12), m % 12 + 1, 1)
    return d0, d1 - dt.timedelta(days=1)


def locked(con, month):
    r = con.execute("SELECT value FROM kv WHERE key=?", (f'perf_lock:{month}',)).fetchone()
    return r['value'] if r else ''


def lock(con, month):
    con.execute('INSERT OR REPLACE INTO kv(key, value) VALUES (?,?)',
                (f'perf_lock:{month}', dt.datetime.now(p1.TZ).isoformat(timespec='minutes')))
    con.commit()


def month_of_case(c):
    return (c['sent_at'] or c['created_at'] or '')[:7]


def performance(con, month):
    """返回 (门店结果列表, 扣分明细)。"""
    ensure(con)
    d0, d1 = month_days(month)
    rows = [r for r in ledger_rows(con, d0.isoformat(), d1.isoformat())]
    revs = con.execute("SELECT * FROM reviews WHERE review_date >= ? AND review_date <= ?",
                       (d0.isoformat(), d1.isoformat())).fetchall()
    total, bad, names = defaultdict(int), defaultdict(list), {}
    excluded_rids = {c['review_id'] for c in con.execute('SELECT review_id FROM cases WHERE perf_excluded=1')}
    for r in revs:
        k = store_key(r)
        names.setdefault(k, p1.store_label({'门店': r['store'], '城市': r['city']}))
        total[k] += 1
        if float(r['star'] or 5) > p1.STAR_MUST or r['review_id'] in excluded_rids:
            continue
        codes = [i['code'] for i in review_info(con, r['review_id'])[1]]
        if codes and all(c in HQ for c in codes):
            continue
        bad[k].append(r)
    by_store = defaultdict(list)
    for r in rows:
        names.setdefault(r['门店键'], r['门店'])
        if r['剔除'] or r['归属'] == '总部':
            continue
        by_store[r['门店键']].append(r)
    out, details = [], []
    for k in sorted(set(total) | set(by_store), key=lambda k: names.get(k, '')):
        rs = by_store.get(k, [])
        sent = len(rs)
        # 还在处理期内的单不算：按时率只看已提交或已逾期的，一次通过率只看已有验收结果的
        due = [r for r in rs if r['按时'] or r['结果'] == '逾期未回传']
        decided = [r for r in rs if r['结果'] == '通过' or r['退回次数'] > 0]
        on_time = sum(r['按时'] == '是' for r in due)
        first = sum(r['结果'] == '通过' and r['退回次数'] == 0 for r in decided)
        on_rate = on_time / len(due) if due else None
        first_rate = first / len(decided) if decided else None
        overdue = [r for r in rs if r['结果'] == '逾期未回传' or r['逾期次数'] > 0]
        recur = [r for r in rs if r['_recur_n'] >= 2]
        fs = [r for r in rs if r['类型'] == '食品安全']
        ex = max(0.0, min(100.0, 50 * (1 if on_rate is None else on_rate) + 50 * (1 if first_rate is None else first_rate)
                          - OVERDUE_PTS * len(overdue)))
        rate = 100 * len(bad[k]) / total[k] if total[k] else 0.0
        res = max(0.0, 100 - RATE_PTS * rate - RECUR_PTS * len(recur) - FS_PTS * len(fs))
        small = total[k] < MIN_REVIEWS
        score = ex if small else (W_EXEC * ex + W_RESULT * res) / (W_EXEC + W_RESULT)
        note = []
        if small:
            note.append(f'评价不足 {MIN_REVIEWS} 条，只看执行分')
        if FS_VETO and fs:
            score, note = 0.0, note + ['食品安全一票否决']
        out.append({'门店': names.get(k, k), '门店键': k, '评价数': total[k], '派单': sent,
                    '按时率': on_rate, '一次通过率': first_rate,
                    '逾期': len(overdue), '执行分': round(ex, 1), '门店责任差评': len(bad[k]), '差评率': rate / 100,
                    '复发': len(recur), '食品安全': len(fs), '结果分': round(res, 1), '总分': round(score, 1),
                    '样本不足': small, '说明': '；'.join(note)})
        for r in overdue:
            details.append([names.get(k, k), r['单号'], r['日期'], '逾期', -OVERDUE_PTS, '执行', r['问题'], r['顾客原话'], r['回传内容'], r['绩效申诉']])
        for r in due:
            if r['按时'] != '是' and r not in overdue:
                details.append([names.get(k, k), r['单号'], r['日期'], '未按时回传', '', '执行', r['问题'], r['顾客原话'], r['回传内容'], r['绩效申诉']])
        for r in decided:
            if r['退回次数']:
                details.append([names.get(k, k), r['单号'], r['日期'], f"被退回 {r['退回次数']} 次", '', '执行', r['问题'], r['顾客原话'], r['回传内容'], r['绩效申诉']])
        for r in recur:
            details.append([names.get(k, k), r['单号'], r['日期'], f'复发（{r["复发"]}）', -RECUR_PTS, '结果', r['复发问题'], r['顾客原话'], r['回传内容'], r['绩效申诉']])
        for r in fs:
            details.append([names.get(k, k), r['单号'], r['日期'], '食品安全', -FS_PTS, '结果', r['问题'], r['顾客原话'], r['回传内容'], r['绩效申诉']])
        for rv in bad[k]:
            c = con.execute('SELECT case_id, perf_appeal FROM cases WHERE review_id=?', (rv['review_id'],)).fetchone()
            details.append([names.get(k, k), c['case_id'] if c else '', rv['review_date'], '计入差评率', '', '结果', '',
                            (rv['content'] or '').replace('\n', ' ')[:100], '', (c['perf_appeal'] or '') if c else ''])
    ranked = sorted([o for o in out if not o['样本不足']], key=lambda o: -o['总分'])
    for i, o in enumerate(ranked, 1):
        o['排名'] = i
    return out, details


def write_perf(con, month, path, final):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    out, details = performance(con, month)
    wb = Workbook()
    pct = lambda v: '' if v is None else f'{v:.0%}'
    rows = [[o.get('排名', '—'), o['门店'], o['总分'], o['执行分'], o['结果分'], o['评价数'], o['派单'], pct(o['按时率']),
             pct(o['一次通过率']), o['逾期'], o['门店责任差评'], f"{o['差评率']:.1%}", o['复发'], o['食品安全'], o['说明']]
            for o in sorted(out, key=lambda o: (o['样本不足'], -o['总分']))]
    ws = _sheet(wb, '绩效汇总', ['排名', '门店', '总分', '执行分', '结果分', '评价数', '派单', '按时回传率', '一次通过率', '逾期单',
                             '门店责任差评', '差评率', '复发', '食品安全', '说明'],
                rows, [6, 24, 8, 8, 8, 8, 7, 10, 10, 8, 11, 8, 7, 9, 30], first=True)
    for row in ws.iter_rows(min_row=2):
        if row[13].value:
            row[13].fill = PatternFill('solid', fgColor='F8CBAD')
    _sheet(wb, '扣分明细', ['门店', '单号', '日期', '项目', '扣分', '维度', '问题', '顾客原话', '回传内容', '申诉'],
           details, [22, 7, 11, 16, 6, 6, 20, 40, 40, 10])
    wi = wb.create_sheet('规则说明')
    d0, d1 = month_days(month)
    due = d1 + dt.timedelta(days=APPEAL_DAYS)
    state = (f'定版（{locked(con, month)[:16].replace("T", " ")} 锁定）' if final else
             f'初版：门店可在 {due.month}月{due.day}日（含）前对明细提申诉，品牌部处理后锁定为定版')
    for t in [f'门店口碑绩效 {month}  {state}',
              '',
              f'总分 = 执行分 × {W_EXEC:g}% + 结果分 × {W_RESULT:g}%' + ('；食品安全一票否决' if FS_VETO else ''),
              f'执行分 = 50 × 按时回传率 + 50 × 一次通过率 − {OVERDUE_PTS:g} × 逾期单数（0–100 分）。还在处理期内、没提交也没逾期的单不算；没有可算的单记满分',
              f'结果分 = 100 − {RATE_PTS:g} × 差评率（%） − {RECUR_PTS:g} × 复发次数 − {FS_PTS:g} × 食品安全次数（最低 0 分）',
              f'差评率 = 门店责任的 {p1.STAR_MUST:g} 星及以下评价 ÷ 当月全部评价；复发 = 同店同问题 {RECUR_DAYS} 天内再次出现',
              f'当月评价少于 {MIN_REVIEWS} 条的门店只看执行分，不参与排名',
              '不计入：定价份量、空调装修、团购（总部负责）；疑似恶意；品牌部同意剔除的单',
              '申诉：店长私聊机器人发“#单号 绩效申诉 原因”；品牌部在监督群 @机器人 “#单号 剔除 原因”或“#单号 不剔除 原因”',
              '以上权重和扣分为建议值，待品牌确认后在 .env 里修改（PERF_ 开头）']:
        wi.append([t])
    wi.column_dimensions['A'].width = 110
    wb.save(path)
    return out, details


def store_perf_text(o, details, month, due):
    mine = [d for d in details if d[0] == o['门店'] and d[3] != '计入差评率']
    ontime = '—' if o['按时率'] is None else f"{o['按时率']:.0%}"
    lines = [f"### 本店口碑绩效 {month}（初版）",
             f"**{o['门店']}**　总分 {o['总分']}（执行 {o['执行分']}、结果 {o['结果分']}）"
             + (f"　排名 {o['排名']}" if o.get('排名') else '') + (f"\n\n{o['说明']}" if o['说明'] else ''),
             f"派单 {o['派单']}　按时 {ontime}　逾期 {o['逾期']}　复发 {o['复发']}　食品安全 {o['食品安全']}　"
             f"门店责任差评 {o['门店责任差评']} 条"]
    if mine:
        lines.append('**扣分项**\n\n' + '\n\n'.join(f'- #{d[1]} {d[2]} {d[3]}' + (f'（{d[4]:g} 分）' if d[4] != '' else '')
                                               for d in mine[:10]))
    lines.append(f'对哪一条有异议，**{due}（含）前**私聊回复“#单号 绩效申诉 原因”，品牌部处理后定版。')
    return '\n\n'.join(lines)
