#!/usr/bin/env python3
"""
三类周报（统计上一个自然周，周一到周日）：
  门店周报     店长、厨师长        默认周三发   本店表扬、本周最该改的 3–5 件、是否复发、待办情况
  运营总周报   运营总、品牌部；各区域总收自己区域   默认周一发   整体统计、门店排行和趋势、好在哪差在哪、需关注门店、升级、执行情况、营运指标
  创始人周报   创始人、合伙人、品牌部   默认周一发   大盘、食安和舆情风险、宏观问题和决策建议、定价份量、行业趋势
  知识库待补清单 品牌总、运营总     默认周一发   上周差评里知识库还没有处理办法的地方（见 kb_gaps.py），下周一前交回
  门店问题台账 品牌部、品牌总、运营总 默认周一发 从上线起每单的问题、回传、验收、复发（Excel，见 ledger.py）
  门店绩效     品牌部、品牌总、运营总；每家店长收自己的   每月 1 日发初版，4 日定版（--final）
  门店反馈清单 品牌部、品牌总、运营总 默认周一发   上周门店提的执行困难反馈、谁还没回复（Excel，见 feedback.py）

用法：
  ./report.sh 门店周报
  ./report.sh 运营总周报 --week 2026-11-09     # 指定那一周的周一
  ./report.sh 创始人周报 --print               # 只打印不发送
报告同时保存在 data/reports/。测试模式下都发给管理员（门店周报只发一家示例，其余存文件）。
"""
import argparse
import datetime as dt
import json
import re
import sys
import urllib.request
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import phase1 as p1  # noqa: E402
import analyze  # noqa: E402
import hq  # noqa: E402
import kb_gaps  # noqa: E402
import ledger  # noqa: E402
import qa_review  # noqa: E402

REPORT_DIR = p1.DATA_DIR / 'reports'
RISK_RX = re.compile(r'12315|12345|市场监管|食药监|曝光|报警|媒体|记者|律师|起诉|抖音|小红书|微博|发网上')
OPS_METRICS_NOTE = '（营运监控指标清单待营运确认，以下为暂定指标）'


def week_range(monday=None):
    today = dt.datetime.now(p1.TZ).date()
    start = dt.date.fromisoformat(monday) if monday else today - dt.timedelta(days=today.weekday() + 7)
    start -= dt.timedelta(days=start.weekday())
    days = [start + dt.timedelta(days=i) for i in range(7)]
    return days, f'{start.month}/{start.day}–{days[-1].month}/{days[-1].day}'


def q(days):
    ds = [d.isoformat() for d in days]
    return ds, ','.join('?' * len(ds))


def store_stats(con, days):
    """{门店: {n, avg, low, praises Counter, issues Counter((code)), hq Counter, dishes, details}}"""
    ds, ph = q(days)
    out = defaultdict(lambda: {'n': 0, 'sum': 0.0, 'low': 0, 'praise': Counter(), 'issue': Counter(),
                               'hqi': Counter(), 'detail': defaultdict(list), 'region': ''})
    for r in con.execute(f'SELECT store, store_id, star FROM reviews WHERE review_date IN ({ph})', ds):
        s = out[r['store_id'] or r['store']]
        s['name'] = r['store']
        s['n'] += 1
        s['sum'] += r['star'] or 0
        s['low'] += (r['star'] or 0) <= p1.STAR_MUST
    for r in con.execute(f'SELECT * FROM praises WHERE review_date IN ({ph})', ds):
        key = f"{r['target']}{(' ' + r['name']) if r['name'] else ''}"
        k = r['store_id'] or r['store']
        out[k]['praise'][key] += 1
        out[k]['detail']['p:' + key].append(r['detail'])
    for r in con.execute(f'SELECT * FROM issues WHERE review_date IN ({ph})', ds):
        if r['code'].startswith('H'):
            continue
        s = out[r['store_id'] or r['store']]
        (s['hqi'] if r['hq'] else s['issue'])[r['code']] += 1
        s['detail'][r['code']].append('：'.join(x for x in (r['dish'], r['detail']) if x))
    for v in out.values():
        v['avg'] = v['sum'] / v['n'] if v['n'] else 0
        v['rate'] = v['low'] / v['n'] * 100 if v['n'] else 0
    return out


def label_store(con, key):
    """key 是美团门店 ID（没有时是门店名）→ “城市·门店”。"""
    r = con.execute('SELECT city, store FROM reviews WHERE store_id=? OR store=? LIMIT 1', (key, key)).fetchone()
    city = ((r['city'] if r else '') or '').rstrip('市')
    store = (r['store'] if r else key) or key
    store = store.replace('大树餐厅', '').strip('（）() ')
    return f"{city}·{store}" if city else store


def top_praise(s, k=3):
    return '，'.join(f'{name} {n} 次' if n > 1 else name for name, n in s['praise'].most_common(k)) or '—'


def top_issue(s, k=3, hq_too=True):
    c = s['issue'] + (s['hqi'] if hq_too else Counter())
    return '，'.join(f'{analyze.CODES[code][1]} {n}' for code, n in c.most_common(k)) or '—'


def exec_stats(con, days, stores=None):
    ds = [d.isoformat() for d in days]
    rows = [c for c in con.execute("SELECT c.*, COALESCE(NULLIF(r.store_id,''), c.store) AS skey FROM cases c "
                                   "LEFT JOIN reviews r ON r.review_id=c.review_id WHERE c.sent_at IS NOT NULL "
                                   "AND substr(c.sent_at,1,10) >= ? AND substr(c.sent_at,1,10) <= ?", (ds[0], ds[-1]))
            if stores is None or c['skey'] in stores]
    now = dt.datetime.now(p1.TZ).isoformat(timespec='minutes')
    on_time = sum(1 for c in rows if c['submitted_at'] and c['deadline'] and c['submitted_at'][:16] <= c['deadline'][:16])
    return {'sent': len(rows), 'submitted': sum(1 for c in rows if c['submitted_at']),
            'on_time': on_time, 'accepted': sum(1 for c in rows if c['status'] == '已验收'),
            'returned': sum(c['returned_count'] or 0 for c in rows),
            'overdue': sum(1 for c in rows if c['status'] in ('待处理', '已退回') and (c['deadline'] or '9') < now)}


def save(name, label, text):
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    f = REPORT_DIR / f"{name}_{label.replace('/', '-').replace('–', '_')}.md"
    f.write_text(text, encoding='utf-8')
    return f


# ---------------- 门店周报 ----------------
def store_report(con, days, label, store, s, prev):
    pv = prev.get(store)
    lines = [f'### 本店口碑周报 · {label_store(con, store)} · {label}',
             f"评价 {s['n']} 条，平均 {s['avg']:.2f} 星，{p1.STAR_MUST:g} 星及以下 {s['low']} 条（{s['rate']:.1f}%"
             + (f"，上周 {pv['rate']:.1f}%" if pv and pv['n'] else '') + '）']
    if s['praise']:
        lines.append('**顾客表扬**\n\n' + '\n\n'.join(
            f"- {name}（{n} 次）" + (f"：{s['detail']['p:' + name][0]}" if s['detail']['p:' + name][0] else '')
            for name, n in s['praise'].most_common(5)))
    if s['issue']:
        lines.append('**本周最该改的 ' + str(min(5, len(s['issue']))) + ' 件**\n\n' + '\n\n'.join(
            f"{i}. {analyze.CODES[code][1]}（{n} 次）" + (f"：{'；'.join(x for x in s['detail'][code][:2] if x)}"
                                                       if any(s['detail'][code][:2]) else '')
            for i, (code, n) in enumerate(s['issue'].most_common(5), 1)))
    if pv:
        again = [analyze.CODES[c][1] for c in s['issue'] if c in pv['issue']]
        if again:
            lines.append('**上周的问题本周又出现了**：' + '、'.join(again[:5]))
    if s['hqi']:
        lines.append('**已汇总给总部的问题**（门店无权解决，按时回复顾客、如实上报即可）：'
                     + '，'.join(f'{analyze.CODES[c][1]} {n}' for c, n in s['hqi'].most_common()))
    e = exec_stats(con, days, {store})
    if e['sent']:
        lines.append(f"**待办情况**：本周 {e['sent']} 条，已提交 {e['submitted']} 条（按时 {e['on_time']} 条），"
                     f"已验收 {e['accepted']} 条，逾期未办 {e['overdue']} 条")
    return '\n\n'.join(lines)


def send_store_reports(con, days, label, dry):
    cur, prev = store_stats(con, days), store_stats(con, [d - dt.timedelta(days=7) for d in days])
    texts = {st: store_report(con, days, label, st, s, prev) for st, s in cur.items() if s['n']}
    path = save('门店周报', label, '\n\n---\n\n'.join(texts.values()))
    if dry:
        print('\n\n---\n\n'.join(texts.values()))
        return 0
    if not texts:
        return 0
    if p1.MODE == 'pilot':                      # 试点门店发店长、厨师长；其余照测试模式发一家示例给管理员
        n = 0
        roster = p1.load_roster()
        for st, text in texts.items():
            info = p1.roster_get(roster, cur[st].get('name', st), st)
            if p1.is_pilot(info):
                mobiles = sorted({m for _, m in hq.store_targets(cur[st].get('name', st), ['店长', '厨师长'], st) if m})
                if mobiles:
                    p1.rb.DT.markdown('本店口碑周报', text, mobiles=mobiles)
                    n += 1
        p1.rb.DT.markdown('门店周报（试点）', f'> 试点模式：已发给 {n} 家试点门店的店长、厨师长；全部 {len(texts)} 家'
                                          f'已保存在 {path.name}')
        return n + 1
    if p1.MODE != 'live':
        sample = max(texts, key=lambda st: cur[st]['n'])
        p1.rb.DT.markdown('门店周报（示例）', f'> 测试模式：正式上线后每家店发给店长、厨师长。这里只发评价最多的一家作示例，'
                                          f'全部 {len(texts)} 家已保存在 {path.name}\n\n' + texts[sample])
        return 1
    n = 0
    for st, text in texts.items():
        mobiles = [m for _, m in hq.store_targets(cur[st].get('name', st), ['店长', '厨师长'], st) if m]
        if mobiles:
            p1.rb.DT.markdown('本店口碑周报', text, mobiles=sorted(set(mobiles)))
            n += 1
    return n


# ---------------- 运营总周报 ----------------
def ops_report(con, days, label, only=None, title='门店口碑周报（运营）'):
    cur, prev = store_stats(con, days), store_stats(con, [d - dt.timedelta(days=7) for d in days])
    stores = [st for st in cur if cur[st]['n'] and (only is None or st in only)]
    lines = [p1.summary_text(con, days, label, title=title)]
    rank = sorted(stores, key=lambda st: (cur[st]['rate'], -cur[st]['avg']))
    rows = []
    for i, st in enumerate(rank, 1):
        s, pv = cur[st], prev.get(st)
        chg = f"（{'↑' if s['rate'] > pv['rate'] else '↓'}{abs(s['rate'] - pv['rate']):.1f}）" if pv and pv['n'] else ''
        rows.append(f"{i}. {label_store(con, st)}：评价{s['n']}，均星{s['avg']:.2f}，低分{s['rate']:.1f}%{chg}"
                    f"；好在：{top_praise(s)}；差在：{top_issue(s)}")
    lines.append(f'**门店排行**（按 {p1.STAR_MUST:g} 星及以下占比，低→高）\n\n' + '\n\n'.join(rows))
    watch = []
    for st in rank:
        s, pv = cur[st], prev.get(st)
        if s['n'] >= 10 and pv and pv['n'] and s['rate'] - pv['rate'] >= 3:
            watch.append(f"- {label_store(con, st)}：低分占比从 {pv['rate']:.1f}% 升到 {s['rate']:.1f}%，主要是{top_issue(s, 2)}")
    for st in rank[::-1][:3]:
        s = cur[st]
        if s['n'] >= 10 and s['rate'] >= 10 and not any(label_store(con, st) in w for w in watch):
            watch.append(f"- {label_store(con, st)}：低分占比 {s['rate']:.1f}%，排名靠后，主要是{top_issue(s, 2)}")
    if watch:
        lines.append('**需要关注或抽查的门店**\n\n' + '\n\n'.join(watch))
    ds = [d.isoformat() for d in days]
    esc = con.execute('SELECT * FROM escalations WHERE substr(fired_at,1,10) >= ? AND substr(fired_at,1,10) <= ?',
                      (ds[0], (days[-1] + dt.timedelta(days=1)).isoformat())).fetchall() if _has(con, 'escalations') else []
    if esc:
        lines.append('**本周升级的问题**\n\n' + '\n\n'.join(f"- {e['detail']}（{e['rule']}）" for e in esc[:15]))
    e = exec_stats(con, days, set(stores) if only is not None else None)
    replied = con.execute(f"SELECT AVG(replied) FROM reviews WHERE review_date IN ({','.join('?' * 7)})", ds).fetchone()[0]
    rec = sum(1 for st in stores if prev.get(st) and set(cur[st]['issue']) & set(prev[st]['issue']))
    lines.append(f'**营运监控指标**{OPS_METRICS_NOTE}\n\n'
                 f"- 下载时已回复顾客的比例：{(replied or 0) * 100:.1f}%\n\n"
                 f"- 待办：发出 {e['sent']} 条，按时提交 {e['on_time']} 条"
                 + (f"（按时率 {e['on_time'] / e['sent'] * 100:.0f}%）" if e['sent'] else '')
                 + f"，逾期未办 {e['overdue']} 条，退回 {e['returned']} 次\n\n"
                 f"- 同类问题连续两周出现的门店：{rec} 家")
    return '\n\n'.join(lines)


def _has(con, table):
    return bool(con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone())


def send_ops_report(con, days, label, dry):
    text = ops_report(con, days, label)
    save('运营总周报', label, text)
    if dry:
        print(text)
        return 0
    hq.notify_roles(['运营总', '品牌部'], '门店口碑周报（运营）', text)
    n = 1
    # 各区域总只看自己区域
    areas = defaultdict(set)
    roster = p1.load_roster()
    cur = store_stats(con, days)
    for key, s in cur.items():
        info = p1.roster_get(roster, s.get('name', key), key) or {}
        if info.get('area_head_mobile'):
            areas[(info.get('area_head', ''), info['area_head_mobile'], info.get('region', ''))].add(key)
    if p1.MODE == 'live':
        for (name, mob, region), keep in areas.items():
            if keep:
                p1.rb.DT.markdown('区域门店口碑周报', ops_report(con, days, label, keep, f'{region}区域门店口碑周报'),
                                  mobiles=[mob])
                n += 1
    return n


# ---------------- 创始人周报 ----------------
ADVICE_PROMPT = """你是连锁粤菜品牌“大树餐厅”的经营分析顾问，给创始人写周报里的“宏观问题和决策建议”。
下面是本周和本月全国门店的评价统计（JSON）。请找出 2–4 个**不是单店执行能解决、需要创始人或总部拍板**的问题，
例如：多店同时出现的菜品问题、份量和定价、区域口味差异、团购套餐设计、门店硬件、某类门店持续变差。
每条按：现象（必须引用 JSON 里的具体数字）→ 判断 → 建议（具体可执行）→ 由谁决定（从：创始人、行政总厨、产品研发负责人、
饮品研发总监、工程总监、运营总、品牌总、财务总 中选）。
不要编造 JSON 里没有的数字；单店执行问题（某店服务态度、某店卫生）不要写，那是运营的事。
只输出 JSON：{"建议":[{"现象":"...","判断":"...","建议":"...","由谁决定":"..."}]}"""


def advice(data):
    body = {'model': p1.AI_MODEL, 'temperature': 0.3, 'response_format': {'type': 'json_object'},
            'messages': [{'role': 'system', 'content': ADVICE_PROMPT},
                         {'role': 'user', 'content': json.dumps(data, ensure_ascii=False)}]}
    req = urllib.request.Request(f'{p1.AI_BASE}/chat/completions', data=json.dumps(body).encode(),
                                 headers={'Content-Type': 'application/json', 'Authorization': f'Bearer {p1.AI_KEY}'})
    with urllib.request.urlopen(req, timeout=120) as r:
        txt = json.loads(r.read().decode())['choices'][0]['message']['content']
    return json.loads(re.search(r'\{.*\}', txt, re.S).group(0)).get('建议') or []


def founder_report(con, days, label):
    ds, ph = q(days)
    pds, pph = q([d - dt.timedelta(days=7) for d in days])
    tot = lambda d, p: con.execute(f'SELECT COUNT(*), AVG(star), SUM(star<=?) FROM reviews WHERE review_date IN ({p})',
                                   [p1.STAR_MUST] + d).fetchone()
    n, avg, low = tot(ds, ph)
    pn, pavg, plow = tot(pds, pph)
    rate = (low or 0) / n * 100 if n else 0
    prate = (plow or 0) / pn * 100 if pn else 0
    stores = con.execute(f"SELECT COUNT(DISTINCT COALESCE(NULLIF(store_id,''), store)) FROM reviews "
                         f"WHERE review_date IN ({ph})", ds).fetchone()[0]
    lines = [f'### 创始人周报 · {label}',
             f'**大盘**：{stores} 家店，评价 {n} 条（上周 {pn}），平均 {avg or 0:.2f} 星（上周 {pavg or 0:.2f}），'
             f'{p1.STAR_MUST:g} 星及以下占比 {rate:.1f}%（上周 {prate:.1f}%）']
    # 食安和舆情
    risk = []
    for r in con.execute(f"SELECT DISTINCT i.review_id, i.store, i.detail, i.code FROM issues i WHERE i.review_date IN ({ph}) "
                         "AND i.code IN ('A1','A2','A3','A4')", ds):
        risk.append(f"- 食品安全｜{label_store(con, r['store'])}：{analyze.CODES[r['code']][1]}，{r['detail']}")
    for r in con.execute(f'SELECT store, content, star FROM reviews WHERE review_date IN ({ph}) AND star <= 3', ds):
        if RISK_RX.search(r['content'] or ''):
            m = RISK_RX.search(r['content'])
            risk.append(f"- 舆情风险｜{label_store(con, r['store'])} {r['star']} 星：提到“{m.group(0)}”")
    lines.append('**食品安全和舆情风险**\n\n' + ('\n\n'.join(risk[:10]) if risk else '本周没有发现'))
    # 宏观数据
    month = days[-1].strftime('%Y-%m')
    nat = Counter()
    nat_st = defaultdict(set)
    dish = Counter()
    for r in con.execute(f'SELECT * FROM issues WHERE review_date IN ({ph})', ds):
        if r['code'].startswith('H'):
            continue
        nat[r['code']] += 1
        nat_st[r['code']].add(r['store'])
        if r['dish']:
            dish[(r['dish'], r['code'])] += 1
    mon_n = con.execute('SELECT COUNT(*) FROM reviews WHERE substr(review_date,1,7)=?', (month,)).fetchone()[0]
    mon_pp = con.execute("SELECT code, COUNT(DISTINCT review_id) FROM issues WHERE substr(review_date,1,7)=? "
                         "AND code IN ('B10','G1') GROUP BY code", (month,)).fetchall()
    pp = {r[0]: r[1] for r in mon_pp}
    region = defaultdict(Counter)
    for r in con.execute(f'SELECT i.code, v.city FROM issues i JOIN reviews v ON v.review_id=i.review_id '
                         f'WHERE i.review_date IN ({ph})', ds):
        if not r['code'].startswith('H'):
            region[(r['city'] or '').rstrip('市')][analyze.CODES[r['code']][1]] += 1
    data = {'本周评价数': n, '上周评价数': pn, '本周低分占比%': round(rate, 1), '上周低分占比%': round(prate, 1),
            '本周全国问题Top': [{'问题': analyze.CODES[c][1], '条数': k, '涉及门店数': len(nat_st[c])}
                            for c, k in nat.most_common(10)],
            '本周菜品问题Top': [{'菜品': d, '问题': analyze.CODES[c][1], '条数': k} for (d, c), k in dish.most_common(10)],
            '本月份量问题条数': pp.get('B10', 0), '本月价格不值条数': pp.get('G1', 0), '本月评价总数': mon_n,
            '本周各城市问题Top3': {c: dict(v.most_common(3)) for c, v in region.items() if c}}
    try:
        adv = advice(data) if n else []
    except Exception as e:
        p1.log('决策建议生成失败：', e)
        adv = []
    if adv:
        lines.append('**宏观问题和决策建议**（AI 根据数据提出，供参考，最终由人判断）\n\n' + '\n\n'.join(
            f"{i}. **{a.get('现象', '')}**\n\n　判断：{a.get('判断', '')}\n\n　建议：{a.get('建议', '')}\n\n"
            f"　由谁决定：{a.get('由谁决定', '')}" for i, a in enumerate(adv[:4], 1)))
    if mon_n:
        lines.append(f"**定价和份量（本月至今）**：份量问题 {pp.get('B10', 0)} 条（占评价 {pp.get('B10', 0) / mon_n * 100:.1f}%），"
                     f"觉得贵或不值 {pp.get('G1', 0)} 条（{pp.get('G1', 0) / mon_n * 100:.1f}%）")
    cur = store_stats(con, days)
    ok = [st for st in cur if cur[st]['n'] >= 10]
    if ok:
        best = sorted(ok, key=lambda st: cur[st]['rate'])[:3]
        worst = sorted(ok, key=lambda st: -cur[st]['rate'])[:3]
        lines.append('**门店表现**\n\n最好：' + '、'.join(f"{label_store(con, s)}（{cur[s]['rate']:.1f}%）" for s in best)
                     + '\n\n最差：' + '、'.join(f"{label_store(con, s)}（{cur[s]['rate']:.1f}%）" for s in worst))
    lines.append('**行业趋势与机会**：待接入（需要确认资讯来源后开启）')
    return '\n\n'.join(lines)


def send_founder_report(con, days, label, dry):
    text = founder_report(con, days, label)
    save('创始人周报', label, text)
    if dry:
        print(text)
        return 0
    hq.notify_roles(['创始人', '合伙人', '品牌部'], '创始人周报', text)
    return 1


# ---------------- 知识库待补清单 ----------------
def send_kb_gaps(con, days, label, dry):
    kb = p1.get_kb()
    if not kb:
        p1.log('没有知识库（config/知识库.xlsx），不生成待补清单')
        return 0
    gaps = kb_gaps.collect(con, days, kb, kb_gaps.load_skip(p1.KB_PATH))
    if not dry:
        kb_gaps.remember(con, gaps, label)
    due_d = days[-1] + dt.timedelta(days=8)                  # 发清单那天的下一个周一
    due = f'{due_d.month}月{due_d.day}日（周一）'
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    path = REPORT_DIR / f"知识库待补清单_{label.replace('/', '-').replace('–', '_')}.xlsx"
    kb_gaps.write_xlsx(gaps, path, label, due)
    texts = {o: kb_gaps.summary(gaps, o, label, due, path.name) for o in ('品牌总', '运营总')}
    save('知识库待补清单', label, '\n\n---\n\n'.join(t for t in texts.values() if t) or '本周没有需要补充的地方')
    if dry:
        print('\n\n'.join(t for t in texts.values() if t) or '本周没有需要补充的地方')
        print(f'\n表格：{path}')
        return 0
    n = 0
    for owner, text in texts.items():
        if not text:
            continue
        hq.notify_roles([owner], '知识库待补清单', text)
        hq.send_file_roles([owner], path)
        n += 1
    return n


# ---------------- 派发质检（给人逐条审核 AI 的派发结果） ----------------
def send_qa(con, days, label, dry):
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    path = REPORT_DIR / f"派发质检_{label.replace('/', '-').replace('–', '_')}.xlsx"
    n, stat = qa_review.export(con, days, path, label)
    text = (f'#### 派发质检 {label}\n\n共 {n} 单。系统提醒：'
            + ('，'.join(f'{k} {v} 单' for k, v in stat.most_common()) or '无')
            + f'\n\n表格：{path.name}（先看“系统提醒”不为空的单）')
    print(text + f'\n\n表格：{path}')
    if dry:
        return 0
    hq.notify_roles([], '派发质检', text)       # 只发管理员
    hq.send_file_roles([], path)
    return 1


# ---------------- 门店反馈清单 ----------------
def send_feedback(con, days, label, dry):
    import feedback as fb
    rows, pending = fb.week_rows(con, days[0], days[-1]), fb.pending_rows(con)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    path = REPORT_DIR / f"门店反馈清单_{label.replace('/', '-').replace('–', '_')}.xlsx"
    text = fb.summary(rows, pending, label, path.name)
    if not text:
        p1.log('上周没有门店反馈，也没有待回复的，不发送')
        return 0
    fb.write_xlsx(rows, pending, path, label)
    save('门店反馈清单', label, text)
    if dry:
        print(text + f'\n\n表格：{path}')
        return 0
    hq.notify_roles(LEDGER_ROLES, '门店反馈清单', text)
    hq.send_file_roles(LEDGER_ROLES, path)
    return 1


# ---------------- 门店问题台账、门店绩效 ----------------
LEDGER_ROLES = ['品牌部', '品牌总', '运营总']


def send_ledger(con, days, label, dry):
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    today = dt.datetime.now(p1.TZ).date()
    path = REPORT_DIR / f'门店问题台账_{today:%Y%m%d}.xlsx'
    rows = ledger.write_ledger(con, path, f'{today.month}月{today.day}日')
    month = today.strftime('%Y-%m')
    m = [r for r in rows if r['派发时间'][:7] == month]
    rec = [r for r in m if r['_recur_n'] >= 2]
    stores = defaultdict(int)
    for r in rec:
        stores[r['门店']] += 1
    text = (f'#### 门店问题台账（截至 {today.month}月{today.day}日）\n\n'
            f'本月派单 {len(m)} 单：通过 {sum(r["结果"] == "通过" for r in m)}，待验收 {sum(r["结果"] == "待验收" for r in m)}，'
            f'逾期未回传 {sum(r["结果"] == "逾期未回传" for r in m)}，复发 {len(rec)} 单'
            + (('\n\n**复发较多的门店**：' + '、'.join(f'{s} {n} 次' for s, n in sorted(stores.items(), key=lambda x: -x[1])[:5]))
               if stores else '')
            + f'\n\n累计 {len(rows)} 单，明细、门店汇总、复发清单见表格：{path.name}')
    save('门店问题台账', label, text)
    if dry:
        print(text + f'\n\n表格：{path}')
        return 0
    hq.notify_roles(LEDGER_ROLES, '门店问题台账', text)
    hq.send_file_roles(LEDGER_ROLES, path)
    return 1


def send_perf(con, month, final, dry):
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    if final and not dry:
        ledger.lock(con, month)
    tag = '定版' if final else '初版'
    path = REPORT_DIR / f'门店绩效_{month}_{tag}.xlsx'
    out, details = ledger.write_perf(con, month, path, final)
    d1 = ledger.month_days(month)[1]
    due_d = d1 + dt.timedelta(days=ledger.APPEAL_DAYS)              # 申诉截止：次月 3 日（含）
    lock_d = due_d + dt.timedelta(days=1)
    due = f'{due_d.month}月{due_d.day}日'
    ranked = sorted([o for o in out if o.get('排名')], key=lambda o: o['排名'])
    lines = [f'#### 门店口碑绩效 {month}（{tag}）', f'参与排名 {len(ranked)} 家，样本不足只看执行分 {len(out) - len(ranked)} 家']
    if ranked:
        lines.append('**前 3**：' + '、'.join(f"{o['门店']} {o['总分']}" for o in ranked[:3]))
        lines.append('**后 3**：' + '、'.join(f"{o['门店']} {o['总分']}" for o in ranked[-3:]))
    fs = [o for o in out if o['食品安全']]
    if fs:
        lines.append('**有食品安全问题**：' + '、'.join(f"{o['门店']} {o['食品安全']} 次" for o in fs))
    pend = con.execute("SELECT COUNT(*) FROM cases WHERE perf_appeal='待处理' AND substr(sent_at,1,7)=?", (month,)).fetchone()[0]
    lines.append(f'已锁定，不再接受申诉。' if final else
                 f'门店可在 **{due}（含）前** 申诉；目前待处理申诉 {pend} 条。{lock_d.month}月{lock_d.day}日自动定版，'
                 f'也可以处理完后手动执行 `./report.sh 门店绩效 --final`。')
    lines.append(f'表格：{path.name}（权重和扣分为建议值，待品牌确认）')
    text = '\n\n'.join(lines)
    save(f'门店绩效_{tag}', month, text)
    if dry:
        print(text + f'\n\n表格：{path}')
        return 0
    hq.notify_roles(LEDGER_ROLES, f'门店绩效 {month} {tag}', text)
    hq.send_file_roles(LEDGER_ROLES, path)
    if final:
        return 1
    # 初版：每家店长收到自己的扣分明细，可以申诉
    texts = {o['门店']: ledger.store_perf_text(o, details, month, due) for o in out if o['派单'] or o['门店责任差评']}
    if p1.MODE == 'pilot':                      # 试点：台账只算试点门店的单，直接发给试点门店店长
        roster, n = p1.load_roster(), 1
        for o in out:
            name = o['门店'].split('·')[-1]
            if o['门店'] in texts and p1.is_pilot(p1.roster_get(roster, name, o['门店键'])):
                mobiles = [m for _, m in hq.store_targets(name, ['店长'], o['门店键']) if m]
                if mobiles:
                    p1.rb.DT.markdown('本店口碑绩效', texts[o['门店']], mobiles=mobiles)
                    n += 1
        return n
    if p1.MODE != 'live':
        if texts:
            sample = max(out, key=lambda o: o['派单'])['门店']
            p1.rb.DT.markdown('本店口碑绩效（示例）', f'> 测试模式：正式上线后每家店发给店长。这里只发一家作示例。\n\n'
                              + texts.get(sample, next(iter(texts.values()))))
        return 1
    n = 1
    for o in out:
        if o['门店'] not in texts:
            continue
        mobiles = [m for _, m in hq.store_targets(o['门店'].split('·')[-1], ['店长'], o['门店键']) if m]
        if mobiles:
            p1.rb.DT.markdown('本店口碑绩效', texts[o['门店']], mobiles=mobiles)
            n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('kind', choices=['门店周报', '运营总周报', '创始人周报', '知识库待补清单', '门店问题台账', '门店绩效',
                                     '派发质检', '门店反馈清单', '全部'])
    ap.add_argument('--month', help='门店绩效的月份，如 2026-11；默认上个月')
    ap.add_argument('--final', action='store_true', help='门店绩效定版：锁定后不再接受申诉')
    ap.add_argument('--week', help='那一周的周一，如 2026-11-09；默认上一周')
    ap.add_argument('--print', dest='dry', action='store_true', help='只打印，不发送')
    ap.add_argument('--from', dest='frm', help='派发质检：起始日期，如 2026-11-30（和 --to 一起用，代替 --week）')
    ap.add_argument('--to', help='派发质检：结束日期，如 2026-12-07')
    ap.add_argument('--rerun', action='store_true', help='派发质检：用现在的规则重新分析，出新旧对比表（不发送、不改记录）')
    o = ap.parse_args()
    con = p1.db_connect()
    analyze.ensure_tables(con)
    days, label = week_range(o.week)
    if o.kind == '派发质检' and o.frm:
        d0, d1 = dt.date.fromisoformat(o.frm), dt.date.fromisoformat(o.to or o.frm)
        days = [d0 + dt.timedelta(days=i) for i in range((d1 - d0).days + 1)]
        label = f'{d0.month}/{d0.day}–{d1.month}/{d1.day}'
    if o.kind == '派发质检' and o.rerun:
        REPORT_DIR.mkdir(parents=True, exist_ok=True)
        path = REPORT_DIR / f"复跑对比_{label.replace('/', '-').replace('–', '_')}.xlsx"
        n, stat = qa_review.rerun_export(con, days, path, label)
        text = (f'#### 复跑对比 {label}\n\n用现在的规则重新分析了 {n} 单（没有发给门店）：'
                + ('，'.join(f'{k} {v}' for k, v in stat.most_common()) or '无变化') + f'\n\n表格：{path.name}')
        print(text + f'\n\n表格：{path}')
        if not o.dry:
            hq.notify_roles([], '复跑对比', text)
            hq.send_file_roles([], path)
        return
    if o.kind == '门店绩效':
        today = dt.datetime.now(p1.TZ).date()
        month = o.month or (today.replace(day=1) - dt.timedelta(days=1)).strftime('%Y-%m')
        n = send_perf(con, month, o.final, o.dry)
        p1.log(f'门店绩效（{month}，{"定版" if o.final else "初版"}）：发出 {n} 条，已保存到 {REPORT_DIR}')
        return
    kinds = ['运营总周报', '创始人周报', '门店周报'] if o.kind == '全部' else [o.kind]
    for k in kinds:
        f = {'门店周报': send_store_reports, '运营总周报': send_ops_report, '创始人周报': send_founder_report,
             '知识库待补清单': send_kb_gaps, '门店问题台账': send_ledger, '派发质检': send_qa,
             '门店反馈清单': send_feedback}[k]
        n = f(con, days, label, o.dry)
        p1.log(f'{k}（{label}）：发出 {n} 条，已保存到 {REPORT_DIR}')


if __name__ == '__main__':
    main()
