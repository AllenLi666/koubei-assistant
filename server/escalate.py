#!/usr/bin/env python3
"""
累计升级：问题点累计到门槛，发给对应负责人。每个门槛在同一周期只触发一次；同一批收件人合并成一条消息。

门槛（来自《问题表》各方回答；标“建议”的是没给数字、先用的建议值，.env 可改）：
  菜品口味/出品  单店当月同一道菜同类问题 ≥3 条，或全国当月 ≥70 条 → 行政总厨（5 天内答复门店）
  饮品           全国 15 天内同一饮品同类问题 ≥25 条 → 饮品研发总监（3 天内答复）
                 同店同一饮品同类问题连续 2 天 → 店长、厨师长先在店内测试操作标准
  空调/装修设施  单店当月 ≥3 条（建议）→ 工程总监、运营总
  团购套餐       单店当月 ≥3 条（建议）→ 品牌总、财务总、运营总
  服务           单店当月同类 ≥3 条（建议）→ 区域总约谈店长
  门店可控问题   单店当月同类 ≥3 条（建议，含好评里的小问题）→ 店长或厨师长单独提醒
  定价、份量     不单独发，进创始人周报（看占比）
"""
import datetime as dt
import re
import sys
from collections import defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import phase1 as p1  # noqa: E402
import analyze  # noqa: E402
import hq  # noqa: E402

ENV = p1.ENV
TH_STORE = int(ENV.get('ESC_STORE_MONTH') or 3)
TH_DISH_NATION = int(ENV.get('ESC_DISH_NATION_MONTH') or 70)
TH_DRINK_15D = int(ENV.get('ESC_DRINK_15DAYS') or 25)
DRINK_CATS = ('青春佐茶', '软饮', '饮品', '茶', '咖啡')
TASTE = {f'B{i}' for i in range(1, 14)} - {'B10'}
PERIOD_NAME = lambda m: f'{int(m[5:7])}月'
raw_name = lambda s: s.split('·', 1)[-1]


def ensure(con):
    analyze.ensure_tables(con)
    con.execute("""CREATE TABLE IF NOT EXISTS escalations(rule TEXT, key TEXT, period TEXT, fired_at TEXT,
                   count INTEGER, detail TEXT, PRIMARY KEY(rule, key, period))""")
    con.commit()


def dish_index():
    kb = p1.get_kb() or (p1.kbmod.KB.load(p1.KB_PATH) if p1.KB_PATH.exists() else None)
    return kb


def norm_dish(kb, name):
    """顾客说的菜名 → 菜单上的菜名（认不出就用原话）；返回 (菜名, 是否饮品)。"""
    name = (name or '').strip()
    if not name:
        return '', False
    if kb:
        d = kb.match_dishes(name, limit=1)
        if d:
            return d[0]['name'], any(c in d[0]['info'] for c in DRINK_CATS)
    return name, any(w in name for w in ('奶茶', '柠檬茶', '柠茶', '咖啡', '果汁', '饮'))


def brand_method(kb, code):
    """知识库里这个问题的品牌部处理办法：返回 (编号, 操作方法第一句)。没有返回 ('', '')。"""
    if not kb:
        return '', ''
    ids = [k for k in kb.primary.get(code, []) if k in kb.by_id and kb.by_id[k]['source'].startswith('品牌部')]
    ids = ids or [e['id'] for e in kb.entries if e['source'].startswith('品牌部') and code in e['types']]
    if not ids:
        return '', ''
    e = kb.by_id[ids[0]]
    m = re.search(r'操作方法：(.+?)(?:\n需回传证据：|\n回复顾客参考：|$)', e['content'], re.S)
    text = re.sub(r'\s+', ' ', (m.group(1) if m else e['content'])).strip()
    first = re.split(r'(?<=[。；])', text)[0]
    return e['id'], (first if len(first) <= 70 else first[:70] + '……')


def card_of(kb, dish):
    if not kb or not dish:
        return ''
    cards = [e['id'] for e in kb.entries if dish in e.get('dishes', ())]
    return cards[0] if cards else ''


ACTION = {
    '菜品单店': '请判断是门店操作问题还是配方问题：{card}5 天内答复门店（改配方 / 改操作标准 / 不改），并告诉门店怎么做',
    '菜品全国': '多家店同时出现，请评估是否调整配方或操作标准{card2}，并给各店统一答复',
    '饮品全国': '请启动饮品测试，3 天内答复门店',
    '饮品连续2天': '请当天按饮品操作标准试做一杯，核对配料和用量，有偏差立即纠正',
    '设施': '请安排工程排查并给出维修时间；门店先拍现场照片说明情况',
    '团购': '请核对团购套餐内容、核销规则和门店执行是否一致',
    '服务区域总': '请约谈店长，复盘这几单的接待经过，定下改进动作，下次巡店复查',
}


def fired(con, rule, key, period):
    return con.execute('SELECT 1 FROM escalations WHERE rule=? AND key=? AND period=?', (rule, key, period)).fetchone()


def run(con, ref_day=None):
    ensure(con)
    last = con.execute('SELECT MAX(review_date) FROM issues').fetchone()[0]
    if not last:
        return 0
    ref = dt.date.fromisoformat(ref_day or last)
    month = ref.strftime('%Y-%m')
    kb = dish_index()
    rows = con.execute("SELECT * FROM issues WHERE substr(review_date,1,7)=? OR review_date >= ?",
                       (month, (ref - dt.timedelta(days=14)).isoformat())).fetchall()
    out = defaultdict(list)          # (角色元组, 额外收件人元组, 标题) → [行]
    now = dt.datetime.now(p1.TZ).isoformat(timespec='seconds')

    def detail(rule, code, dish, lst):
        """每条升级下面：怎么做（品牌部办法 / 量化卡）+ 顾客原话 + 相关单号。"""
        bits = []
        kid, how = brand_method(kb, code)
        card = card_of(kb, dish)
        if rule in ACTION:
            bits.append('**怎么做**：' + ACTION[rule].format(
                card=f'先对照出品量化卡 {card} 到店抽查出品；' if card else '这道菜还没有量化卡，先到店看一次实际操作；',
                card2=f'（量化卡 {card}）' if card else ''))
        if how and rule == '门店反复':
            bits.append(f'**怎么做**：{how}［{kid}］')
        elif how and rule not in ('设施', '团购', '饮品全国'):
            bits.append(f'**品牌部办法**：{how}［{kid}］')
        quotes = list(dict.fromkeys(x['detail'] for x in lst if x['detail']))[:2]
        if quotes:
            bits.append('**顾客说**：' + '；'.join(f'“{q}”' for q in quotes))
        rids = [x['review_id'] for x in lst]
        if rids:
            ph = ','.join('?' * len(rids))
            cs = [r[0] for r in con.execute(f'SELECT case_id FROM cases WHERE sent_at IS NOT NULL AND review_id IN ({ph}) '
                                            f'ORDER BY case_id', rids).fetchall()]
            if cs:
                bits.append('**相关单号**：' + ' '.join(f'#{c}' for c in cs[:8]) + ('……' if len(cs) > 8 else ''))
        return ''.join('\n\n　' + b for b in bits)

    def fire(rule, key, period, count, roles, extra, title, line):
        if fired(con, rule, key, period):
            return
        con.execute('INSERT INTO escalations(rule, key, period, fired_at, count, detail) VALUES (?,?,?,?,?,?)',
                    (rule, key, period, now, count, line))
        out[(tuple(roles), tuple(extra), title)].append(line)

    by_store = defaultdict(list)     # (门店, 编码) → [行]
    dish_store, dish_nation, drink_15, drink_day = (defaultdict(list) for _ in range(4))
    for r in rows:
        in_month = r['review_date'][:7] == month
        dish, is_drink = norm_dish(kb, r['dish'])
        sk = (r['store_id'] or '', r['store'])          # 按美团门店 ID 区分同名门店
        if in_month:
            by_store[(sk, r['code'])].append(r)
        if dish and r['code'] in TASTE:
            if is_drink:
                if r['review_date'] >= (ref - dt.timedelta(days=14)).isoformat():
                    drink_15[(dish, r['code'])].append(r)
                drink_day[(sk, dish, r['code'])].append(r['review_date'])
            elif in_month:
                dish_store[(sk, dish, r['code'])].append(r)
                dish_nation[(dish, r['code'])].append(r)
    name = lambda c: analyze.CODES[c][1]
    cities = {}

    def label(sid, store):
        if sid not in cities:
            r = con.execute('SELECT city FROM reviews WHERE store_id=? LIMIT 1', (sid,)).fetchone() if sid else None
            cities[sid] = ((r[0] if r else '') or '').rstrip('市')
        return f"{cities[sid]}·{store}" if cities[sid] else store
    mname = PERIOD_NAME(month)

    for ((sid, store), dish, code), lst in dish_store.items():
        if len(lst) >= TH_STORE:
            store = label(sid, store)
            fire('菜品单店', f'{sid or store}|{dish}|{code}', month, len(lst), ['行政总厨'], hq.store_targets(raw_name(store), ['厨师长'], sid),
                 '菜品问题升级（请 5 天内答复门店，包括“不改”）',
                 f'{store}：{dish}“{name(code)}” {mname}已 {len(lst)} 条' + detail('菜品单店', code, dish, lst))
    for (dish, code), lst in dish_nation.items():
        if len(lst) >= TH_DISH_NATION:
            fire('菜品全国', f'{dish}|{code}', month, len(lst), ['行政总厨', '产品研发负责人'], [],
                 '菜品问题升级（全国）', f'{dish}“{name(code)}” {mname}全国 {len(lst)} 条，涉及 {len({x["store"] for x in lst})} 家店'
                 + detail('菜品全国', code, dish, lst))
    for (dish, code), lst in drink_15.items():
        if len(lst) >= TH_DRINK_15D:
            fire('饮品全国', f'{dish}|{code}', ref.isoformat()[:7] + f'-{(ref.day - 1) // 15}', len(lst),
                 ['饮品研发总监'], [], '饮品问题升级（请启动测试，3 天内答复门店）',
                 f'{dish}“{name(code)}” 近 15 天全国 {len(lst)} 条，涉及 {len({x["store"] for x in lst})} 家店'
                 + detail('饮品全国', code, dish, lst))
    for ((sid, store), dish, code), dates in drink_day.items():
        ds = sorted(set(dates))
        store = label(sid, store)
        for a, b in zip(ds, ds[1:]):
            if (dt.date.fromisoformat(b) - dt.date.fromisoformat(a)).days == 1:
                fire('饮品连续2天', f'{sid or store}|{dish}|{code}', b, 2, [], hq.store_targets(raw_name(store), ['店长', '厨师长'], sid),
                     '饮品连续 2 天被反映（请先在店内测试操作标准）', f'{store}：{dish}“{name(code)}”（{a}、{b}）'
                     + detail('饮品连续2天', code, dish, []))
                break

    for ((sid, raw), code), lst in by_store.items():
        n = len(lst)
        if n < TH_STORE:
            continue
        store = label(sid, raw)
        key = f'{sid or raw}|{code}'
        line = f'{store}：{name(code)} {mname}已 {n} 条'
        if code in ('F2', 'F4'):
            fire('设施', key, month, n, ['工程总监', '运营总'], hq.store_targets(raw, ['店长'], sid),
                 '空调、设施问题升级', line + detail('设施', code, '', lst))
        elif code == 'G2':
            fire('团购', key, month, n, ['品牌总', '财务总', '运营总'], [], '团购套餐问题升级', line + detail('团购', code, '', lst))
        elif code in ('B10', 'G1') or code.startswith('H') or code.startswith('A'):
            continue                                  # 定价份量进创始人周报；食品安全已单条处理
        else:
            if code.startswith('D'):
                fire('服务区域总', key, month, n, [], hq.store_targets(raw, ['区域总'], sid),
                     '服务问题反复（请约谈店长）', line + detail('服务区域总', code, '', lst))
            who = ['厨师长'] if code.startswith('B') else ['店长']
            fire('门店反复', key, month, n, [], hq.store_targets(raw, who, sid),
                 '同类问题本月反复出现', line + '，请重点排查' + detail('门店反复', code, '', lst))
    con.commit()

    sent = 0
    live_out = out if p1.MODE == 'live' else {}
    if p1.MODE == 'pilot':                        # 试点：只发给试点门店本店人员的提醒照常发，其余合并给管理员
        pm = {v.get(k) for v in p1.load_roster().values() if p1.is_pilot(v)
              for k in ('manager_mobile', 'chef_mobile', 'area_mgr_mobile', 'area_head_mobile') if v.get(k)}
        live_out = {k: v for k, v in out.items() if not k[0] and k[1] and all(t[1] in pm for t in k[1])}
        out = {k: v for k, v in out.items() if k not in live_out}
    if out and p1.MODE != 'live':                 # 测试模式：全部合并成一条发给管理员，不刷屏
        parts = []
        tag = '试点模式（非试点门店及总部汇总）' if p1.MODE == 'pilot' else '测试模式'
        for (roles, extra, title), lines in out.items():
            who = '、'.join(list(roles) + [t[0] for t in extra])
            parts.append(f'**{title}**（正式上线后发给 {who}）\n\n' + '\n\n'.join(f'- {l}' for l in lines[:20]))
        parts = parts[:12] + ([f'……另有 {len(parts) - 12} 组，正式上线后分别发给各自负责人'] if len(parts) > 12 else [])
        p1.rb.DT.markdown('累计升级提醒', f'> {tag}：以下提醒正式上线后分别发给对应负责人\n\n### 累计升级提醒\n\n'
                          + '\n\n'.join(parts))
        sent = 1
    for (roles, extra, title), lines in live_out.items():
        text = f'### {title}\n\n' + '\n\n'.join(f'- {l}' for l in lines[:30])
        if title.startswith('同类问题'):
            text += '\n\n这些问题来自本月的中差评和好评里的小问题，请在本周内排查原因并在周报里跟进。'
        try:
            hq.notify_roles(list(roles), title, text, extra=list(extra), live=True)
            sent += 1
        except Exception as e:
            p1.log('  升级消息发送失败：', e)
    return sent


if __name__ == '__main__':
    print(f'发出 {run(p1.db_connect(), sys.argv[1] if len(sys.argv) > 1 else None)} 条升级消息')
