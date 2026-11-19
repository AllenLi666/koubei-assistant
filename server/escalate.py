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
                 f'{store}：{dish}“{name(code)}” {mname}已 {len(lst)} 条')
    for (dish, code), lst in dish_nation.items():
        if len(lst) >= TH_DISH_NATION:
            fire('菜品全国', f'{dish}|{code}', month, len(lst), ['行政总厨', '产品研发负责人'], [],
                 '菜品问题升级（全国）', f'{dish}“{name(code)}” {mname}全国 {len(lst)} 条，涉及 {len({x["store"] for x in lst})} 家店')
    for (dish, code), lst in drink_15.items():
        if len(lst) >= TH_DRINK_15D:
            fire('饮品全国', f'{dish}|{code}', ref.isoformat()[:7] + f'-{(ref.day - 1) // 15}', len(lst),
                 ['饮品研发总监'], [], '饮品问题升级（请启动测试，3 天内答复门店）',
                 f'{dish}“{name(code)}” 近 15 天全国 {len(lst)} 条，涉及 {len({x["store"] for x in lst})} 家店')
    for ((sid, store), dish, code), dates in drink_day.items():
        ds = sorted(set(dates))
        store = label(sid, store)
        for a, b in zip(ds, ds[1:]):
            if (dt.date.fromisoformat(b) - dt.date.fromisoformat(a)).days == 1:
                fire('饮品连续2天', f'{sid or store}|{dish}|{code}', b, 2, [], hq.store_targets(raw_name(store), ['店长', '厨师长'], sid),
                     '饮品连续 2 天被反映（请先在店内测试操作标准）', f'{store}：{dish}“{name(code)}”（{a}、{b}）')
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
                 '空调、设施问题升级', line)
        elif code == 'G2':
            fire('团购', key, month, n, ['品牌总', '财务总', '运营总'], [], '团购套餐问题升级', line)
        elif code in ('B10', 'G1') or code.startswith('H') or code.startswith('A'):
            continue                                  # 定价份量进创始人周报；食品安全已单条处理
        else:
            if code.startswith('D'):
                fire('服务区域总', key, month, n, [], hq.store_targets(raw, ['区域总'], sid),
                     '服务问题反复（请约谈店长）', line)
            who = ['厨师长'] if code.startswith('B') else ['店长']
            fire('门店反复', key, month, n, [], hq.store_targets(raw, who, sid),
                 '同类问题本月反复出现', line + '，请重点排查')
    con.commit()

    sent = 0
    if out and p1.MODE != 'live':                 # 测试模式：全部合并成一条发给管理员，不刷屏
        parts = []
        for (roles, extra, title), lines in out.items():
            who = '、'.join(list(roles) + [t[0] for t in extra])
            parts.append(f'**{title}**（正式上线后发给 {who}）\n\n' + '\n\n'.join(f'- {l}' for l in lines[:20]))
        p1.rb.DT.markdown('累计升级提醒', '> 测试模式：以下提醒正式上线后分别发给对应负责人\n\n### 累计升级提醒\n\n'
                          + '\n\n'.join(parts))
        return 1
    for (roles, extra, title), lines in out.items():
        text = f'### {title}\n\n' + '\n\n'.join(f'- {l}' for l in lines[:30])
        if title.startswith('同类问题'):
            text += '\n\n这些问题来自本月的中差评和好评里的小问题，请在本周内排查原因并在周报里跟进。'
        try:
            hq.notify_roles(list(roles), title, text, extra=list(extra))
            sent += 1
        except Exception as e:
            p1.log('  升级消息发送失败：', e)
    return sent


if __name__ == '__main__':
    print(f'发出 {run(p1.db_connect(), sys.argv[1] if len(sys.argv) > 1 else None)} 条升级消息')
