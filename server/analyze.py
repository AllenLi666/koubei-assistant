#!/usr/bin/env python3
"""
AI 拆分：把每条评价（所有星级）拆成“问题点”和“表扬”，存入数据库，供分流、累计升级和周报使用。

- 问题点用知识库的统一编码（kb.TYPES，A1…G3）+ H1 疑似恶意 / H2 只有情绪 / H9 其他
- 表扬：被点名的员工、被夸的菜、服务、环境
- 20 条评价合成一次 AI 调用；已拆过的评价不重复调用
"""
import json
import re
import time
import urllib.request

import kb as kbmod
import phase1 as p1

CODES = {**{k: v for k, v in kbmod.TYPES.items() if k != 'ALL'},
         'H1': ('其他', '疑似恶意、与本店无关'), 'H2': ('其他', '只有情绪、没有具体问题'), 'H9': ('其他', '其他')}

# 编码 → 每日汇总里的问题类型（和派发消息的类型一致）
CODE_CATEGORY = {'A': '食品安全', 'B': '出品', 'C': '上菜与排队', 'D': '服务', 'E': '卫生与环境',
                 'F': '设施', 'G': '价格与团购'}


def category_of(code):
    if code == 'H1':
        return '疑似恶意或违规'
    if code.startswith('H'):
        return '情绪发泄或无具体内容'
    return CODE_CATEGORY.get(code[0], '情绪发泄或无具体内容')


# 门店无权解决、由总部负责的问题（规范：定价份量、空调、装修、团购）
HQ_CODES = {'B10', 'G1', 'F2', 'F4', 'G2'}
FOOD_SAFETY = {'A1', 'A2', 'A3', 'A4'}

PROMPT = """你是连锁粤菜品牌“大树餐厅”的顾客评价分析员。用户会给你一批大众点评/美团评价（各种星级都有），请逐条找出：
1. 问题：顾客明确抱怨的每一个问题，从问题清单里选编码。
2. 表扬：顾客明确夸奖的点（被点名的员工、某道菜、服务、环境）。

问题清单（编码 大类/问题）：
{plist}

规则：
- 份量少归 B10，觉得贵/不值归 G1，菜凉归 B11；菜里吃出头发、虫等归 A1，吃后不舒服归 A2，环境里看到虫归 E4。
- 空调太热太冷、通风、异味归 F2；装修、灯光、设施损坏归 F4；团购券、套餐内容归 G2。
- 某道菜或饮品卖完了、没有了、点不了，归 C3（售罄未告知），不归 G2。
- 只是主观觉得“不新鲜”“像预制菜”“食材差”，没说变质、发臭、异味、发霉、吃后不适的，归 B13（品质差、用料差），不归 A3；A3 只用于有变质迹象的。
- 肉禽没熟、带血发粉归 A2 以外的食品安全问题时写 H9 并写清（如“鸡肉没熟带血”）；顾客说孩子噎呛、窒息风险、烫伤、过敏归 A4。
- 按整句意思判断，不按关键词：“这么难吃还排队”不是排队问题（不写 C4）；“玻璃很多”是装修，不是异物。
- 大众点评“口味：/环境：/服务：/性价比：/排队：”栏目后面是“一般、还行、可以、符合预期、有时候需要”等中性词的，不算问题；“性价比：一般”不写 G1。
- 饭点要等位、“有时候需要排队”是正常现象，不写 C4；只有对等位管理不满（没人管、叫号乱、不告知等多久）才写 C4。等菜 20 分钟以内不写 C1。
- 只有低分或情绪、看不出具体问题，写 H2；自称没来过、辱骂、与本店无关写 H1。
- 有具体问题但清单里没有合适的编码，写 H9，描述写清是什么问题（如“鸡肉没熟带血”），不要硬塞进相近的编码。
- 好评里顺带提到的小问题也要写（如“炒饭有点咸”），问题和表扬可以同时有。
- 表扬的“名称”只写被夸的员工称呼或菜名；夸环境、夸服务时名称空着，不要写店名。
- 只写评价里有的内容，不编造。

输出格式（一定要照做）：
- “问题”写成一行文字：编码|菜品|描述，多个问题用；隔开。没有菜品就空着，例如：B1|叉烧|叉烧偏咸；C1||上菜慢
- “表扬”写成一行文字：对象|名称|描述，对象只能是 员工、菜品、服务、环境，多个用；隔开，例如：员工|小王|主动送毯子；菜品|咖喱面包鸡|好吃
- 没有问题或没有表扬，就写空字符串 ""，不要写 null。
- 每条评价都要输出一项，id 原样返回。

只输出 JSON：{{"结果":[{{"id":"评价ID","问题":"B1|叉烧|叉烧偏咸；C1||上菜慢","表扬":"员工|小王|主动送毯子"}}]}}"""


def ensure_tables(con):
    con.executescript("""
    CREATE TABLE IF NOT EXISTS review_ai(review_id TEXT PRIMARY KEY, done_at TEXT, raw TEXT, ai_text TEXT);
    CREATE TABLE IF NOT EXISTS issues(
      id INTEGER PRIMARY KEY AUTOINCREMENT, review_id TEXT, review_date TEXT, store_id TEXT, store TEXT,
      star REAL, code TEXT, category TEXT, dish TEXT, detail TEXT, hq INTEGER);
    CREATE INDEX IF NOT EXISTS ix_issues_date ON issues(review_date);
    CREATE TABLE IF NOT EXISTS praises(
      id INTEGER PRIMARY KEY AUTOINCREMENT, review_id TEXT, review_date TEXT, store_id TEXT, store TEXT,
      star REAL, target TEXT, name TEXT, detail TEXT);
    CREATE INDEX IF NOT EXISTS ix_praises_date ON praises(review_date);
    """)
    if 'ai_text' not in {r[1] for r in con.execute('PRAGMA table_info(review_ai)')}:
        con.execute('ALTER TABLE review_ai ADD COLUMN ai_text TEXT')
    con.commit()


CODE_RX = re.compile(r'(?<![A-Za-z0-9])([A-Ha-h]\d{1,2})(?!\d)')
TARGET_MAP = [('员工', ('员工', '服务员', '店员', '经理', '店长', '小哥', '小姐姐')), ('菜品', ('菜', 'dish', '饮', '甜点', '甜品')),
              ('环境', ('环境', '装修', '氛围', '位置')), ('服务', ('服务',))]


def _pick(d, *keys):
    for k in keys:
        if isinstance(d, dict) and d.get(k) not in (None, ''):
            return d[k]
    return ''


def parse_result(txt):
    """把 AI 的回答解析成 {评价ID: {'issues': [...], 'praises': [...]}}。兼容常见的几种写法。"""
    m = re.search(r'[\[{].*[\]}]', txt, re.S)
    data = json.loads(m.group(0) if m else txt)
    items = data
    if isinstance(data, dict):
        items = next((data[k] for k in ('结果', 'results', 'result', 'data', '评价') if isinstance(data.get(k), list)),
                     None)
        if items is None:
            items = next((v for v in data.values() if isinstance(v, list)), [])
    out = {}
    for x in items or []:
        if not isinstance(x, dict):
            continue
        rid = str(_pick(x, 'id', 'ID', '评价ID', 'review_id'))
        if not rid:
            continue
        probs = []
        qs = _pick(x, '问题', 'issues', 'problems', '问题点') or []
        if isinstance(qs, str):
            qs = [{'编码': (t.split('|') + ['', ''])[0], '菜品': (t.split('|') + ['', ''])[1],
                   '描述': '|'.join(t.split('|')[2:])} for t in re.split(r'[；;\n]+', qs) if t.strip()]
        for q in qs:
            raw = q if isinstance(q, str) else json.dumps(q, ensure_ascii=False)
            code_src = q if isinstance(q, str) else str(_pick(q, '编码', 'code', '问题编码', '类型', '问题') or raw)
            mm = CODE_RX.search(code_src) or CODE_RX.search(raw)
            c = mm.group(1).upper() if mm else ''
            if c not in CODES:
                continue
            dish = '' if isinstance(q, str) else str(_pick(q, '菜品', 'dish', '菜名') or '')
            det = '' if isinstance(q, str) else str(_pick(q, '描述', 'detail', '说明', 'desc') or '')
            probs.append({'code': c, 'dish': dish[:20], 'detail': det[:40]})
        prs = []
        ps = _pick(x, '表扬', 'praises', 'praise', '好评') or []
        if isinstance(ps, str):
            ps = [{'对象': (t.split('|') + ['', ''])[0], '名称': (t.split('|') + ['', ''])[1],
                   '描述': '|'.join(t.split('|')[2:]) or t} for t in re.split(r'[；;\n]+', ps) if t.strip()]
        for p in ps:
            if isinstance(p, str):
                p = {'描述': p}
            tgt = str(_pick(p, '对象', 'target', '类型') or '')
            name = str(_pick(p, '名称', 'name', '对象名称') or '')
            det = str(_pick(p, '描述', 'detail', '内容', '说明') or '')
            if tgt not in ('员工', '菜品', '服务', '环境'):
                tgt = next((t for t, kws in TARGET_MAP if any(k in tgt + name + det for k in kws)), '服务')
            prs.append({'target': tgt, 'name': name[:20], 'detail': det[:40]})
        out[rid] = {'issues': probs, 'praises': prs}
    return out


def _call(items):
    plist = '\n'.join(f'{c} {b}/{s}' for c, (b, s) in CODES.items())
    user = ('请分析下面这些评价，按要求的格式输出 JSON：\n'
            + json.dumps([{'id': str(r['评价ID']), '星级': r.get('星级'), '评价': str(r.get('评价内容') or '')[:600]}
                          for r in items], ensure_ascii=False))
    body = {'model': p1.AI_MODEL, 'temperature': 0.1, 'response_format': {'type': 'json_object'},
            'messages': [{'role': 'system', 'content': PROMPT.format(plist=plist)},
                         {'role': 'user', 'content': user}]}
    last = None
    for attempt in range(3):
        try:
            req = urllib.request.Request(f'{p1.AI_BASE}/chat/completions', data=json.dumps(body).encode(),
                                         headers={'Content-Type': 'application/json',
                                                  'Authorization': f'Bearer {p1.AI_KEY}'})
            with urllib.request.urlopen(req, timeout=120) as r:
                txt = json.loads(r.read().decode())['choices'][0]['message']['content']
            out = parse_result(txt)
            if items and not out:
                raise RuntimeError('AI 回答里没有找到评价结果：' + txt[:200])
            low = [r for r in items if float(r.get('星级') or 5) <= 3.5 and str(r['评价ID']) in out]
            if len(low) >= 3 and not any(out[str(r['评价ID'])]['issues'] for r in low):
                if len(items) > 1 and attempt == 0:          # 一批全空：逐条再试
                    one = {}
                    for r in items:
                        try:
                            o, _ = _call([r])
                            one.update(o)
                        except Exception:
                            pass
                    if any(v['issues'] for v in one.values()):
                        return one, txt
                raise RuntimeError('低分评价一个问题都没认出来，可能是 AI 回答格式不对：' + txt[:300])
            return out, txt
        except Exception as e:
            last = e
            time.sleep(3 * (attempt + 1))
    raise RuntimeError(f'AI 拆分失败：{last}')


def extract_rows(con, rows, day, batch=20):
    """拆分一天的评价。返回 {评价ID: {'issues': [...], 'praises': [...]}}（含以前已拆过的）。"""
    ensure_tables(con)
    done = {r[0] for r in con.execute('SELECT review_id FROM review_ai')}
    todo = [r for r in rows if str(r['评价ID']) not in done and str(r.get('评价内容') or '').strip()]
    now = p1.dt.datetime.now(p1.TZ).isoformat(timespec='seconds')
    nb = (len(todo) + batch - 1) // batch
    if nb > 1:
        p1.log(f'  AI 拆分：{len(todo)} 条评价，分 {nb} 批，每批约半分钟')
    for i in range(0, len(todo), batch):
        part = todo[i:i + batch]
        if nb > 1:
            p1.log(f'  AI 拆分进度 {i // batch + 1}/{nb} 批')
        try:
            res, raw = _call(part)
        except Exception as e:
            p1.log('  ✗ AI 拆分失败（下次运行会补上）：', e)
            continue
        miss = [r for r in part if str(r['评价ID']) not in res]
        for r in miss:                      # 漏掉的单条重试一次
            try:
                one, _ = _call([r])
                res.update(one)
            except Exception:
                pass
        for r in part:
            rid = str(r['评价ID'])
            if rid not in res:
                continue
            x = res[rid]
            for q in x['issues']:
                con.execute('INSERT INTO issues(review_id, review_date, store_id, store, star, code, category, dish, '
                            'detail, hq) VALUES (?,?,?,?,?,?,?,?,?,?)',
                            (rid, day, str(r.get('门店ID') or ''), r['门店'], r.get('星级'), q['code'],
                             category_of(q['code']), q['dish'], q['detail'], int(q['code'] in HQ_CODES)))
            for p in x['praises']:
                con.execute('INSERT INTO praises(review_id, review_date, store_id, store, star, target, name, detail) '
                            'VALUES (?,?,?,?,?,?,?,?)', (rid, day, str(r.get('门店ID') or ''), r['门店'],
                                                       r.get('星级'), p['target'], p['name'], p['detail']))
            con.execute('INSERT OR REPLACE INTO review_ai(review_id, done_at, raw, ai_text) VALUES (?,?,?,?)',
                        (rid, now, json.dumps(x, ensure_ascii=False), raw[:4000]))
        con.commit()
    out = {}
    q = ','.join('?' * len(rows)) or "''"
    ids = [str(r['评价ID']) for r in rows]
    for row in con.execute(f'SELECT review_id, raw FROM review_ai WHERE review_id IN ({q})', ids):
        out[row[0]] = json.loads(row[1])
    p1.log(f'  AI 拆分：{len(todo)} 条新评价，已有结果 {len(out)} 条')
    return out


def codes_of(x):
    return [q['code'] for q in (x or {}).get('issues', [])]


def redo_day(con, day):
    """删除某天的拆分结果并重新拆分。"""
    ensure_tables(con)
    rows = p1.load_day(day)
    if rows is None:
        raise SystemExit(f'没有 {day} 的评价文件')
    ids = [str(r['评价ID']) for r in rows]
    q = ','.join('?' * len(ids))
    for t in ('issues', 'praises', 'review_ai'):
        con.execute(f'DELETE FROM {t} WHERE review_id IN ({q})', ids)
    con.commit()
    extract_rows(con, rows, day)
    n_i = con.execute(f'SELECT COUNT(*) FROM issues WHERE review_id IN ({q})', ids).fetchone()[0]
    n_p = con.execute(f'SELECT COUNT(*) FROM praises WHERE review_id IN ({q})', ids).fetchone()[0]
    print(f'{day}：{len(rows)} 条评价，问题点 {n_i} 个，表扬 {n_p} 个')


if __name__ == '__main__':
    import sys
    if len(sys.argv) < 3 or sys.argv[1] not in ('调试', '重新拆分'):
        print('用法：./analyze.sh 调试 2026-11-18      看 AI 对 5 条评价的原始回答\n'
              '      ./analyze.sh 重新拆分 2026-11-18  删除那天的拆分结果，重新拆分')
        raise SystemExit(0)
    day = p1.rb.resolve_range(sys.argv[2])[0][0].isoformat()
    if sys.argv[1] == '调试':
        rows = [r for r in (p1.load_day(day) or []) if str(r.get('评价内容') or '').strip()]
        rows = sorted(rows, key=lambda r: float(r.get('星级') or 5))[:5]
        print('==== 发给 AI 的评价（每条前 60 字）====')
        for r in rows:
            print(f"  {r['评价ID']} {r.get('星级')}星：{str(r.get('评价内容') or '')[:60]}")
        out, txt = None, ''
        try:
            out, txt = _call(rows)
        except Exception as e:
            print('调用出错：', e)
        print('==== AI 原始回答（前 3000 字）====\n' + (txt or '')[:3000])
        print('==== 程序读出来的结果 ====\n' + json.dumps(out, ensure_ascii=False, indent=1)[:3000])
    else:
        redo_day(p1.db_connect(), day)
