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
FOOD_SAFETY = {'A1', 'A2', 'A3'}

PROMPT = """你是连锁粤菜品牌“大树餐厅”的顾客评价分析员。下面是一批大众点评/美团评价（各种星级都有），请逐条找出：
1. 问题：顾客明确抱怨的每一个问题，从问题清单选编码；一条评价可以有多个问题，没有就空数组。
2. 表扬：顾客明确夸奖的点（被点名的员工、某道菜、服务、环境），没有就空数组。

问题清单（编码 大类/问题）：
{plist}

规则：
- 份量少归 B10，觉得贵/不值归 G1，菜凉归 B11；菜里吃出头发、虫等归 A1，吃后不舒服归 A2，环境里看到虫归 E4。
- 空调太热太冷、通风、异味归 F2；装修、灯光、设施损坏归 F4；团购券、套餐内容归 G2。
- 只有低分或情绪、看不出具体问题，选 H2；自称没来过、辱骂、与本店无关选 H1。
- 好评里顺带提到的小问题也要列出（如“炒饭有点咸”），问题和表扬可以同时存在。
- 菜品写顾客原话里的菜名；员工写顾客原话里的称呼（如“小王”“穿黑衣服的经理”），没有就空。
- 描述不超过 20 个字，只写评价里有的内容，不编造。

只输出 JSON：{{"结果":[{{"id":"评价ID","问题":[{{"编码":"B1","菜品":"蜜汁叉烧","描述":"叉烧偏咸"}}],
"表扬":[{{"对象":"员工","名称":"小王","描述":"主动送毯子"}}]}}]}}，每条评价一项，id 原样返回。对象只能是：员工、菜品、服务、环境。"""


def ensure_tables(con):
    con.executescript("""
    CREATE TABLE IF NOT EXISTS review_ai(review_id TEXT PRIMARY KEY, done_at TEXT, raw TEXT);
    CREATE TABLE IF NOT EXISTS issues(
      id INTEGER PRIMARY KEY AUTOINCREMENT, review_id TEXT, review_date TEXT, store_id TEXT, store TEXT,
      star REAL, code TEXT, category TEXT, dish TEXT, detail TEXT, hq INTEGER);
    CREATE INDEX IF NOT EXISTS ix_issues_date ON issues(review_date);
    CREATE TABLE IF NOT EXISTS praises(
      id INTEGER PRIMARY KEY AUTOINCREMENT, review_id TEXT, review_date TEXT, store_id TEXT, store TEXT,
      star REAL, target TEXT, name TEXT, detail TEXT);
    CREATE INDEX IF NOT EXISTS ix_praises_date ON praises(review_date);
    """)
    con.commit()


def _call(items):
    plist = '\n'.join(f'{c} {b}/{s}' for c, (b, s) in CODES.items())
    user = json.dumps([{'id': str(r['评价ID']), '星级': r.get('星级'), '评价': str(r.get('评价内容') or '')[:600]}
                       for r in items], ensure_ascii=False)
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
            m = re.search(r'\{.*\}', txt, re.S)
            out = {}
            for x in json.loads(m.group(0))['结果']:
                probs = []
                for q in x.get('问题') or []:
                    q = q if isinstance(q, dict) else {'编码': str(q)}
                    c = str(q.get('编码') or '').strip().upper()
                    if c in CODES:
                        probs.append({'code': c, 'dish': str(q.get('菜品') or '')[:20],
                                      'detail': str(q.get('描述') or '')[:40]})
                prs = []
                for p in x.get('表扬') or []:
                    if isinstance(p, dict) and p.get('对象') in ('员工', '菜品', '服务', '环境'):
                        prs.append({'target': p['对象'], 'name': str(p.get('名称') or '')[:20],
                                    'detail': str(p.get('描述') or '')[:40]})
                out[str(x.get('id'))] = {'issues': probs, 'praises': prs}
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
    for i in range(0, len(todo), batch):
        part = todo[i:i + batch]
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
            con.execute('INSERT OR REPLACE INTO review_ai(review_id, done_at, raw) VALUES (?,?,?)',
                        (rid, now, json.dumps(x, ensure_ascii=False)))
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
