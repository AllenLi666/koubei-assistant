#!/usr/bin/env python3
"""
第三期新流程测试（模拟钉钉和 AI）：
  早上 --queue：AI 拆分 → 食品安全立即发（含 4.5 星吃坏肚子）+ 知会 → 其余中差评排队 → 好评小问题不发 → 累计升级
  下午 --send-queued：发排队的待办（出品发厨师长）→ 每日汇总（新格式）
  周报：门店 / 运营总 / 创始人；同名门店按美团 ID 分开
用法（仓库根目录）：python3 tests/test_flow.py
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests'))
from test_phase1 import free_port, make_fixtures  # noqa: E402

FILES = ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'reports.py', 'kb_gaps.py', 'ledger.py', 'qa_review.py', 'feedback.py', 'cards.py')


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-flow-'))
    for f in FILES:
        shutil.copy(ROOT / 'server' / f, tmp / f)
    make_fixtures(tmp)
    day = tmp / 'data' / '点评美团评价_2026-11-09.json'
    d = json.loads(day.read_text(encoding='utf-8'))

    def add(i, store, star, content, city='上海市', sid=None):
        d['评价'].append({'评价ID': 2000 + i, '平台': '点评', '门店ID': sid or 500 + i, '门店': store, '城市': city,
                         '评价时间': f'2026/11/09 18:{i:02d}', '时间戳': i, '星级': star, '口味': '', '环境': '',
                         '服务': '', '性价比': '', '来源': '', '团购': '', '回头客': False, '已回复': False,
                         '商家回复': '', '图片数': 0, '视频数': 0, '差评标签': '', '评价内容': content})
    add(1, '大树餐厅（环球港店）', 4.5, '环境不错，但吃完回家拉肚子', sid=901)
    add(2, '大树餐厅（合生汇店）', 5, '服务员小王很热情，咖喱面包鸡好吃', sid=902)          # 上海合生汇（和北京同名）
    add(3, '大树餐厅（合生汇店）', 4, '叉烧有点甜，排队有点久', sid=902)
    add(4, '大树餐厅（合生汇店）', 4.5, '叉烧太甜了，其他都好', sid=902)
    add(5, '大树餐厅（合生汇店）', 2, '叉烧好甜，态度也一般', sid=902)
    add(6, '大树餐厅（合生汇店）', 2, '炒饭偏咸，不好吃', city='北京市', sid=101)
    for r in d['评价']:                                                                  # 原有北京合生汇用 ID 1/7
        if r['门店'] == '大树餐厅（合生汇店）' and r['城市'] == '北京市':
            r['门店ID'] = 101
    day.write_text(json.dumps(d, ensure_ascii=False), encoding='utf-8')
    # 名单：北京合生汇有厨师长；总部人员表
    from openpyxl import load_workbook
    wb = load_workbook(tmp / 'config' / '门店人员名单.xlsx')
    ws = wb.worksheets[0]
    for r in range(3, 10):
        if ws.cell(r, 4).value == '大树餐厅（合生汇店）':
            ws.cell(r, 3).value, ws.cell(r, 7).value, ws.cell(r, 8).value = '北京', '李厨', '13811112222'
            ws.cell(r, 11).value, ws.cell(r, 12).value = '吴区总', '13800000000'
            ws.cell(r, 16).value = '101'
    h = wb['总部人员']
    for r in range(2, h.max_row + 1):
        if h.cell(r, 1).value == '行政总厨':
            h.cell(r, 2).value, h.cell(r, 3).value = '陈总厨', '13811112222'
    wb.save(tmp / 'config' / '门店人员名单.xlsx')

    port = free_port()
    base = f'http://127.0.0.1:{port}'
    (tmp / 'ding.log').write_text('')
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret', 'DINGTALK_NOTIFY_MOBILES=13800000000',
        'DASHSCOPE_API_KEY=sk-test', 'DISPATCH_MODE=test', 'DISPATCH_CHANNEL=private', 'STORE_ROSTER=',
        'ESC_STORE_MONTH=3', '']), encoding='utf-8')
    env = {**os.environ, 'NO_PROXY': '127.0.0.1', 'no_proxy': '127.0.0.1', 'DINGTALK_API_BASE': base,
           'DINGTALK_OAPI_BASE': base, 'DASHSCOPE_BASE_URL': f'{base}/compatible-mode/v1'}
    mock = subprocess.Popen([sys.executable, str(ROOT / 'tests' / 'mock_server.py'), str(port), str(tmp),
                             str(tmp / 'ding.log')])
    time.sleep(1)
    fails = []

    def check(c, m):
        print(('  ✓ ' if c else '  ✗ ') + m)
        if not c:
            fails.append(m)

    def run(*args):
        p = subprocess.run([sys.executable, *args], cwd=tmp, env=env, capture_output=True, text=True, timeout=300)
        if p.returncode:
            print(p.stdout[-2000:], p.stderr[-2000:])
        return p

    state = lambda: json.loads(urllib.request.urlopen(f'{base}/state').read())
    msgs = lambda: [m for m in state()['msgs'] if m.get('text')]

    import sqlite3
    db = lambda: sqlite3.connect(tmp / 'data' / 'koubei.db')
    try:
        print('== 1. 早上：分析 + 食品安全立即发 + 其余排队')
        p = run('phase1.py', '--date', '2026-11-09', '--queue')
        st = state()
        check(p.returncode == 0 and st.get('extract_calls', 0) >= 1, 'AI 拆分被调用（所有星级）')
        con = db()
        n_iss = con.execute('SELECT COUNT(*) FROM issues').fetchone()[0]
        n_pr = con.execute('SELECT COUNT(*) FROM praises').fetchone()[0]
        check(n_iss >= 8 and n_pr >= 1, f'问题点 {n_iss} 条、表扬 {n_pr} 条已入库（非法编码已丢弃）')
        check(con.execute("SELECT COUNT(*) FROM issues WHERE code='ZZ'").fetchone()[0] == 0, '非法编码不入库')
        sent = con.execute('SELECT store, star, category FROM cases WHERE sent_at IS NOT NULL').fetchall()
        check(sorted(s[1] for s in sent) == [0.5, 4.5] and all(s[2] == '食品安全' for s in sent),
              '只立即发了食品安全 2 条（0.5 星有虫、4.5 星拉肚子）')
        queued = con.execute("SELECT COUNT(*) FROM cases WHERE sent_at IS NULL AND status='待处理'").fetchone()[0]
        check(queued == 6, f'其余 3.5 星及以下 6 条排队到下午（实际 {queued}）')
        check(con.execute("SELECT COUNT(*) FROM cases c JOIN reviews r ON r.review_id=c.review_id "
                          "WHERE r.star BETWEEN 4 AND 4.5 AND c.category != '食品安全'").fetchone()[0] == 0,
              '4–4.5 星小问题没有生成待办（进周报）')
        m = msgs()
        notice = [x for x in m if '食品安全知会' in (x['title'] or '')]
        check(any('正式上线后发给 行政总厨 陈总厨' in x['text'] for x in notice), '吃坏肚子：知会行政总厨、研发（测试模式发管理员）')
        check(len(notice) == 1, '异物不知会行政总厨、研发（只有吃坏肚子那条知会）')
        up = [x for x in m if '差评上报' in (x['title'] or '')]
        check(len(up) == 2 and all('区域经理' in x['text'] and '区域总' in x['text'] for x in up), '食品安全 2 条都上报区域经理、区域总')
        check(not any(x['title'] == '中差评处理汇总' for x in m), '早上不发汇总')
        esc = [x for x in m if x['title'] == '累计升级提醒']
        check(esc and '叉烧' in esc[0]['text'] and '行政总厨' in esc[0]['text'], '上海合生汇叉烧偏甜 3 条 → 行政总厨（合并成一条）')
        check(esc and '上海·大树餐厅（合生汇店）' in esc[0]['text'], '升级消息里同名门店带城市区分')

        print('== 2. 再跑一次早上：不重复')
        n_before = len(msgs())
        run('phase1.py', '--date', '2026-11-09', '--queue')
        check(len(msgs()) == n_before, '重复运行不重复发食品安全、不重复升级')
        check(db().execute('SELECT COUNT(*) FROM issues').fetchone()[0] == n_iss, '已拆分的评价不重复调用 AI')

        con = db()     # 模拟升级前旧规则单条发出的 4 星“无需处理”以外的旧单
        rid = con.execute("SELECT review_id FROM reviews WHERE star=4 AND content LIKE '%环境很好%'").fetchone()[0]
        con.execute("INSERT INTO cases(review_id, store, star, category, status, sent_at, created_at) VALUES "
                    "(?, '大树餐厅（静安大悦城店）', 4, '出品', '待处理', '2026-11-10T09:30:00', '2026-11-10T09:30:00')", (rid,))
        con.commit()
        print('== 3. 下午：发排队的待办 + 汇总')
        p = run('phase1.py', '--date', '2026-11-09', '--send-queued')
        con = db()
        check(con.execute("SELECT COUNT(*) FROM cases WHERE sent_at IS NULL AND status='待处理'").fetchone()[0] == 0,
              '排队的全部发出')
        m = msgs()
        summ = [x for x in m if x['title'] == '中差评处理汇总']
        t = summ[-1]['text'] if summ else ''
        check('进周报' in t and '核对' in t and '已发待办' in t, '汇总新格式：已发待办、进周报、核对')
        zc = int(t.split('中差评：')[1].split('条')[0]) if '中差评：' in t else -1
        yf = int(t.split('已发待办：')[1].split('条')[0]) if '已发待办：' in t else -1
        check(0 <= yf <= zc, f'已发待办（{yf}）不超过中差评（{zc}）')
        check('按旧规则单条发出' in t, '旧规则发出的单另行说明')
        zb = int(t.split('进周报：')[1].split('条')[0]) if '进周报：' in t else -1
        check(zb == 3, f'进周报 3 条（4–4.5 星有问题且没单条发过的；实际 {zb}）')
        tot = int(t.split('总评价：')[1].split('条')[0]) if '总评价：' in t else -1
        check(tot == 14, f'总评价 14 条（实际 {tot}）')
        cases = [x for x in m if '【差评待处理】' in (x['text'] or '')]
        bj = [x for x in cases if '北京·' in x['text'] and '出品' in x['title']]
        check(bj and all('厨师长 李厨' in x['text'] for x in bj), '出品类发给厨师长（名单有厨师长时）')
        code = ("import phase1 as p; i={'manager':'店','manager_mobile':'1','chef':'厨','chef_mobile':'2'}; "
                "f=lambda c: ','.join(r[2] for r in p.recipients(i, c)); "
                "print('收件', f(['出品','出品']), f(['出品','服务']), f(['服务','服务']))")
        out = subprocess.run([sys.executable, '-c', code], cwd=tmp, env=env, capture_output=True, text=True).stdout
        check('收件 2 1,2 1' in out, '试点/正式模式：只有出品问题时只发厨师长（类型重复传入也对），混合问题两人都发')
        sh = [x for x in cases if '上海·大树餐厅（合生汇店）' in x['text']]
        check(sh and all('李厨' not in x['text'] and '不在人员名单' in x['text'] for x in sh),
              '上海合生汇不会按名字错认成北京合生汇的人')

        print('== 4. 周报')
        p = run('reports.py', '全部', '--week', '2026-11-09')
        check(p.returncode == 0, '周报生成成功')
        m = msgs()
        ops = [x for x in m if x['title'] == '门店口碑周报（运营）']
        fnd = [x for x in m if x['title'] == '创始人周报']
        sto = [x for x in m if x['title'] == '门店周报（示例）']
        check(ops and '门店排行' in ops[-1]['text'] and '营运监控指标' in ops[-1]['text'] and '核对' in ops[-1]['text'],
              '运营总周报：统计 + 门店排行 + 营运指标')
        check(ops and '正式上线后发给' in ops[-1]['text'] and '品牌部' in ops[-1]['text'], '运营总周报发运营总和品牌部')
        check(ops and '北京·合生汇店' in ops[-1]['text'] and '上海·合生汇店' in ops[-1]['text'], '同名门店按美团 ID 分开排行')
        check(fnd and '决策建议' in fnd[-1]['text'] and '食品安全' in fnd[-1]['text'] and '品牌部' in fnd[-1]['text'],
              '创始人周报：决策建议 + 食安风险，发创始人、合伙人、品牌部')
        check(sto and '顾客表扬' in sto[-1]['text'] or (sto and '本周最该改' in sto[-1]['text']), '门店周报：表扬 / 最该改的')
        check(len(list((tmp / 'data' / 'reports').glob('*.md'))) == 3, '三份周报已保存到 data/reports')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not fails else f"{len(fails)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
