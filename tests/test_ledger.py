#!/usr/bin/env python3
"""
门店问题台账、复发和门店绩效测试（模拟钉钉）：
  派发时识别复发（同店同问题同一道菜 30 天内）→ 消息写明第几次 + 抄送区域经理
  → 店长申诉 → 品牌部剔除 / 不剔除 → 台账 Excel → 绩效初版（店长收到扣分）→ 定版锁定后不能再申诉
用法（仓库根目录）：python3 tests/test_ledger.py
"""
import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests'))
from test_phase1 import free_port, make_fixtures  # noqa: E402

FILES = ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'reports.py',
         'kb_gaps.py', 'ledger.py', 'qa_review.py', 'feedback.py', 'cards.py')

DRIVER = r'''
import json, sys
import tracker as t
out = []
for uid, nick, ctype, conv, text in json.loads(sys.argv[1]):
    out.append(t.handle_message(uid, nick, ctype, conv, [text]))
print(json.dumps(out, ensure_ascii=False))
'''


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-ledger-'))
    for f in FILES:
        shutil.copy(ROOT / 'server' / f, tmp / f)
    make_fixtures(tmp)
    shutil.copy(ROOT / 'knowledge' / '知识库.xlsx', tmp / 'config' / '知识库.xlsx')
    (tmp / 'driver.py').write_text(DRIVER, encoding='utf-8')
    from openpyxl import load_workbook
    wb = load_workbook(tmp / 'config' / '门店人员名单.xlsx')
    h = wb['总部人员'] if '总部人员' in wb.sheetnames else wb.create_sheet('总部人员')
    h.append(['品牌总', '周品牌', '13800000000'])
    wb.save(tmp / 'config' / '门店人员名单.xlsx')

    port = free_port()
    base = f'http://127.0.0.1:{port}'
    (tmp / 'ding.log').write_text('')
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret', 'DINGTALK_NOTIFY_MOBILES=13800000000',
        'DINGTALK_REVIEWER_MOBILES=13800000000', 'DASHSCOPE_API_KEY=sk-test', 'DISPATCH_MODE=test',
        'DISPATCH_CHANNEL=private', 'PERF_MIN_REVIEWS=3', '']), encoding='utf-8')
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

    def say(*msgs):
        p = run('driver.py', json.dumps([list(m) for m in msgs], ensure_ascii=False))
        return json.loads(p.stdout.strip().splitlines()[-1])

    state = lambda: json.loads(urllib.request.urlopen(f'{base}/state').read())

    run('-c', 'import phase1, ledger; con = phase1.db_connect(); ledger.ensure(con)')
    con = sqlite3.connect(tmp / 'data' / 'koubei.db')
    con.row_factory = sqlite3.Row
    now = time.strftime('%Y-%m-%dT%H:%M:%S+08:00')
    n = [0]

    def case(store, sid, day, star, content, issues, sent=True, status='待处理', submitted=None, deadline='2026-11-30T23:59',
             returned=0, category='出品'):
        n[0] += 1
        rid = f'R{n[0]}'
        con.execute('INSERT INTO reviews(review_id, platform, store, store_id, city, review_date, review_time, star, content) '
                    'VALUES (?,?,?,?,?,?,?,?,?)', (rid, '点评', store, sid, '北京市', day, day.replace('-', '/') + ' 12:00',
                                                   star, content))
        for code, dish in issues:
            con.execute('INSERT INTO issues(review_id, review_date, store_id, store, star, code, dish, detail) '
                        'VALUES (?,?,?,?,?,?,?,?)', (rid, day, sid, store, star, code, dish, ''))
        cur = con.execute('INSERT INTO cases(review_id, store, platform, star, review_time, content, category, categories, '
                          'severity, summary, actions, evidence, reply_text, appeal, escalate, deadline, status, mode, '
                          'sent_at, sent_to, submitted_at, returned_count, created_at) '
                          'VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,0,0,?,?,?,?,?,?,?,?)',
                          (rid, store, '点评', star, day, content, category, json.dumps([category], ensure_ascii=False), '中',
                           content[:10], json.dumps(['厨师长复核'], ensure_ascii=False), '说明', '抱歉', deadline, status,
                           'test', (day + 'T14:00:00+08:00') if sent else None, '13800000000' if sent else None,
                           submitted, returned, now if not sent else day + 'T09:30:00+08:00'))
        return cur.lastrowid

    S, SID = '大树餐厅（合生汇店）', '1'
    # 11/02 叉烧偏咸（已派发、按时回传、通过）
    c1 = case(S, SID, '2026-11-02', 2, '叉烧太咸了', [('B1', '叉烧')], status='已验收',
              submitted='2026-11-02T18:00', deadline='2026-11-03T14:00')
    con.execute("UPDATE cases SET manager_reply='原因：腌料盐多了 做法：按量化卡重新称盐' WHERE case_id=?", (c1,))
    # 11/10 乳鸽偏咸（同店同编码但不同的菜：不算复发）
    case(S, SID, '2026-11-10', 2, '乳鸽太咸', [('B1', '乳鸽')], status='已提交', submitted='2026-11-10T20:00',
         deadline='2026-11-11T14:00')
    # 11/12 另一家店叉烧偏咸（不同店：不算）
    case('大树餐厅（景枫中心店）', '2', '2026-11-12', 2, '叉烧咸', [('B1', '炭烧蜜汁叉烧')], status='待处理',
         deadline='2026-11-13T14:00')
    # 11/15 合生汇 空调太冷（总部负责：不算门店绩效）
    case(S, SID, '2026-11-15', 2, '空调太冷', [('F2', '')], status='已验收', submitted='2026-11-15T16:00',
         deadline='2026-11-16T14:00', category='设施')
    # 合生汇当月几条好评，用于差评率分母
    for i in range(3):
        n[0] += 1
        con.execute('INSERT INTO reviews(review_id, platform, store, store_id, city, review_date, star, content) VALUES (?,?,?,?,?,?,?,?)',
                    (f'G{i}', '点评', S, SID, '北京市', '2026-11-05', 5, '好吃'))
    # 11/20 合生汇 叉烧又咸了：待发送 → 应识别为第 2 次
    c5 = case(S, SID, '2026-11-20', 2, '蜜汁叉烧还是很咸', [('B1', '蜜汁叉烧')], sent=False)
    con.commit()

    try:
        print('== 1. 派发时识别复发')
        p = run('phase1.py', '--send-queued', '--date', '2026-11-20')
        st = state()
        msg = next((m for m in st['msgs'] if m.get('text') and f'编号 #{c5}' in m['text']), None)
        check(msg is not None and '复发' in msg['text'] and '第 2 次' in msg['text'] and f'#{c1}' in msg['text']
              and '按量化卡重新称盐' in msg['text'], '派发消息写明复发第 2 次、上次单号和上次回传')
        check(msg is not None and '原因：…… 做法：……' in msg['text'], '派发消息提示回传格式（原因、做法、照片）')
        cc = [m for m in st['msgs'] if (m.get('title') or '').startswith('复发抄送')]
        check(len(cc) == 1 and '区域经理' in cc[0]['text'], '复发抄送区域经理（测试模式发管理员并注明）')
        r5 = con.execute('SELECT recur_n, recur_prev, recur_key FROM cases WHERE case_id=?', (c5,)).fetchone()
        check(tuple(r5) == (2, c1, 'B1 偏咸·炭烧蜜汁叉烧'), '复发记入数据库（叉烧、蜜汁叉烧统一成菜单名）')
        code = ("import phase1 as p, ledger as l; con=p.db_connect(); "
                f"g=lambda: l.recurrence(con, con.execute('SELECT * FROM cases WHERE case_id={c5}').fetchone())[0]; "
                "a=g(); p.MODE='pilot'; b=g(); "
                f"con.execute(\"UPDATE cases SET mode='live' WHERE case_id={c1}\"); print('次数', a, b, g()); con.rollback()")
        check('次数 2 1 2' in run('-c', code).stdout, '试点后：测试期的单不算复发，真正发给过门店的才算')

        # 派发时间按评价日期放回 11 月，测试结果不随运行日期变化
        con.execute("UPDATE cases SET sent_at='2026-11-20T14:00:00+08:00' WHERE case_id=?", (c5,))
        con.commit()
        print('== 2. 店长申诉、品牌部处理')
        U, G = 'U_0000', 'cidSUP'
        rep = say((U, '管理员', '2', G, '绑定监督群'),
                  (U, '李店长', '1', 'c1', f'#{c5} 绩效申诉'),
                  (U, '李店长', '1', 'c1', f'#{c5} 绩效申诉 这位顾客去的是隔壁商场的店'),
                  (U, '品牌部', '2', G, f'#{c5} 剔除'),
                  (U, '品牌部', '2', G, f'#{c5} 剔除 顾客描述的装修不是本店'))
        check('请写上申诉原因' in rep[1] and '已转给品牌部' in rep[2], '申诉要写原因，提交后转品牌部')
        check('请写上原因' in rep[3] and '已剔除' in rep[4], '品牌部剔除要写原因')
        r = con.execute('SELECT perf_excluded, perf_appeal, status FROM cases WHERE case_id=?', (c5,)).fetchone()
        check(tuple(r) == (1, '已剔除', '待处理'), '剔除只影响绩效，不改处理状态')
        st = state()
        check(any('门店对绩效扣分提出申诉' in (m.get('text') or '') for m in st.get('group_msgs', []) + st['msgs']),
              '申诉转到监督群')
        check(any('申诉结果' in (m.get('title') or '') and '已剔除' in m['text'] for m in st['msgs']), '店长收到申诉结果')
        rep = say((U, '品牌部', '2', G, f'#{c5} 不剔除 复核后确认是本店'))
        check('申诉已驳回' in rep[0] and con.execute('SELECT perf_excluded FROM cases WHERE case_id=?', (c5,)).fetchone()[0] == 0,
              '可以改为不剔除')

        rep = say((U, '李店长', '1', 'c1', f'#{c5} 标准有误 K176 门店没有糖度计'),
                  (U, '品牌部', '2', G, f'#{c5} 标准有误 K168 写得太笼统'))
        check(rep[0].startswith('已记下') and rep[1].startswith('已记下'), '店长私聊、品牌部群里都能反馈“标准有误”')
        check(con.execute('SELECT COUNT(*) FROM kb_feedback').fetchone()[0] == 2, '反馈记入数据库')
        check(any('引用的标准有误' in (m.get('text') or '') for m in state().get('group_msgs', []) + state()['msgs']),
              '店长的反馈转到监督群')

        print('== 3. 门店问题台账')
        p = run('reports.py', '门店问题台账')
        xs = list((tmp / 'data' / 'reports').glob('门店问题台账_*.xlsx'))
        check(p.returncode == 0 and len(xs) == 1, '生成台账 Excel')
        wb = load_workbook(xs[0], read_only=True)
        check(wb.sheetnames == ['明细', '门店汇总', '复发清单', '说明'], '四张表：明细、门店汇总、复发清单、说明')
        rows = list(wb['明细'].iter_rows(values_only=True))
        head = rows[0]
        byid = {r[0]: dict(zip(head, r)) for r in rows[1:]}
        check(byid[c5]['复发'] == '第 2 次' and byid[c5]['上一单'] == c1, '明细：复发第 2 次、上一单')
        check(byid[c1]['结果'] == '通过' and byid[c1]['按时'] == '是' and '称盐' in byid[c1]['回传内容'], '明细：回传、按时、结果')
        check(not any(byid[k]['复发'] for k in byid if k != c5), '不同菜、不同店不算复发')
        check(any(r['归属'] == '总部' for r in byid.values()), '空调问题归总部')
        chain = list(wb['复发清单'].iter_rows(values_only=True))[1:]
        check([r[3] for r in chain] == [c1, c5], '复发清单把历次单排在一起')
        st = state()
        check(any(m.get('title') == '门店问题台账' for m in st['msgs']) and any((m.get('file') or '').startswith('门店问题台账') for m in st['msgs']),
              '台账摘要和 Excel 发出')

        print('== 3b. 派发质检表')
        p = run('reports.py', '派发质检', '--week', '2026-11-16')
        f = tmp / 'data' / 'reports' / '派发质检_11-16_11-22.xlsx'
        check(p.returncode == 0 and f.exists(), '生成派发质检表')
        wq = load_workbook(f, read_only=True)
        check(wq.sheetnames == ['概况', '逐条审核'], '两张表：概况、逐条审核')
        qrows = list(wq['逐条审核'].iter_rows(values_only=True))
        qh = qrows[0]
        q5 = next(dict(zip(qh, r)) for r in qrows[1:] if r[0] == c5)
        check('蜜汁叉烧还是很咸' in q5['顾客原话（全文）'] and q5['复发'] == '第 2 次', '逐条：原话全文、复发')
        check('整改没有引用任何标准' in (q5['系统提醒（建议重点看）'] or ''), '系统提醒：整改没引用标准')
        check(any((m.get('file') or '').startswith('派发质检') for m in state()['msgs']), '质检表发给管理员')

        before = con.execute('SELECT category, actions, sent_at FROM cases WHERE case_id=?', (c5,)).fetchone()
        nmsg = len(state()['msgs'])
        p = run('reports.py', '派发质检', '--from', '2026-11-16', '--to', '2026-11-22', '--rerun', '--print')
        f = tmp / 'data' / 'reports' / '复跑对比_11-16_11-22.xlsx'
        check(p.returncode == 0 and f.exists(), '复跑对比表生成（按日期范围）')
        wr = load_workbook(f, read_only=True)
        rr = list(wr['新旧对比'].iter_rows(values_only=True))
        check(wr.sheetnames == ['概况', '新旧对比'] and any(r[0] == c5 for r in rr[1:]) and rr[0][5:7] == ('原：类型', '新：类型'),
              '复跑表：概况 + 新旧对比，每单一行')
        check(tuple(con.execute('SELECT category, actions, sent_at FROM cases WHERE case_id=?', (c5,)).fetchone()) == tuple(before)
              and len(state()['msgs']) == nmsg, '复跑不改原记录、不发消息')

        print('== 4. 门店绩效初版 → 定版')
        p = run('reports.py', '门店绩效', '--month', '2026-11')
        f = tmp / 'data' / 'reports' / '门店绩效_2026-11_初版.xlsx'
        check(p.returncode == 0 and f.exists(), '生成绩效初版')
        wb = load_workbook(f, read_only=True)
        rows = list(wb['绩效汇总'].iter_rows(values_only=True))
        hd = rows[0]
        rec = {r[1]: dict(zip(hd, r)) for r in rows[1:]}
        hs = next(v for k, v in rec.items() if '合生汇' in k)
        check(hs['复发'] == 1 and hs['派单'] == 3, '合生汇：3 单（空调不算），复发 1 次')
        check(hs['门店责任差评'] == 3 and hs['差评率'] == '42.9%', '差评率 = 门店责任差评 3 ÷ 当月评价 7（空调那条不算）')
        det = list(wb['扣分明细'].iter_rows(values_only=True))[1:]
        check(any(d[1] == c5 and d[3].startswith('复发') for d in det), '扣分明细能对到单号')
        st = state()
        check(any(m.get('title') == '本店口碑绩效（示例）' and '申诉' in m['text'] for m in st['msgs']),
              '店长收到本店绩效和申诉方式（测试模式发示例）')
        p = run('reports.py', '门店绩效', '--month', '2026-11', '--final')
        check((tmp / 'data' / 'reports' / '门店绩效_2026-11_定版.xlsx').exists(), '定版生成')
        rep = say((U, '李店长', '1', 'c1', f'#{c5} 绩效申诉 再申诉一次'), (U, '品牌部', '2', G, f'#{c5} 剔除 补剔除'))
        check('已经定版' in rep[0] and '已经定版' in rep[1], '定版后不能再申诉或剔除')
    finally:
        mock.terminate()
    print(('全部通过' if not fails else f'{len(fails)} 项失败') + f'（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
