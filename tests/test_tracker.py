#!/usr/bin/env python3
"""
第二期执行追踪的完整流程测试（模拟钉钉和通义千问，不连真实服务）。

用法（仓库根目录）：
    pip install openpyxl
    python3 tests/test_tracker.py

覆盖：私聊派发 → 绑定监督群 → 店长回复（文字、补照片、无编号）→ 转监督群 →
品牌部通过 / 退回（第 2 次退回通知区域总）→ 权限 → 截止前提醒 → 逾期逐级升级 → 台账。
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tests'))
from test_phase1 import free_port, make_fixtures  # noqa: E402

DRIVER = r'''
import json, sys
import tracker as t
out = []
def say(label, v): out.append([label, v])
cmds = json.loads(sys.argv[1])
for c in cmds:
    if c[0] == 'msg':
        _, uid, nick, ctype, conv, texts, nimg = c
        say(c[-1] if False else ' '.join(texts) or f'[图片{nimg}]',
            t.handle_message(uid, nick, ctype, conv, texts, image_loader=lambda i: t.DT.download_file(f'img{i}'), n_images=nimg))
    elif c[0] == 'flush':
        t.flush_forwards(force=True)
    elif c[0] == 'tick':
        say('tick', t.tick(force=True))
    elif c[0] == 'overdue':
        con = t.con_(); import datetime as dt
        con.execute('UPDATE cases SET deadline=? WHERE case_id=?', ((t.now() - dt.timedelta(hours=c[2])).isoformat(timespec='minutes'), c[1])); con.commit()
    elif c[0] == 'soon':
        con = t.con_(); import datetime as dt
        con.execute('UPDATE cases SET deadline=? WHERE case_id=?', ((t.now() + dt.timedelta(hours=c[2])).isoformat(timespec='minutes'), c[1])); con.commit()
    elif c[0] == 'since_now':
        con = t.con_(); t.ENV['TRACK_SINCE'] = ''; t.kv_set(con, 'track_since', t.ts())
    elif c[0] == 'case':
        r = t.con_().execute('SELECT * FROM cases WHERE case_id=?', (c[1],)).fetchone()
        say(f'case{c[1]}', dict(r))
print(json.dumps(out, ensure_ascii=False, default=str))
'''


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-track-'))
    for f in ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'ledger.py', 'feedback.py', 'cards.py'):
        shutil.copy(ROOT / 'server' / f, tmp / f)
    (tmp / 'driver.py').write_text(DRIVER, encoding='utf-8')
    make_fixtures(tmp)
    # 名单里给合生汇店补上区域经理、区域总
    from openpyxl import load_workbook
    wb = load_workbook(tmp / 'config' / '门店人员名单.xlsx')
    ws = wb.worksheets[0]
    for r in range(3, 10):
        if ws.cell(r, 4).value == '大树餐厅（合生汇店）':
            ws.cell(r, 11).value, ws.cell(r, 12).value = '周经理', '13811112222'
            ws.cell(r, 13).value, ws.cell(r, 14).value = '吴区总', '13800000000'
    wb.save(tmp / 'config' / '门店人员名单.xlsx')

    port = free_port()
    log = tmp / 'ding.log'
    log.write_text('')
    base = f'http://127.0.0.1:{port}'
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret',
        'DINGTALK_NOTIFY_MOBILES=13800000000', 'DINGTALK_REVIEWER_MOBILES=',
        'DASHSCOPE_API_KEY=sk-test', 'MID_REVIEW_MODE=todo', 'DISPATCH_MODE=test', 'DISPATCH_CHANNEL=private', 'STORE_ROSTER=',
        'QUIET_HOURS=0,0', 'TRACK_SINCE=2000-01-01', '']), encoding='utf-8')
    env = {**os.environ, 'NO_PROXY': '127.0.0.1,localhost', 'no_proxy': '127.0.0.1,localhost',
           'DINGTALK_API_BASE': base, 'DINGTALK_OAPI_BASE': base, 'DASHSCOPE_BASE_URL': f'{base}/compatible-mode/v1'}
    mock = subprocess.Popen([sys.executable, str(ROOT / 'tests' / 'mock_server.py'), str(port), str(tmp), str(log)])
    time.sleep(1)
    fails = []

    def check(cond, msg):
        print(('  ✓ ' if cond else '  ✗ ') + msg)
        if not cond:
            fails.append(msg)

    def drive(*cmds):
        p = subprocess.run([sys.executable, 'driver.py', json.dumps(cmds, ensure_ascii=False)], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=120)
        if p.returncode:
            print(p.stdout[-1500:], p.stderr[-1500:])
        return json.loads(p.stdout.strip().splitlines()[-1])

    def mock_state():
        import urllib.request
        return json.loads(urllib.request.urlopen(f'{base}/state').read())

    try:
        print('== 1. 派发：私聊（测试模式发给管理员）')
        p = subprocess.run([sys.executable, 'phase1.py', '--date', '2026-11-09'], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=300)
        st = mock_state()
        cases = [m for m in st['msgs'] if m.get('title') and '·' in m['title']]
        check(p.returncode == 0 and len(cases) == 6, '6 条差评私聊发出')
        check(all('直接在这里回复' in (m['text'] or '') for m in cases), '每条都带回复说明')
        check(any('测试模式：正式上线后私聊发给' in (m['text'] or '') for m in cases), '测试横幅写明正式上线后发给谁')
        summ = [m for m in st['msgs'] if m.get('title') == '中差评处理汇总']
        check(summ and '执行情况' in summ[-1]['text'], '监督群未绑定时，汇总私聊管理员并含执行情况')

        A, B = 'U_0000', 'U_2222'   # 管理员 / 非品牌部人员
        print('== 2. 绑定监督群、店长回复')
        r = drive(['msg', A, '品牌部', '2', 'CONV1', ['绑定监督群'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#1 已检查蔬菜清洗流程，已致电顾客致歉'], 0],
                  ['msg', A, '李店长', '1', 'p', [], 2],
                  ['msg', A, '李店长', '1', 'p', ['已处理好了'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#999 好了'], 0],
                  ['flush'], ['case', 1])
        check('已把本群设为监督群' in r[0][1], '绑定监督群')
        check(r[1][1].startswith('已收到 #1'), '店长回复 #1 已收到')
        check('照片 2 张' in r[2][1], '随后发的 2 张照片自动归到 #1')
        check('请在开头写上编号' in r[3][1], '多条待办时，没写编号会提示')
        check('没有找到编号 #999' in r[4][1], '编号不存在会提示')
        c1 = r[-1][1]
        check(c1['status'] == '已提交' and len(json.loads(c1['reply_photos'])) == 2, '#1 状态已提交，照片已保存')
        check(all((tmp / 'data' / ph).exists() for ph in json.loads(c1['reply_photos'])), '照片文件存在服务器上')
        g = mock_state().get('group_msgs', [])
        check(sum(1 for m in g if m['conv'] == 'CONV1' and '#1 店长已回复' in (m['text'] or '')) == 1,
              '文字 + 照片合并成一条转到监督群')
        check(sum(1 for m in g if m['key'] == 'sampleImageMsg') == 2, '2 张照片转到监督群')

        print('== 3. 品牌部验收')
        r = drive(['msg', A, '品牌部', '2', 'CONV1', ['#1 通过'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#2 通过'], 0],
                  ['msg', B, '路人', '2', 'CONV1', ['#1 通过'], 0],
                  ['msg', A, '品牌部', '2', 'OTHER', ['#1 通过'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#3 申诉已提交，截图稍后补'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#3 退回'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#3 退回 没有申诉截图'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#3 申诉截图已发'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#3 退回 截图看不清'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['待验收'], 0],
                  ['case', 1], ['case', 3])
        check('已验收通过' in r[0][1], '#1 通过')
        check('还没有提交' in r[1][1], '#2 店长没提交，不能验收')
        check('只有品牌部可以验收' in r[2][1], '非品牌部人员不能验收')
        check(r[3][1] is None, '其他群里的指令不处理')
        check('请写上退回原因' in r[5][1], '退回必须写原因')
        check('已退回' in r[6][1], '#3 第 1 次退回')
        check('第 2 次退回，已通知区域总' in r[8][1], '#3 第 2 次退回通知区域总')
        check(r[10][1]['status'] == '已验收', '#1 状态已验收')
        check(r[11][1]['status'] == '已退回' and r[11][1]['returned_count'] == 2, '#3 已退回、退回 2 次')
        priv = mock_state()['msgs']
        check(any('验收通过' in (m['title'] or '') for m in priv), '通过后私聊通知店长')
        check(any('被退回' in (m['title'] or '') and '退回原因' in (m['text'] or '') for m in priv), '退回后私聊通知店长并写明原因')
        check(any('已退回 2 次' in (m['title'] or '') and '测试模式：正式上线后发给 区域总' in (m['text'] or '') for m in priv),
              '区域总通知（测试模式发给管理员并注明）')

        print('== 4. 截止前提醒与逾期升级')
        r = drive(['soon', 2, 1], ['tick'], ['tick'],
                  ['overdue', 2, 1], ['tick'],
                  ['overdue', 2, 25], ['tick'],
                  ['overdue', 2, 49], ['tick'],
                  ['overdue', 2, 73], ['tick'], ['tick'],
                  ['case', 2])
        ticks = [v for k, v in r if k == 'tick']
        check(ticks[0] >= 1 and ticks[1] == 0, '截止前 1 小时提醒一次，不重复')
        check(ticks[2] >= 1 and ticks[3] >= 1 and ticks[4] >= 1 and ticks[5] >= 1 and ticks[6] == 0, '逾期、24h、48h、72h 各升级一次，不重复')
        r4 = drive(['overdue', 4, 80], ['overdue', 5, 80], ['tick'], ['case', 4])
        check(r4[0][1] == 1 and r4[1][1]['escalation_level'] == 4, '一次逾期很久的：只报最高一级（监督群 1 条），不逐级补发')
        r6 = drive(['since_now'], ['overdue', 6, 30], ['tick'])
        check(r6[0][1] == 0, '“从现在开始追踪”之后，之前派发的旧单不再提醒')
        c2 = r[-1][1]
        check(c2['escalation_level'] == 4 and c2['overdue_count'] == 1, '#2 升级到最高级，逾期计 1 次')
        priv = mock_state()['msgs']
        check(any('还有不到' in (m['text'] or '') for m in priv), '截止前提醒发给店长')
        check(any('测试模式：正式上线后发给 区域经理' in (m['text'] or '') for m in priv), '逾期 24h 通知区域经理')
        g = mock_state()['group_msgs']
        check(any('逾期超过 72 小时' in (m['text'] or '') for m in g), '逾期 72h 列入监督群')

        ledger = (tmp / 'data' / '执行台账.csv').read_text(encoding='utf-8-sig')
        check('店长回复' in ledger.splitlines()[0] and '验收人' in ledger.splitlines()[0], '台账含店长回复、验收列')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not fails else f"{len(fails)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
