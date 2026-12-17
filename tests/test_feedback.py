#!/usr/bin/env python3
"""
门店执行反馈 + 钉钉互动卡片的流程测试（模拟钉钉和通义千问，不连真实服务）。

用法（仓库根目录）：python3 tests/test_feedback.py

覆盖：派单用卡片发 → 点“执行有困难”后发一句话成为反馈（来货问题 → 运营总）→ 卡片进度更新 →
品牌部“#1 延期 2天” → 文字“#2 反馈 …”（缺工具）→ “#2 改为 …” → “F编号 回复” → 点“处理完了”提交 →
点“标准有误” → 反馈 3 天未回复提醒 → 门店反馈清单 → 卡片模板有误时改发普通消息。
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
from test_tracker import DRIVER as BASE_DRIVER    # noqa: E402

DRIVER = BASE_DRIVER.replace("""    elif c[0] == 'case':""", """    elif c[0] == 'click':
        con = t.con_()
        otid = con.execute('SELECT out_track_id FROM card_instances WHERE case_id=? LIMIT 1', (c[2],)).fetchone()[0]
        data = {'outTrackId': otid, 'userId': c[1], 'content': json.dumps({'cardPrivateData': {'actionIds': [c[3]], 'params': {}}})}
        o, u, a = t.cards.parse_callback(data)
        say('click', t.handle_card_action(u, o, a))
    elif c[0] == 'fb_age':
        con = t.con_(); import datetime as dt
        con.execute('UPDATE store_feedback SET created_at=?', ((t.now() - dt.timedelta(days=c[1])).isoformat(timespec='seconds'),)); con.commit()
    elif c[0] == 'fbs':
        con = t.con_()
        say('fbs', [dict(r) for r in con.execute('SELECT * FROM store_feedback ORDER BY id')])
    elif c[0] == 'case':""")
FILES = ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'reports.py',
         'kb_gaps.py', 'ledger.py', 'qa_review.py', 'feedback.py', 'cards.py')


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-fb-'))
    for f in FILES:
        shutil.copy(ROOT / 'server' / f, tmp / f)
    (tmp / 'driver.py').write_text(DRIVER, encoding='utf-8')
    make_fixtures(tmp)
    port = free_port()
    log = tmp / 'ding.log'
    log.write_text('')
    base = f'http://127.0.0.1:{port}'
    envfile = '\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret',
        'DINGTALK_NOTIFY_MOBILES=13800000000', 'DINGTALK_REVIEWER_MOBILES=',
        'DASHSCOPE_API_KEY=sk-test', 'MID_REVIEW_MODE=todo', 'DISPATCH_MODE=test', 'DISPATCH_CHANNEL=private',
        'STORE_ROSTER=', 'QUIET_HOURS=0,0', 'TRACK_SINCE=2000-01-01', 'CARD_TEMPLATE_ID=tpl.schema', ''])
    (tmp / '.env').write_text(envfile, encoding='utf-8')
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

    def state():
        import urllib.request
        return json.loads(urllib.request.urlopen(f'{base}/state').read())

    A = 'U_0000'
    try:
        print('== 1. 派单用卡片发')
        p = subprocess.run([sys.executable, 'phase1.py', '--date', '2026-11-09'], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=300)
        st = state()
        cards = st.get('cards', [])
        check(p.returncode == 0 and len(cards) == 6, '6 条差评都用卡片发出')
        c0 = cards[0]
        pm = c0['cardData']['cardParamMap']
        check(c0['cardTemplateId'] == 'tpl.schema' and c0['openSpaceId'] == f'dtv1.card//im_robot.{A}' and c0['userId'] == A
              and c0['callbackType'] == 'STREAM' and c0['imRobotOpenDeliverModel']['spaceType'] == 'IM_ROBOT',
              '卡片私聊发给管理员（测试模式），回调走 Stream')
        check(all(isinstance(v, str) for v in pm.values()) and pm['status'].startswith('⏳ 待处理')
              and '执行有困难' in pm['content'] and '直接在这里回复' not in pm['content'], '卡片变量：正文、进度、按钮说明')
        check(not [m for m in st['msgs'] if m.get('title') and '·' in m['title']], '开了卡片就不再发普通派单消息')

        print('== 2. 点“执行有困难”，发一句话成为反馈')
        r = drive(['msg', A, '品牌部', '2', 'CONV1', ['绑定监督群'], 0],
                  ['click', A, 1, 'hard'],
                  ['msg', A, '李店长', '1', 'p', ['这批牛腩本身就柴，换了几块都一样'], 0],
                  ['fbs'], ['case', 1])
        check('遇到什么困难' in r[1][1], '点按钮后私聊提示店长发一句话')
        check('已收到反馈 F1（来货问题），已转运营总' in r[2][1] and '截止时间不变' in r[2][1], '这句话成为反馈 F1，分类来货问题，转运营总')
        f1 = r[3][1][0]
        check(f1['case_id'] == 1 and f1['owner'] == '运营总' and f1['status'] == '待回复', '反馈已记录')
        check(r[4][1]['status'] == '待处理', '提了反馈，单子状态不变')
        st = state()
        check(any('门店反馈 F1' in (m['text'] or '') and '#1 延期 3天' in (m['text'] or '') for m in st['group_msgs']),
              '监督群收到反馈和回复方法')
        check(any(m.get('title') == '门店反馈 F1' and '测试模式：正式上线后发给 运营总' in (m['text'] or '') for m in st['msgs']),
              '运营总收到反馈（测试模式发给管理员并注明）')
        ups = [u for u in st.get('card_updates', []) if '已反馈 F1' in u['cardData']['cardParamMap'].get('status', '')]
        check(ups and ups[-1]['cardUpdateOptions']['updateCardDataByKey'], '卡片进度更新为“已反馈 F1”')

        print('== 3. 品牌部 / 运营总回复')
        r = drive(['case', 1],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#1 延期 2天 先找供应商换货'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#2 反馈 店里没有电子秤'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#2 改为 先用量勺控制份量，回传出餐照片'], 0],
                  ['msg', A, '李店长', '1', 'p', ['#3 反馈 量化卡的克数不合理'], 0],
                  ['msg', A, '运营总', '1', 'p', ['F3 回复 下周品牌部会改量化卡，这次先照做'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['#1 延期 很久'], 0],
                  ['msg', A, '品牌部', '2', 'CONV1', ['待回复反馈'], 0],
                  ['fbs'], ['case', 1], ['case', 2])
        before = r[0][1]['deadline']
        check('#1 已延期' in r[1][1] and r[9][1]['deadline'] > before, '“#1 延期 2天”：截止时间往后推')
        check('缺工具或人手' in r[2][1] and '已转运营总' in r[2][1], '“#2 反馈 店里没有电子秤”：缺工具或人手 → 运营总')
        check('#2 已改要求' in r[3][1] and '（已调整）先用量勺' in r[10][1]['actions'], '“#2 改为 ……”：整改要求换掉')
        check('方法或标准不对' in r[4][1] and '已转品牌部' in r[4][1], '“#3 反馈 量化卡克数不合理” → 品牌部')
        check('#3 已回复' in r[5][1], '运营总私聊“F3 回复 ……”')
        check('请写清延期多久' in r[6][1], '延期写不清会提示')
        check('目前没有待回复' in r[7][1], '全部回复后没有待回复反馈')
        fbs = r[8][1]
        check([f['decision'] for f in fbs] == ['延期', '改要求', '回复'] and all(f['status'] == '已回复' for f in fbs),
              '三条反馈都已回复，记下处理决定')
        msgs = state()['msgs']
        check(any(m.get('title') == '#1 延期' and '截止时间延到' in (m['text'] or '') and '先找供应商换货' in (m['text'] or '')
                  for m in msgs), '店长收到延期通知（含原因）')
        check(any(m.get('title') == '#3 回复' and '下周品牌部会改量化卡' in (m['text'] or '') for m in msgs), '店长收到回复')
        ups = state()['card_updates']
        check(any('延期' in u['cardData']['cardParamMap']['status'] for u in ups), '卡片显示回复结果')

        print('== 4. 点“处理完了”提交、点“标准有误”')
        r = drive(['click', A, 4, 'done'],
                  ['msg', A, '李店长', '1', 'p', ['已按标准重新培训，已致电顾客'], 0],
                  ['msg', A, '李店长', '1', 'p', [], 1],
                  ['click', A, 5, 'wrong'],
                  ['msg', A, '李店长', '1', 'p', ['K001 门店没有这个工具'], 0],
                  ['flush'], ['case', 4])
        check('请直接发一句执行情况' in r[0][1], '点“处理完了”提示发执行情况和照片')
        check(r[1][1].startswith('已收到 #4') and '照片 1 张' in r[2][1], '没写编号的话和照片都归到 #4')
        check(r[5][1]['status'] == '已提交', '#4 已提交')
        check('哪条标准不对' in r[3][1] and r[4][1].startswith('已记下'), '点“标准有误”后发一句话，记为标准有误')
        check(any('已提交，等待品牌部验收' in u['cardData']['cardParamMap']['status'] for u in state()['card_updates']),
              '提交后卡片显示“已提交”')

        print('== 5. 反馈 3 天没人回复：提醒；周一门店反馈清单')
        r = drive(['msg', A, '李店长', '1', 'p', ['#6 反馈 高峰期人手不够'], 0], ['fb_age', 4], ['tick'], ['tick'])
        st = state()
        rem = [m for m in st['group_msgs'] + st['msgs'] if '门店反馈超过 3 天未回复' in (m.get('text') or '')]
        check(r[1][1] >= 1 and len(rem) == 2, '超过 3 天提醒一次（监督群 + 运营总），当天不重复')
        check(any('门店反馈超过 3 天未回复' in (m['text'] or '') for m in st['group_msgs']), '监督群收到提醒')
        p = subprocess.run([sys.executable, 'reports.py', '门店反馈清单', '--print'], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=60)
        check('还没回复 1 条' in p.stdout and '缺工具或人手' in p.stdout, '门店反馈清单：列出未回复的')
        check(list((tmp / 'data' / 'reports').glob('门店反馈清单_*.xlsx')), '门店反馈清单 Excel 已生成')

        print('== 6. 回调格式、卡片失败改发普通消息')
        p = subprocess.run([sys.executable, 'tracker.py', '测试卡片', '2'], cwd=tmp, env=env, capture_output=True, text=True,
                           timeout=60)
        last = state()['cards'][-1]
        check('已把 #2 的卡片发给管理员' in p.stdout and '测试卡片' in last['cardData']['cardParamMap']['content'],
              '“测试卡片 2”：把一单用卡片发给管理员')
        sys.path.insert(0, str(tmp))
        os.chdir(tmp)
        import cards as cm
        check(cm.parse_callback({'outTrackId': 'kb3-a', 'userId': 'U1', 'content': '{"cardPrivateData":{"actionIds":["hard"]}}'})
              == ('kb3-a', 'U1', 'hard'), '认出标准回调格式')
        check(cm.parse_callback({'outTrackId': 'kb3-a', 'userId': 'U1', 'content': {'value': {'action': '执行有困难'}}})[2] == 'hard',
              '按钮 ID 写成中文也认')
        (tmp / '.env').write_text(envfile.replace('tpl.schema', 'bad.schema'), encoding='utf-8')
        n0 = len(state().get('cards', []))
        p = subprocess.run([sys.executable, 'phase1.py', '--date', '2026-11-09', '--resend', '--no-notify'], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=300)
        st = state()
        check('卡片发送失败，改发普通消息' in p.stdout + p.stderr and len(st.get('cards', [])) == n0
              and [m for m in st['msgs'] if m.get('title') and '·' in m['title']], '模板有误：改发普通消息，派单不受影响')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not fails else f"{len(fails)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
