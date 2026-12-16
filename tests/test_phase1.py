#!/usr/bin/env python3
"""
用模拟的通义千问、钉钉接口，在本机跑一遍第一期流程（不会连真实服务）。

用法（在仓库根目录）：
    pip install playwright openpyxl
    python3 tests/test_phase1.py

覆盖：AI 分类、3.5 星以下兜底、4–4.5 星无需处理、去重、发送上限与补发、
城市前缀、汇总数字对账、测试模式不 @、正式模式按名单 @ 店长、名单外门店 @ 管理员。
"""
import json
import os
import shutil
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def free_port():
    s = socket.socket()
    s.bind(('127.0.0.1', 0))
    p = s.getsockname()[1]
    s.close()
    return p


def make_fixtures(tmp: Path):
    (tmp / 'data').mkdir()
    (tmp / 'config').mkdir()
    rows = []

    def r(i, store, star, content, plat='点评', replied=False, city='北京市'):
        rows.append({'评价ID': 1000 + i, '平台': plat, '门店ID': i, '门店': store, '城市': city,
                     '评价时间': f'2026/11/09 12:{i:02d}', '时间戳': i, '星级': star, '口味': '3', '环境': '4',
                     '服务': '3', '性价比': '', '来源': '点评-普通评价', '团购': '', '回头客': False,
                     '已回复': replied, '商家回复': '', '图片数': 0, '视频数': 0, '差评标签': '', '评价内容': content})
    r(1, '大树餐厅（合生汇店）', 0.5, '菜里有小虫，太恶心了')
    r(2, '大树餐厅（景枫中心店）', 2, '入座后餐具很脏，叫服务员半天没人理', city='南京市')
    r(3, '大树餐厅（朝阳大悦城店）', 1, '')
    r(4, '大树餐厅（世纪汇店）', 1.5, '我都没去过，就是垃圾店', replied=True, city='上海市')
    r(5, '大树餐厅（静安大悦城店）', 4.5, '炒饭偏咸，其他都很好', city='上海市')
    r(6, '大树餐厅（静安大悦城店）', 4, '环境很好，菜也好吃', city='上海市')
    r(7, '大树餐厅（合生汇店）', 5, '完美')
    r(8, '大树餐厅 (景枫中心店)', 3, '一般般吧', plat='美团', city='南京市')
    (tmp / 'data' / '点评美团评价_2026-11-09.json').write_text(
        json.dumps({'评价': rows}, ensure_ascii=False), encoding='utf-8')

    from openpyxl import load_workbook
    wb = load_workbook(ROOT / 'templates' / '门店人员名单模板.xlsx')
    ws = wb.worksheets[0]
    ws['D3'], ws['E3'], ws['F3'] = '大树餐厅（景枫中心店）', '王店长', '13811112222'
    ws['D4'], ws['E4'], ws['F4'] = '大树餐厅（合生汇店）', '李店长', '13800000000'
    wb.save(tmp / 'config' / '门店人员名单.xlsx')


def read_log(path):
    out = []
    for line in Path(path).read_text(encoding='utf-8').splitlines():
        d = json.loads(line)
        if 'msg' in d:  # 群机器人
            m = d['msg']
            out.append({'kind': 'group', 'title': m['markdown']['title'], 'text': m['markdown']['text'],
                         'at': m['at']['atMobiles'], 'sign_ok': d['sign_ok']})
        else:          # 企业应用机器人私聊
            p = json.loads(d['msgParam'])
            out.append({'kind': 'private', 'title': p.get('title', '图片'), 'to': d['userIds']})
    return out


def run(tmp, env, *args):
    p = subprocess.run([sys.executable, 'phase1.py', *args], cwd=tmp, env=env,
                       capture_output=True, text=True, timeout=300)
    print(p.stdout[-1500:], p.stderr[-800:])
    return p


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-test-'))
    for f in ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'ledger.py', 'feedback.py', 'cards.py'):
        shutil.copy(ROOT / 'server' / f, tmp / f)
    make_fixtures(tmp)
    port = free_port()
    log = tmp / 'ding.log'
    log.write_text('')
    base = f'http://127.0.0.1:{port}'
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret',
        'DINGTALK_NOTIFY_MOBILES=13800000000', 'DINGTALK_LOGIN_MOBILES=',
        'DASHSCOPE_API_KEY=sk-test', 'MID_REVIEW_MODE=todo', 'DISPATCH_MODE=test', 'STORE_ROSTER=',
        f'DINGTALK_GROUP_WEBHOOK={base}/robot/send?access_token=abc', 'DINGTALK_GROUP_SECRET=SECtest123', '']),
        encoding='utf-8')
    env = {**os.environ, 'NO_PROXY': '127.0.0.1,localhost', 'no_proxy': '127.0.0.1,localhost',
           'DINGTALK_API_BASE': base, 'DINGTALK_OAPI_BASE': base,
           'DASHSCOPE_BASE_URL': f'{base}/compatible-mode/v1'}
    mock = subprocess.Popen([sys.executable, str(ROOT / 'tests' / 'mock_server.py'), str(port), str(tmp), str(log)])
    time.sleep(1)
    failures = []

    def check(cond, msg):
        print(('  ✓ ' if cond else '  ✗ ') + msg)
        if not cond:
            failures.append(msg)
    try:
        print('== 1. 测试模式发群，限 2 条')
        p = run(tmp, env, '--date', '2026-11-09', '--limit', '2')
        check(p.returncode == 0, '运行成功')
        msgs = read_log(log)
        cases = [m for m in msgs if m['kind'] == 'group' and '汇总' not in m['title']]
        check(len(cases) == 2, '发出 2 条差评')
        check(all(m['sign_ok'] for m in msgs if m['kind'] == 'group'), '群机器人加签正确')
        check(all(not m['at'] for m in cases), '测试模式不 @ 任何人')
        check(cases[0]['text'].startswith('### 【差评待处理】北京·'), '门店名前有城市')

        print('== 2. 再跑一次：补发剩下的，不重复')
        log.write_text('')
        p = run(tmp, env, '--date', '2026-11-09')
        msgs = read_log(log)
        cases = [m for m in msgs if m['kind'] == 'group' and '汇总' not in m['title']]
        summary = [m for m in msgs if '汇总' in m['title']][-1]['text']
        check(len(cases) == 4, '补发 4 条（共 6 条需处理）')
        check('总评价：8条，中差评：6条，已发送：6条' in summary, '汇总：总评价 8、中差评 6、已发送 6')
        check('总评价8 = 3.5星及以下5 + 4星-4.5星2 + 5星1' in summary, '汇总核对：星级分布相加等于总数')
        check('中差评6 = 3.5星及以下5 + 4星-4.5星有问题1' in summary, '汇总核对：中差评构成')
        check('食品安全1' in summary and '门店数：5家' in summary, '类型统计与门店数（括号不同的同名店合并）')

        print('== 3. 正式模式：按名单 @ 店长，名单外 @ 管理员')
        log.write_text('')
        env_live = {**env}
        envfile = (tmp / '.env').read_text(encoding='utf-8')
        (tmp / '.env').write_text(envfile.replace('DISPATCH_MODE=test', 'DISPATCH_MODE=live'), encoding='utf-8')
        p = run(tmp, env_live, '--date', '2026-11-09', '--resend', '--no-notify')
        msgs = [m for m in read_log(log) if m['kind'] == 'group']
        by_title = {m['title']: m for m in msgs}
        check(by_title.get('北京·大树餐厅（合生汇店）·食品安全', {}).get('at') == ['13800000000'], '合生汇店 @ 李店长')
        check(by_title.get('南京·大树餐厅（景枫中心店）·卫生与环境', {}).get('at') == ['13811112222'], '景枫中心店 @ 王店长')
        check(by_title.get('上海·大树餐厅（世纪汇店）·疑似恶意或违规', {}).get('at') == ['13800000000'],
              '名单外门店 @ 管理员')
        check(all('测试模式' not in m['text'] for m in msgs), '正式模式消息不带测试提示')

        ledger = (tmp / 'data' / '执行台账.csv').read_text(encoding='utf-8-sig')
        check(ledger.splitlines()[0].startswith('编号,城市,门店'), '执行台账含城市列')

        print('== 4. 试点模式：只有试点门店 @ 店长，其他门店不 @、注明非试点')
        from openpyxl import load_workbook
        wb = load_workbook(tmp / 'config' / '门店人员名单.xlsx')
        ws = wb.worksheets[0]
        for r in range(2, 6):
            ws.cell(r, 16).value = '是' if ws.cell(r, 4).value == '大树餐厅（景枫中心店）' else '否'
        wb.save(tmp / 'config' / '门店人员名单.xlsx')
        log.write_text('')
        (tmp / '.env').write_text(envfile.replace('DISPATCH_MODE=test', 'DISPATCH_MODE=pilot'), encoding='utf-8')
        p = run(tmp, env_live, '--date', '2026-11-09', '--resend', '--no-notify')
        check('试点门店：大树餐厅（景枫中心店）' in p.stdout + p.stderr, '日志列出试点门店')
        msgs = [m for m in read_log(log) if m['kind'] == 'group']
        by_title = {m['title']: m for m in msgs}
        jf = by_title.get('南京·大树餐厅（景枫中心店）·卫生与环境', {})
        check(jf.get('at') == ['13811112222'] and '非试点' not in jf.get('text', ''), '试点门店 @ 王店长')
        hs = by_title.get('北京·大树餐厅（合生汇店）·食品安全', {})
        check(hs.get('at') == [] and '非试点门店：正式上线后' in hs.get('text', ''), '非试点门店不 @，注明非试点')
        import sqlite3
        db = sqlite3.connect(tmp / 'data' / 'koubei.db')
        modes = dict(db.execute("SELECT store, mode FROM cases WHERE store LIKE '%景枫%' OR store LIKE '%合生汇%'").fetchall())
        check(modes.get('大树餐厅（景枫中心店）') == 'live' and modes.get('大树餐厅（合生汇店）') == 'test',
              '试点门店的单记为正式，其他记为测试（只有试点门店进台账和绩效）')
        p = run(tmp, env_live, '--check-roster')
        check('试点门店 1 家：大树餐厅（景枫中心店）' in p.stdout and '✓ 店长 王店长' in p.stdout, '名单检查：列出试点门店和店长')
        check('区域经理' in p.stdout and '没填手机号' in p.stdout and p.returncode == 1, '名单检查：缺手机号会报出来')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not failures else f"{len(failures)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if failures else 0)


if __name__ == '__main__':
    main()
