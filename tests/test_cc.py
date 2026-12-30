#!/usr/bin/env python3
"""
抄送测试（模拟钉钉和 AI）：试点模式下，发给真人的消息另发一份给管理员，写明发给了谁。
用法（仓库根目录）：python3 tests/test_cc.py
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

ADMIN, STORE = 'U_0000', 'U_2222'


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-cc-'))
    for f in (ROOT / 'server').glob('*.py'):
        shutil.copy(f, tmp / f.name)
    make_fixtures(tmp)
    from openpyxl import load_workbook
    path = tmp / 'config' / '门店人员名单.xlsx'
    wb = load_workbook(path)
    wb.worksheets[0]['N3'] = '是'                    # 景枫中心店试点
    wb.worksheets[0]['N4'] = '否'
    wb.save(path)
    port, log = free_port(), tmp / 'ding.log'
    base = f'http://127.0.0.1:{port}'
    envfile = '\n'.join(['DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret',
                         'DINGTALK_NOTIFY_MOBILES=13800000000', 'DASHSCOPE_API_KEY=sk-test', 'MID_REVIEW_MODE=weekly',
                         'DISPATCH_CHANNEL=private', 'DISPATCH_MODE=pilot', 'STORE_ROSTER=', 'CARD_TEMPLATE_ID=',
                         'CC_MOBILES=', ''])
    env = {**os.environ, 'NO_PROXY': '127.0.0.1,localhost', 'no_proxy': '127.0.0.1,localhost',
           'DINGTALK_API_BASE': base, 'DINGTALK_OAPI_BASE': base, 'DASHSCOPE_BASE_URL': f'{base}/compatible-mode/v1'}
    mock = subprocess.Popen([sys.executable, str(ROOT / 'tests' / 'mock_server.py'), str(port), str(tmp), str(log)])
    time.sleep(1)
    failures = []

    def check(ok, msg):
        print(('  ✓ ' if ok else '  ✗ ') + msg)
        if not ok:
            failures.append(msg)

    def go(code_or_args, **conf):
        log.write_text('')
        text = envfile
        for k, v in conf.items():
            text = '\n'.join(f'{k}={v}' if x.startswith(k + '=') else x for x in text.split('\n'))
        (tmp / '.env').write_text(text, encoding='utf-8')
        p = subprocess.run([sys.executable, *code_or_args], cwd=tmp, env=env, capture_output=True, text=True, timeout=300)
        if p.returncode:
            print(p.stdout[-800:], p.stderr[-800:])
        out = []
        for line in log.read_text(encoding='utf-8').splitlines():
            d = json.loads(line)
            d = d.get('group_app', d)
            q = json.loads(d['msgParam'])
            out.append((d.get('userIds') or ['群'], q.get('title') or '', q.get('text') or ''))
        return out

    try:
        run = ['phase1.py', '--date', '2026-11-09', '--resend']
        ms = go(run)
        real = [m for m in ms if m[0] == [STORE]]
        cc = [m for m in ms if m[0] == [ADMIN] and '抄送给你过目' in m[2]]
        check(len(real) >= 2 and len(cc) == len(real), f'发给店长 {len(real)} 条，管理员收到 {len(cc)} 条抄送')
        check(all('已发给 大树餐厅（景枫中心店）店长 王店长' in m[2] for m in cc), '抄送写明门店、角色、姓名')
        check(all(c[2].endswith(r[2]) for c, r in zip(cc, real)), '抄送内容和店长收到的一致')
        check(all('抄送' not in m[2] for m in real), '店长收到的消息里没有抄送字样')
        other = [m for m in ms if '合生汇' in m[1]]
        check(other and all('抄送' not in m[1] for m in other), '本来就发给管理员的不重复抄送')
        ms = go(run, CC_MOBILES='off')
        check(any(m[0] == [STORE] for m in ms) and not any('抄送给你过目' in m[2] for m in ms), 'CC_MOBILES=off 时不抄送')
        ms = go(run, DISPATCH_MODE='test')
        check(not any(m[0] == [STORE] for m in ms) and not any('抄送给你过目' in m[2] for m in ms), '测试模式：不发店长，也不重复抄送')
        ms = go(run, CC_MOBILES='13999999999')
        check(any(m[0] == [STORE] for m in ms), '抄送的手机号找不到人时，店长照常收到')

        ms = go(['-c', "import phase1 as p; p.rb.DT.group_send('cid','sampleMarkdown',{'title':'待验收','text':'x'})"])
        check(len(ms) == 2 and '已发给 监督群' in ms[1][2], '发监督群的消息也抄送')
        ms = go(['-c', "import phase1 as p; D=p.rb.DT; D.image(b'\\x89PNG'+b'0'*50, ['13811112222'])"])
        check(len(ms) == 3 and ms[1][0] == [ADMIN] and ms[2][0] == [ADMIN], '图片也抄送，并先说明发给了谁')
        ms = go(['-c', "import phase1 as p; D=p.rb.DT; D.markdown('登录','x',['13811112222'],cc=False)"])
        check(len(ms) == 1, '登录二维码类消息（cc=False）不抄送')
        src = (tmp / 'review_bot.py').read_text(encoding='utf-8')
        check(src.count('mobiles=qr_to, cc=False') == 3 and src.count('mobiles=qr_to') == 3, '登录流程的三条消息都关了抄送')
        ms = go(['-c', "import phase1 as p, cards; con=p.db_connect(); "
                 "u=p.rb.DT.userid('13811112222'); cards.deliver(con, 1, '卡片标题', '正文', '待处理', uids=[u])"],
                CARD_TEMPLATE_ID='tpl.schema')
        check(len(ms) == 1 and '王店长' in ms[0][2] and '卡片标题' in ms[0][2], '用卡片派单时抄送一份普通消息')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not failures else f"{len(failures)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if failures else 0)


if __name__ == '__main__':
    main()
