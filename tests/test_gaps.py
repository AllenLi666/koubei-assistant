#!/usr/bin/env python3
"""
知识库待补清单测试（模拟钉钉）：
  四类缺口和门槛 → 表格和消息按负责人分 → 填好后用 update_kb.py 导入 → 下周已补的、不跟进的不再列出
用法（仓库根目录）：python3 tests/test_gaps.py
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


def main():
    tmp = Path(tempfile.mkdtemp(prefix='koubei-gaps-'))
    for f in FILES:
        shutil.copy(ROOT / 'server' / f, tmp / f)
    make_fixtures(tmp)
    from openpyxl import load_workbook
    # 知识库：用真实知识库，但把 C3（售罄）的品牌部办法标“删”，模拟“还没有处理办法”
    wb = load_workbook(ROOT / 'knowledge' / '知识库.xlsx')
    ws = wb['知识条目']
    for row in ws.iter_rows(min_row=2):
        if str(row[2].value or '').startswith('C3 '):
            row[7].value = '删'
    wb.save(tmp / 'config' / '知识库.xlsx')
    # 总部人员：品牌总、运营总
    wb = load_workbook(tmp / 'config' / '门店人员名单.xlsx')
    h = wb['总部人员'] if '总部人员' in wb.sheetnames else wb.create_sheet('总部人员')
    h.append(['品牌总', '周品牌', '13800000000'])
    h.append(['运营总', '吴运营', '13811112222'])
    wb.save(tmp / 'config' / '门店人员名单.xlsx')

    port = free_port()
    base = f'http://127.0.0.1:{port}'
    (tmp / 'ding.log').write_text('')
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret', 'DINGTALK_NOTIFY_MOBILES=13800000000',
        'DASHSCOPE_API_KEY=sk-test', 'DISPATCH_MODE=live', 'DISPATCH_CHANNEL=private', '']), encoding='utf-8')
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

    def run(*args, cwd=tmp):
        p = subprocess.run([sys.executable, *args], cwd=cwd, env=env, capture_output=True, text=True, timeout=300)
        if p.returncode:
            print(p.stdout[-2000:], p.stderr[-2000:])
        return p

    state = lambda: json.loads(urllib.request.urlopen(f'{base}/state').read())

    # 数据库：上周（11/9–11/15）的评价、拆分结果、派发记录
    p = run('-c', 'import phase1, analyze; con = phase1.db_connect(); analyze.ensure_tables(con)')
    con = sqlite3.connect(tmp / 'data' / 'koubei.db')
    n = [0]

    def rev(store, star, content, issues, day='2026-11-10', actions=None, gaps=0, reply='', status='待处理'):
        n[0] += 1
        rid = f'R{n[0]}'
        con.execute('INSERT INTO reviews(review_id, store, review_date, star, content) VALUES (?,?,?,?,?)',
                    (rid, store, day, star, content))
        for code, dish, det in issues:
            con.execute('INSERT INTO issues(review_id, review_date, store, star, code, dish, detail) VALUES (?,?,?,?,?,?,?)',
                        (rid, day, store, star, code, dish, det))
        if actions is not None:
            con.execute('INSERT INTO cases(review_id, store, star, content, category, actions, kb_gaps, manager_reply, '
                        'status) VALUES (?,?,?,?,?,?,?,?,?)',
                        (rid, store, star, content, '出品', json.dumps(actions, ensure_ascii=False), gaps, reply, status))

    # C3 售罄：3 次 → 补处理办法（运营总）
    for i, s in enumerate(['环球港店', '合生汇店', '环球港店']):
        rev(s, 2, f'点了三个菜都说没有了，也不提前说{i}', [('C3', '', '售罄未告知')],
            actions=['店长核对估清流程（暂无企业标准）'], gaps=1,
            reply='已在点菜前统一口头告知估清菜品，并在门口白板写明' if i == 0 else '', status='已验收' if i == 0 else '待处理')
    # C3 不到门槛的另一个编码：D4 只有 1 次 1 家店 → 不列
    rev('世纪汇店', 3, '服务员一直推销', [('D4', '', '推销')])
    # B5 已有办法，但派发时 2 家店标了暂无企业标准 → 办法没覆盖（品牌总）
    rev('景枫中心店', 2, '下单到上菜不到五分钟，怀疑是预制的', [('B5', '咖喱面包鸡', '口味一般')],
        actions=['厨师长核查出餐时间是否过快（暂无企业标准）'], gaps=1)
    rev('合生汇店', 2, '上得太快了，肯定是提前做好的', [('B5', '', '口味一般')],
        actions=['厨师长检查是否提前备好（暂无企业标准）'], gaps=1)
    # 新问题：H9 鸡肉没熟（食品安全相关，排最前）
    rev('爱山银泰店', 3, '咖喱面包鸡里的鸡肉还是粉色的，有一块带血', [('H9', '咖喱面包鸡', '鸡肉没熟带血')],
        actions=['厨师长复核烹饪流程（暂无企业标准）'], gaps=1)
    # 量化卡：椒盐脆皮小豆腐 3 次被吐槽（没有量化卡）；咖喱面包鸡有卡不列
    for s in ['万象城店', '世纪汇店', '环球港店']:
        rev(s, 3, '椒盐小豆腐太咸了', [('B1', '椒盐小豆腐', '偏咸')])
    rev('环球港店', 3, '咖喱面包鸡太甜', [('B2', '咖喱面包鸡', '偏甜')])
    # 食品安全 A2：1 次就看（但 A2 已有办法且没标暂无标准 → 不列）
    rev('柏威年店', 2, '吃完拉肚子', [('A2', '', '吃后腹泻')], actions=['厨师长核查牛肉批次'], gaps=0)
    # 范围外（上上周）不算
    rev('环球港店', 2, '没有了也不说', [('C3', '', '售罄')], day='2026-11-03')
    con.commit()
    con.close()

    try:
        print('== 0. 门店反馈“标准有误”')
        code = ("import json, phase1, tracker; con = phase1.db_connect(); "
                "c = con.execute(\"SELECT * FROM cases WHERE content LIKE '%下单到上菜%'\").fetchone(); "
                "con.execute('UPDATE cases SET kb_refs=? WHERE case_id=?', ('K176,K168', c['case_id'])); con.commit(); "
                "c = con.execute('SELECT * FROM cases WHERE case_id=?', (c['case_id'],)).fetchone(); "
                "print(json.dumps([tracker.kb_feedback(con, c, x, '李店长', '门店') for x in "
                "['门店做不到', 'K999 不对', 'K176', 'K176 门店没有糖度计']], ensure_ascii=False))")
        fb = json.loads(run('-c', code).stdout.strip().splitlines()[-1])
        check('请写明是哪一条标准' in fb[0] and 'K176、K168' in fb[0], '没写编号时列出这一单引用的条目让选')
        check('知识库里没有 K999' in fb[1] and '请写上原因' in fb[2], '编号不存在、没写原因都会提示')
        check(fb[3].startswith('已记下') and '下周一' in fb[3], '记下反馈')

        print('== 1. 生成清单并发给品牌总、运营总')
        p = run('reports.py', '知识库待补清单', '--week', '2026-11-09')
        check(p.returncode == 0, '运行成功')
        xs = list((tmp / 'data' / 'reports').glob('知识库待补清单_*.xlsx'))
        check(len(xs) == 1, '生成表格')
        rows = list(load_workbook(xs[0], read_only=True)['问题类型'].iter_rows(values_only=True))
        head, body = rows[0], rows[1:]
        got = {(r[2], r[1], r[3].split('（')[0]) for r in body}
        print('   ', got)
        check(('补处理办法', 'C3', '售罄未告知') in got, '补处理办法：C3 售罄（3 次，上上周的不算）')
        check(('办法没覆盖', 'B5', '味道差、不好吃') in got, '办法没覆盖：B5（2 家店标了暂无企业标准）')
        check(('新问题', 'H9', '鸡肉没熟带血') in got, '新问题：鸡肉没熟带血')
        check(('补量化卡', None, '椒盐脆皮小豆腐') in got, '补量化卡：椒盐脆皮小豆腐（按菜单标准菜名）')
        check(not any(r[1] in ('D4', 'A2') for r in body) and not any('咖喱面包鸡' == r[3].split('（')[0] for r in body),
              '不到门槛的、有办法没缺口的、已有量化卡的不列')
        check(body[0][2] == '新问题', '食品安全相关的新问题排第一')
        wrong = [r for r in body if r[2] == '条目有误']
        check(len(wrong) == 1 and wrong[0][3].startswith('K176') and wrong[0][7] == '品牌总' and '糖度计' in (wrong[0][10] or '')
              and '现在的内容' in (wrong[0][9] or ''), '条目有误：列出 K176、现在的内容和反馈原因，归品牌总')
        c3 = next(r for r in body if r[1] == 'C3')
        check(c3[7] == '运营总' and '白板' in (c3[10] or '') and '已验收' in c3[10] and '估清流程' in (c3[9] or ''),
              'C3 归运营总，附门店已验收的回传做法和 AI 临时做法')
        check(next(r for r in body if r[1] == 'B5')[7] == '品牌总', 'B5 归品牌总')
        check(head[-1] == '清单编号' and body[0][-1].endswith('#01'), '每行有清单编号')
        st = state()
        texts = [m for m in st['msgs'] if m.get('title') == '知识库待补清单']
        files = [m for m in st['msgs'] if m.get('file')]
        check(len(texts) == 2 and {tuple(m['to']) for m in texts} == {('U_0000',), ('U_2222',)},
              '品牌总、运营总各收到一条摘要')
        check(len(files) == 2 and st.get('upload_type') == 'file', '表格作为文件发出')
        brand_msg = next(m for m in texts if m['to'] == ['U_0000'])['text']
        check('⚠' in brand_msg and '鸡肉没熟' in brand_msg and '11月23日（周一）前' in brand_msg and '售罄' not in brand_msg,
              '品牌总的摘要只含自己的项，食品安全有提示，截止下周一')

        print('== 2. 第二周仍没补：标“第 2 次列出”')
        p = run('reports.py', '知识库待补清单', '--week', '2026-11-09', '--print')   # 同一周重跑不累加
        con = sqlite3.connect(tmp / 'data' / 'koubei.db')
        check(con.execute("SELECT times FROM kb_gap_items WHERE key='办法:C3'").fetchone()[0] == 1, '同一周重跑不累加')
        con.execute("UPDATE kb_gap_items SET last_label='上周'")
        con.commit()
        p = run('reports.py', '知识库待补清单', '--week', '2026-11-09')
        check(con.execute("SELECT times FROM kb_gap_items WHERE key='办法:C3'").fetchone()[0] == 2
              and '第 2 次列出' in p.stdout + (tmp / 'data' / 'reports' / '知识库待补清单_11-9_11-15.md').read_text(encoding='utf-8'),
              '没补上的第二周标“第 2 次列出”')

        print('== 3. 填好交回 → 导入知识库')
        wb = load_workbook(xs[0])
        ws = wb['问题类型']
        for row in ws.iter_rows(min_row=2):
            k, code = row[2].value, row[1].value
            if k == '补处理办法':
                row[11].value, row[12].value, row[13].value = '点菜前确认估清菜品，口头告知并在点菜单标注', '前厅主管', '估清登记表照片'
                row[14].value, row[15].value = '抱歉没提前告诉您【菜名】已售罄，我们会在点菜前先说明。', '采纳填写'
            elif k == '办法没覆盖':
                row[11].value, row[12].value = '上菜过快被质疑预制的：厨师长说明现做流程，抽查出餐记录', '厨师长'
                row[15].value = '采纳填写'
            elif k == '新问题':
                row[11].value, row[12].value, row[15].value = '鸡肉类出品中心温度检测，没熟立即重做', '厨师长', '归入 A3'
            elif k == '补量化卡':
                row[15].value = '不跟进'
            elif k == '条目有误':
                row[11].value, row[15].value = '偏甜先按量化卡称糖，门店没有糖度计的用量勺', '采纳填写'
        filled = tmp / 'filled.xlsx'
        wb.save(filled)
        kbp = tmp / 'config' / '知识库.xlsx'
        p = run(str(ROOT / 'tools' / 'update_kb.py'), '--kb', str(kbp), '--methods', str(filled), cwd=ROOT)
        check(p.returncode == 0 and '新增 3 条' in p.stdout, '导入 3 条（补处理办法、办法没覆盖、新问题归入 A3）')
        check('不跟进：椒盐脆皮小豆腐' in p.stdout, '量化卡选“不跟进”登记进不跟进表')
        check('条目有误 → K176 已改' in p.stdout, '条目有误导入为“改”')
        p2 = run(str(ROOT / 'tools' / 'update_kb.py'), '--kb', str(kbp), '--methods', str(filled), cwd=ROOT)
        check('新增 0 条，更新 3 条' in p2.stdout, '同一张表重复导入原地更新')
        kw = load_workbook(kbp, read_only=True)
        ents = {r[2]: r for r in list(kw['知识条目'].iter_rows(values_only=True))[1:] if r[0]}
        sup = [t for t in ents if t.startswith('B5 味道差、不好吃（补充')]
        check(len(sup) == 1 and 'B5 味道差、不好吃' in ents and '预制' in ents[sup[0]][3] or '现做' in ents[sup[0]][3],
              '办法没覆盖作为补充条目，原办法保留')
        b5 = next(r for r in kw['问题对照'].iter_rows(values_only=True) if r[0] == 'B5')
        ids = b5[3].split(',')
        check(ids[0] == 'K168' and ids[1] == ents[sup[0]][0], '问题对照里补充条目排在原办法后面')
        check(any(t.startswith('A3 ') and '中心温度' in ents[t][3] for t in ents), '新问题按“归入 A3”导入')
        k176 = next(r for r in ents.values() if r[0] == 'K176')
        check(k176[7] == '改' and k176[8].startswith('操作方法：偏甜先按量化卡称糖') and '需回传证据：' in k176[8],
              'K176 标“改”，修改后内容保留原来的需回传证据')

        print('== 4. 下一周：已补的、不跟进的不再列出')
        con.execute("UPDATE kb_gap_items SET last_label='上周'")
        # 有了办法之后派发的同类差评不会再标“暂无企业标准”
        con.execute("UPDATE cases SET kb_gaps=0 WHERE review_id IN (SELECT review_id FROM issues WHERE code='C3')")
        con.commit()
        p = run('reports.py', '知识库待补清单', '--week', '2026-11-09', '--print')
        out = p.stdout
        check('售罄' not in out and '椒盐' not in out, 'C3 已有办法、豆腐不跟进 → 不再列出')
        check('K176' not in out and con.execute("SELECT status FROM kb_feedback").fetchone()[0] == '已处理',
              '条目改了之后，反馈自动算处理完，不再列出')
    finally:
        mock.terminate()
    print(('全部通过' if not fails else f'{len(fails)} 项失败') + f'（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
