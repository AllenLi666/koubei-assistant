#!/usr/bin/env python3
"""知识库接入测试：检索、AI 引用编号、消息“依据”、台账、汇总统计、审核“删”生效。
用法（仓库根目录）：python3 tests/test_kb.py"""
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
sys.path.insert(0, str(ROOT / 'server'))
from test_phase1 import free_port, make_fixtures  # noqa: E402


def make_kb(path, delete_k002=False):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = '知识条目'
    ws.append(['编号', '来源', '标题', '内容', '适用问题编码', '适用问题', '负责岗位', '审核', '修改后内容', '备注'])
    ws.append(['K001', '四色卡·菜品黄卡', '红线', '菜品有异物（客人投诉/现场发现）扣20分', 'A1', '', '厨师长', '', '', ''])
    ws.append(['K002', '运营手册', '传菜服务标准（四看八不传）', '异物异味不传，温度不够不传', 'A1,B11', '', '传菜',
               '删' if delete_k002 else '', '', ''])
    ws.append(['K003', '四色卡·卫生蓝卡', '桌面摆台及餐具卫生', '餐具无破损，干净无污渍', 'E1', '', '店长', '改', '餐具一客一消毒，无口红印', ''])
    ws.append(['K004', '运营手册', '投诉处理流程', '诚恳道歉 认真倾听', 'ALL,D5', '', '店长', '', '', ''])
    ws2 = wb.create_sheet('问题对照')
    ws2.append(['编码', '大类', '问题', '首选标准编号', '首选标准', '说明'])
    ws2.append(['A1', '食品安全', '异物', 'K001,K002', '', ''])
    ws2.append(['E1', '卫生', '餐具', 'K003', '', ''])
    ws2.append(['E3', '卫生', '洗手间', '', '', '暂无'])
    ws3 = wb.create_sheet('菜品')
    ws3.append(['菜名', '别名', '分类', '标签', '菜品介绍', '状态'])
    ws3.append(['炭烧蜜汁叉烧', '叉烧 蜜汁叉烧', '六大招牌', '6大招牌菜', '精品梅肉', ''])
    wb.save(path)


def main():
    fails = []

    def check(c, m):
        print(('  ✓ ' if c else '  ✗ ') + m)
        if not c:
            fails.append(m)

    print('== 1. 检索')
    tmp = Path(tempfile.mkdtemp(prefix='koubei-kb-'))
    make_kb(tmp / 'kb.xlsx')
    import kb
    K = kb.KB.load(tmp / 'kb.xlsx')
    picked, codes, dishes = K.retrieve('菜里有小虫，叉烧也凉了')
    ids = [e['id'] for e in picked]
    check('A1' in codes and ids[:2] == ['K001', 'K002'], '异物优先引用对照表里的首选标准')
    check(ids[-1] == 'K004', '投诉处理流程总是带上')
    check([d['name'] for d in dishes] == ['炭烧蜜汁叉烧'], '识别出菜品（别名“叉烧”）')
    p2, c2, _ = K.retrieve('餐具上有口红印，洗手间很臭')
    check(any(e['id'] == 'K003' and '一客一消毒' in e['content'] for e in p2), '审核“改”使用修改后内容')
    check(not any('E3' in e['types'] for e in p2), '洗手间没有标准：不拿无关条目凑数')
    make_kb(tmp / 'kb2.xlsx', delete_k002=True)
    check('K002' not in K.load(tmp / 'kb2.xlsx').by_id, '审核“删”的条目不再使用')

    print('== 1b. 品牌部处理办法和量化卡（tools/update_kb.py）')
    from openpyxl import Workbook
    mw = Workbook()
    ws = mw.active
    ws.title = '问题类型'
    ws.append(['排名', '编码', '大类', '问题类型', '出现次数', '其中 3.5 星及以下', '占全部评价', '涉及门店数', '典型差评（原文）',
               '建议操作方法（供参考，可直接采用或修改）', '操作方法（请填写）', '负责岗位（请填写）', '需回传证据（请填写）',
               '回复顾客参考（请填写）', None])
    ws.append([1, 'B1', '出品-口味', '偏咸', 1, 1, 0, 1, '', '', '厨师长试味，对照标准，下一份按标准做并试味', '厨师长',
               '试味记录', '我们会复核下盐量。', '回复要求：一段写完，80—120字'])
    ws.append([2, 'E3', '卫生', '洗手间问题', 1, 1, 0, 1, '', '', '一般饭店都在商场', None, '', '我们马上和商场反馈。'])
    mw.save(tmp / 'methods.xlsx')
    rw = Workbook()
    ws = rw.active
    ws.title = '炭烧蜜汁叉烧'
    for r in [['炭烧蜜汁叉烧量化及制作流程'], ['产品名称', '叉烧腌制'], ['原材料及量化', '叉烧肉', '17.5千克'],
              [None, '盐', '100克'], ['制作过程', '1.抓拌均匀'], ['产品名称', '炭烧蜜汁叉烧出品'],
              ['原材料及量化', '叉烧肉', '200克'], ['制作过程', '1.切厚度1厘米的片']]:
        ws.append(r)
    rw.save(tmp / 'recipes.xlsx')
    upd = [sys.executable, str(ROOT / 'tools' / 'update_kb.py'), '--kb', str(tmp / 'kb.xlsx'), '--methods',
           str(tmp / 'methods.xlsx'), '--recipes', str(tmp / 'recipes.xlsx'), '-o', str(tmp / 'kb3.xlsx')]
    r1 = subprocess.run(upd, capture_output=True, text=True)
    upd[upd.index('--kb') + 1] = str(tmp / 'kb3.xlsx')
    r2 = subprocess.run(upd, capture_output=True, text=True)
    check(r1.returncode == 0 and '新增 4 条' in r1.stdout and '新增 0 条，更新 4 条' in r2.stdout,
          '导入 4 条；重复导入原地更新，编号不变')
    K3 = kb.KB.load(tmp / 'kb3.xlsx')
    p3, c3, _ = K3.retrieve('叉烧太咸了')
    t3 = [e['title'] for e in p3]
    check(t3[0] == 'B1 偏咸' and '试味记录' in p3[0]['content'], '品牌部处理办法排在首选第一位')
    check(t3[1] == '炭烧蜜汁叉烧｜炭烧蜜汁叉烧出品' and '炭烧蜜汁叉烧｜叉烧腌制' in t3, '提到这道菜的出品问题时带上量化卡（出品优先）')
    p4, _, _ = K3.retrieve('乳鸽太咸了')
    check(not any(e['source'] == '出品量化卡' for e in p4), '没提到的菜不引用它的量化卡')
    p5, _, _ = K3.retrieve('叉烧里有头发')
    check(not any(e['source'] == '出品量化卡' for e in p5), '非出品问题不带量化卡')
    p6, _, _ = K3.retrieve('洗手间很臭')
    check([e['title'] for e in p6][:1] == ['E3 洗手间问题'], '洗手间有了品牌部办法')
    bid = next(e['id'] for e in K3.entries if e['title'] == 'B1 偏咸')
    check(K3.evidence([bid, 'K001']) == '试味记录' and K3.evidence(['K001']) == '', '需回传证据取品牌部写的；没引用就为空')
    check(K3.evidence([bid], ['服务']) == '' and K3.evidence([bid], ['出品']) == '试味记录', '品牌部条目大类和派发类型对不上时不用它的凭证')
    check({'B10', 'B3'} <= set(kb.detect_types('量不多，炒菜油放得比较重')), '识别“量不多”“油放得重”')
    import phase1
    check(phase1.clean_reply('关于【牛肉沙拉】偏硬，我们会复核。再次感谢您的宝贵意见。') == '关于牛肉沙拉偏硬，我们会复核。', '回复去掉【】和“宝贵意见”套话')
    check(phase1.clean_reply('烦请您私信补充【尚缺的必要信息】，方便核查') == '烦请您私信补充相关信息，方便核查', '没替换的“尚缺”占位换成“相关信息”')
    check(phase1.clean_reply('我们会复核这道菜的调味。感谢您的反馈，我们会认真改进。') == '我们会复核这道菜的调味。感谢您的反馈。', '去掉“我们会认真改进”收尾')
    check(phase1.handled_on_site('第一份肠粉吃出头发，沟通后店家重新做了一份') != '' and phase1.handled_on_site('等了很久') == '',
          '识别顾客说现场已重做')
    check({'A2', 'B10', 'B5', 'B13'} <= set(kb.detect_types('吃完就拉肚了，量稍微有点少，口味也就一般，下单到上菜不到五分钟')),
          '识别“拉肚”“量稍微有点少”“就一般”“上菜不到五分钟”')
    check('A4' in kb.detect_types('宝宝餐东西巨甜，还有小孩吃了窒息风险很高') and 'A4' in __import__('analyze').FOOD_SAFETY,
          '识别噎呛窒息等用餐安全风险（A4，按食品安全立即发）')
    check(phase1.evidence_for(['服务', '出品']).count('。；') == 0, '需回传多条拼接时不出现“。；”')
    info = {'manager': '李', 'manager_mobile': '1', 'chef': '王', 'chef_mobile': '2'}
    check([x[0] for x in phase1.recipients(info, ['出品', '服务'])] == ['店长', '厨师长']
          and [x[0] for x in phase1.recipients(info, '出品')] == ['厨师长'], '出品加服务的单，店长和厨师长都发')
    v = phase1.validate({'类型': '出品', '整改方法': ['厨师长复核［K001］', '店长巡查［K999］']}, {'星级': 2}, {'K001'})
    check(v['kb_refs'] == ['K001'], '不认 AI 编造的、没给过的编号')
    v = phase1.validate({'类型': '出品', '所有类型': ['出品'], '需要整改': False, '严重程度': '中',
                         '整改方法': ['厨师长复核'], '回复话术': '谢谢喜欢'}, {'星级': 3.5})
    check(v['reply_only'] and v['actions'] == [] and v['severity'] == '低', '3.5 星好评：只需回复，不派整改')
    v = phase1.validate({'类型': '价格与团购', '整改方法': ['店长记录顾客提到的不值原因，提交运营评估']}, {'星级': 3})
    check(v['reply_only'], '整改只有“记录、汇总反馈”：不用回传')
    v = phase1.validate({'类型': '价格与团购', '整改方法': ['店长记录不值原因，提交运营评估', '厨师长按标准卡称重复核份量']},
                        {'星级': 3})
    check(not v['reply_only'], '有现场核查动作的照常派整改')
    v = phase1.validate({'类型': '食品安全', '需要整改': False, '整改方法': ['厨师长封存食材']}, {'星级': 1})
    check(not v['reply_only'] and v['actions'], '食品安全不能只回复')
    check({'B8', 'B6', 'D1'} <= set(kb.detect_types('嚼不烂，距离正宗版还差点意思，服务很差')), '识别“嚼不烂”“差点意思”“服务很差”')
    K4 = kb.KB([], [{'name': '乳鸽', 'aliases': ['乳鸽']}, {'name': '叉烧', 'aliases': ['叉烧']}])
    K4.entries = [{'id': 'K1', 'dishes': {'乳鸽'}, 'title': ''}, {'id': 'K2', 'dishes': {'叉烧'}, 'title': ''}]
    check(K4.complained_first('乳鸽很好吃，叉烧量太少了', K4.dishes) == ['叉烧', '乳鸽'], '量化卡优先给被吐槽的那道菜')
    from openpyxl import load_workbook
    w3 = load_workbook(tmp / 'kb3.xlsx', read_only=True)
    check('回复顾客要求' in w3.sheetnames and K3.by_id['K001']['content'].startswith('菜品有异物'), '回复要求存档，原有条目不变')

    print('== 2. 派发时引用知识库')
    for f in ('review_bot.py', 'phase1.py', 'tracker.py', 'kb.py', 'analyze.py', 'hq.py', 'escalate.py', 'ledger.py', 'feedback.py', 'cards.py'):
        shutil.copy(ROOT / 'server' / f, tmp / f)
    make_fixtures(tmp)
    shutil.copy(tmp / 'kb.xlsx', tmp / 'config' / '知识库.xlsx')
    port = free_port()
    base = f'http://127.0.0.1:{port}'
    log = tmp / 'ding.log'
    log.write_text('')
    (tmp / '.env').write_text('\n'.join([
        'DINGTALK_APP_KEY=dingkey', 'DINGTALK_APP_SECRET=dingsecret', 'DINGTALK_NOTIFY_MOBILES=13800000000',
        'DASHSCOPE_API_KEY=sk-test', 'MID_REVIEW_MODE=todo', 'DISPATCH_MODE=test', 'DISPATCH_CHANNEL=private', '']), encoding='utf-8')
    env = {**os.environ, 'NO_PROXY': '127.0.0.1', 'no_proxy': '127.0.0.1', 'DINGTALK_API_BASE': base,
           'DINGTALK_OAPI_BASE': base, 'DASHSCOPE_BASE_URL': f'{base}/compatible-mode/v1'}
    mock = subprocess.Popen([sys.executable, str(ROOT / 'tests' / 'mock_server.py'), str(port), str(tmp), str(log)])
    time.sleep(1)
    try:
        p = subprocess.run([sys.executable, 'phase1.py', '--date', '2026-11-09'], cwd=tmp, env=env,
                           capture_output=True, text=True, timeout=300)
        import urllib.request
        st = json.loads(urllib.request.urlopen(f'{base}/state').read())
        msgs = [m for m in st['msgs'] if m.get('text')]
        bug = next((m for m in msgs if '合生汇' in (m['title'] or '')), None)
        check(p.returncode == 0 and st.get('kb_prompts', 0) >= 1, 'AI 收到了企业标准')
        check(bug and '**依据**：K001 四色卡·菜品黄卡·红线' in bug['text'], '消息里显示依据')
        check(bug and '（暂无企业标准）' in bug['text'], '没有标准的整改方法标“暂无企业标准”')
        check(bug and '［' not in bug['text'], '消息里不残留编号标记')
        summ = [m for m in msgs if m['title'] == '中差评处理汇总']
        check(summ and '知识库：' in summ[-1]['text'] and '待补充' in summ[-1]['text'], '汇总统计引用和缺口')
        ledger = (tmp / 'data' / '执行台账.csv').read_text(encoding='utf-8-sig')
        check('整改依据' in ledger.splitlines()[0] and 'K001' in ledger, '台账记录整改依据')
        (tmp / '.env').write_text((tmp / '.env').read_text() + 'KB_ENABLED=0\n')
        before = st.get('kb_prompts', 0)
        subprocess.run([sys.executable, 'phase1.py', '--date', '2026-11-09', '--resend', '--dry-run'], cwd=tmp,
                       env=env, capture_output=True, text=True, timeout=300)
        st = json.loads(urllib.request.urlopen(f'{base}/state').read())
        check(st.get('kb_prompts', 0) == before, 'KB_ENABLED=0 时不用知识库')
    finally:
        mock.terminate()
    print(f'\n{"全部通过" if not fails else f"{len(fails)} 项失败"}（临时目录 {tmp}）')
    sys.exit(1 if fails else 0)


if __name__ == '__main__':
    main()
