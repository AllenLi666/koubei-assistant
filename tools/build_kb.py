#!/usr/bin/env python3
"""
把营运资料拆成知识条目，生成《知识库条目表》（config/知识库.xlsx），营运审核后放到服务器 config/ 下即可生效。

用法：
  python3 tools/build_kb.py --manual 运营手册.docx --cards 四色卡.xls --menu 菜单.xlsx --mystery 神秘顾客报告.pdf -o 知识库.xlsx
资料以后有新版，重跑这个脚本即可；营运已审核的结果请用 --keep 旧表.xlsx 带过来（按编号保留审核和修改）。
"""
import argparse
import re
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'server'))
from kb import TYPES  # noqa: E402

# 条目内容 → 适用问题（关键词出现就挂上，最后人工审核）
KB_KW = {
    'A1': r'异物|头发|帽子|口罩|发网|碎发|四看|八不传', 'A2': r'腹泻|发热|健康证|食物中毒|变质|隔夜',
    'A3': r'变质|新鲜|效期|保质期|先进先出|冷藏|冷冻|隔夜|验货|收货|腐烂|三无',
    'B1': r'试味|量化|调味|配方', 'B2': r'试味|量化|调味|配方', 'B3': r'试味|量化|过油|配方',
    'B4': r'试味|量化|调味|腌制', 'B5': r'试味|量化|加工工艺|出品质量|网评|删减步骤', 'B6': r'加工工艺|量化|删减步骤',
    'B7': r'试味|量化|调味', 'B8': r'量化|火候|腌制|发硬|烤制|醒发', 'B9': r'加工工艺|量化|删减步骤|软硬|发硬|烘焙|预制',
    'B10': r'分量|份量|量化|重量|数量|称量|块|粒', 'B11': r'温度|荷台|加热|烧煲|滋啦|凉的|保温|走菜',
    'B12': r'摆盘|造型|器皿|卖相|装饰|图片|形状', 'B13': r'品质|劣质|验货|收货|量化|预制|隔夜|以次充好',
    'C1': r'出餐|上菜速度|25分钟|分钟内|压菜|催单|走菜|出品速度', 'C2': r'核单|划单|上菜顺序|台号|上错|出品单|特殊要求',
    'C3': r'估清|沽清|售罄|急推', 'C4': r'排队|等位|排号|叫号|迎宾|门迎|咨客',
    'D1': r'态度|微笑|礼貌|话术|不耐烦|仪容|仪表|打招呼|不说', 'D2': r'巡台|巡视|响应|招手|空岗|看台|1分钟|马上来',
    'D3': r'核对|复述|下单|洒|滴|记错|忌口|特殊要求', 'D4': r'打扰|征询|允许后|催促|撤盘|翻台',
    'D5': r'投诉|客诉|致歉|道歉|上报|纠纷|满意', 'E1': r'餐具|消毒|洗碗|骨碟|水杯|水壶|器皿不净|指纹',
    'E2': r'卫生|干净|油渍|水渍|地面|桌面|清洁|沙发|座椅', 'E3': r'洗手间|卫生间|厕所',
    'E4': r'鼠|蟑螂|虫害|灭蝇|苍蝇', 'F1': r'音乐|音量|嘈杂', 'F2': r'空调|温度|异味|通风|新风|排风|油烟',
    'F3': r'桌椅|座椅|沙发|晃动|宝宝椅|通道', 'F4': r'维修|报修|灯光|灯具|破损|设施设备',
    'G1': r'性价比|推荐|搭配|菜量', 'G2': r'优惠|团购|会员|活动', 'G3': r'结账|唱收唱付|账单|发票|收银',
}

# 运营手册：按章节拆分（开始段落、标题、负责岗位、适用问题；问题为空时按关键词自动挂）
MANUAL_SECTIONS = [
    ('岗位：店长', '店长岗位职责', '店长', ''),
    ('岗位：前厅经理', '前厅经理岗位职责', '前厅经理', 'D1,D2,D5,C1,C4'),
    ('岗位：前厅主管', '前厅主管岗位职责', '前厅主管', 'D2,D5'),
    ('岗位：门迎', '门迎岗位职责', '门迎', 'C4,D1'),
    ('岗位：收银', '收银岗位职责', '收银', 'G3,D1'),
    ('岗位：服务员', '服务员岗位职责', '服务员', 'D1,D2,D5'),
    ('岗位：水吧', '水吧岗位职责', '水吧', 'B5,B12,E1'),
    ('岗位：传菜', '传菜岗位职责', '传菜', 'C1,C2,B11'),
    ('岗位：收餐', '收餐岗位职责', '收餐', 'E2,D4'),
    ('店长一日工作流程及操作标准：', '店长一日工作流程', '店长', 'C1,C4,D2,D5'),
    ('管理组岗位工作流程及操作标准', '管理组一日工作流程', '前厅经理', ''),
    ('收银岗位工作流程及操作标准', '收银一日工作流程', '收银', ''),
    ('服务岗位工作流程及操作标准', '服务员一日工作流程', '服务员', ''),
    ('传菜岗位工作流程及操作标准', '传菜一日工作流程', '传菜', ''),
    ('水吧岗位工作流程及操作标准', '水吧一日工作流程', '水吧', ''),
    ('咨客岗位工作流程及操作标准', '咨客一日工作流程', '门迎', ''),
    ('收餐岗位工作流程及操作标准', '收餐一日工作流程', '收餐', ''),
    ('仪容仪表标准', '仪容仪表和礼貌用语', '服务员', 'D1'),
    ('接听电话标准', '接听电话标准', '门迎', 'D1,D2'),
    ('迎客带客标准', '迎客带客标准', '门迎', 'C4,D1'),
    ('入座接待标准', '入座接待标准', '服务员', 'D1,D2'),
    ('点菜标准', '点菜标准', '服务员', 'D3,C2,C3,G1,B10'),
    ('传菜服务标准', '传菜服务标准（四看八不传）', '传菜', 'A1,B10,B11,B12,C2,E1'),
    ('上菜标准', '上菜标准', '服务员', 'C2,D3'),
    ('酒水服务标准', '酒水服务标准', '服务员', 'D3'),
    ('餐中服务标准', '餐中服务标准', '服务员', 'D2,D4,E2'),
    ('送客标准', '送客标准', '服务员', 'D1'),
    ('结账服务标准', '结账服务标准', '收银', 'G3,D1'),
    ('食品打包标准', '食品打包标准', '服务员', 'D3'),
    ('收餐标准', '收餐标准', '收餐', 'E2,D4'),
    ('翻台标准', '翻台标准', '服务员', 'E2,C4'),
    ('摆台标准', '摆台标准', '服务员', 'E1,E2'),
    ('岗位：厨师长', '厨师长岗位职责', '厨师长', 'A1,A2,A3,B1,B2,B3,B4,B5,B6,B7,B8,B9,B10,B11,B12,B13,C1'),
    ('岗位：炒锅', '炒锅岗位职责', '炒锅', 'B1,B2,B3,B4,B5,B7,B8'),
    ('岗位：打荷', '打荷岗位职责', '打荷', 'B12,C2'),
    ('岗位：切配', '切配岗位职责', '切配', 'B10,A3'),
    ('岗位：凉菜', '凉菜岗位职责', '凉菜', 'A3,B5'),
    ('岗位：上什', '上什岗位职责', '上什', 'B5,B11'),
    ('岗位：饼房', '饼房岗位职责', '饼房', 'B8,B9,B12'),
    ('岗位：洗碗', '洗碗岗位职责', '洗碗', 'E1'),
    ('厨师长一日工作流程及操作标准：', '厨师长一日工作流程（含抽查试味）', '厨师长', 'B1,B2,B3,B4,B5,B7,C1,C3,A3'),
    ('炒锅岗位工作业流程及操作标准', '炒锅一日工作流程', '炒锅', 'B1,B2,B3,B4,B5,B7,B8,B9'),
    ('切配岗位工作流程及操作标准', '切配一日工作流程（验货、量化、食品安全）', '切配', 'A3,A1,B10,B13'),
    ('打荷岗位工作流程及操作标准', '打荷一日工作流程（排单、摆盘、荷台）', '打荷', 'B11,B12,C1,C2,D3'),
    ('凉菜岗位工作流程及操作标准', '凉菜一日工作流程（叉烧、乳鸽、沙拉）', '凉菜', 'A3,B5,B8,B12'),
    ('上什岗位工作流程及操作标准', '上什一日工作流程（汤、米饭、蒸品）', '上什', 'B5,B11'),
    ('饼房岗位工作流程及操作标准', '饼房一日工作流程（面包、甜品）', '饼房', 'B8,B9,B12,B2'),
    ('洗碗岗位工作流程及操作标准', '洗碗一日工作流程', '洗碗', 'E1'),
    ('店面管理人员排班规定', '店长厨师长排班规定', '店长', ''),
    ('店面周、月会召开规定', '周会月会（含好评差评复盘）', '店长', ''),
    ('投诉处理流程', '投诉处理流程', '店长', 'ALL,D5'),
]
STOP_AT = {'前厅各岗位一日工作流程及操作标准', '前厅服务标准', '后厨各岗位工作职责',
           '后厨各岗位一日工作流程及操作标准', '门店重要管理规定', '店长交接规定'}
SKIP_LINE = re.compile(r'打卡|换休|不能穿工服|早退|用员工餐|轮换用餐|轮流休息|给需要充电|^员工关爱$|员工餐')

CARD_ROLE = {'服务红卡巡检': ('服务红卡', '前厅经理'), '卫生蓝卡巡检': ('卫生蓝卡', '店长'),
             '安全绿卡巡检': ('安全绿卡', '厨师长'), '菜品黄卡巡检': ('菜品黄卡', '厨师长')}
CARD_DEFAULT = {'服务红卡': 'D1,D2', '卫生蓝卡': 'E2', '安全绿卡': 'A3', '菜品黄卡': 'B5'}

PDF_ROLE = {'电话': '门迎', '门口': '店长', '迎宾': '门迎', '等位': '门迎', '带位': '门迎', '就餐': '服务员',
            '点单': '服务员', '点菜': '服务员', '上餐': '传菜', '餐中': '服务员', '餐尾': '服务员', '结账': '收银',
            '送客': '门迎', '仪容': '前厅经理', '言行': '前厅经理', '卫生': '店长', '环境': '店长', '菜品': '厨师长',
            '抽查': '厨师长', '摆盘': '厨师长', '器皿': '厨师长', '上菜顺序': '传菜', '上菜速度': '厨师长'}


def clean(s):
    s = re.sub(r'[ \t　]{2,}', ' ', str(s or '')).strip()
    return s


def auto_types(text, default=''):
    codes = [k for k, rx in KB_KW.items() if re.search(rx, text)]
    return codes or [c for c in default.split(',') if c]


def from_manual(path):
    from docx import Document
    ps = [clean(p.text) for p in Document(path).paragraphs if clean(p.text)]
    starts = {t: i for i, t in enumerate(ps) if any(t == s[0] for s in MANUAL_SECTIONS)}
    heads = sorted(set(starts.values()) | {i for i, t in enumerate(ps) if t in STOP_AT})
    out = []
    for start, title, role, types in MANUAL_SECTIONS:
        if start not in starts:
            print('  ⚠ 运营手册里没找到章节：', start)
            continue
        i = starts[start]
        j = next((h for h in heads if h > i), len(ps))
        body = [t for t in ps[i + 1:j] if not SKIP_LINE.search(t)]
        content = '\n'.join(body)
        codes = [c for c in types.split(',') if c] or auto_types(content)
        out.append({'source': '运营手册', 'title': title, 'content': content, 'types': codes, 'role': role})
    return out


def from_cards(path):
    import pandas as pd
    out = []
    for sheet, (card, role) in CARD_ROLE.items():
        d = pd.read_excel(path, sheet_name=sheet, header=None).fillna('')
        rows = [[clean(x) for x in r] for r in d.values.tolist()]
        hdr = next(k for k, r in enumerate(rows) if any(x in ('评 核 内 容', '检查标准', '考核项', '考核岗位及考察方式') for x in r))
        last_cat = ''
        for k, r in enumerate(rows[1:], 1):
            cells = [x for x in r if x]
            if not cells or k == hdr or cells[0].startswith('注：') or cells[0].startswith('说明'):
                continue
            if cells[0] == '红线' or cells[0].startswith('红线'):
                content = '；'.join(cells[1:])
                out.append({'source': f'四色卡·{card}', 'title': '红线', 'content': content,
                            'types': auto_types(content, CARD_DEFAULT[card]), 'role': '店长'})
                continue
            parts = [x for x in r[1:] if x and not re.fullmatch(r'[\d.]+|每.{0,6}扣\d+分|\.|扣分\s*\d*分?|每处\s*\d+分', x)]
            if not parts:
                continue
            # 绿卡等：前两列都空 = 上一项的续行，合并
            if card == '安全绿卡' and not r[0] and not r[1] and out and out[-1]['source'] == f'四色卡·{card}':
                out[-1]['content'] += '\n' + '\n'.join(parts)
                continue
            if r[0]:
                last_cat = r[0]
            content = '\n'.join(parts)
            score = next((x for x in r if re.search(r'扣\d+分|\d+分', x)), '')
            if score and score not in content:
                content += f'\n（扣分：{score}）'
            first = re.sub(r'^\d+[、.]\s*', '', parts[0])
            first = re.split(r'[：:；;，,。（(\n]', first)[0][:16]
            cat = re.sub(r'\s+', '', last_cat)
            title = f'{cat}｜{first}'.strip('｜')
            out.append({'source': f'四色卡·{card}', 'title': title, 'content': content,
                        'types': [], 'role': role, 'cat': cat})
        for e in out:
            if e['source'] == f'四色卡·{card}' and not e['types']:
                e['types'] = auto_types(e['content'] + e.get('cat', ''), CARD_DEFAULT[card])
    return out


def from_mystery(path):
    txt = subprocess.run(['pdftotext', '-layout', str(path), '-'], capture_output=True, text=True).stdout
    txt = re.sub(r'[ \t]{2,}', ' ', txt)
    out = []
    for m in re.finditer(r'\n\s*(\d\.\d)、(.+?)(?=\n\s*(体验描述|未体验))', txt, re.S):
        body = re.sub(r'\s*\n\s*', '', m.group(2))
        body = re.sub(r'\s*\d+(\.\d+)?/\d+\s*', ' ', body).strip()
        title = re.split(r'[：:]', body, maxsplit=1)[0][:20]
        if title.startswith('如果让你') or title.startswith('在门店是否') or title.startswith('请描述'):
            continue
        role = next((v for k, v in PDF_ROLE.items() if k in title), '店长')
        out.append({'source': '神秘顾客·检查标准', 'title': title, 'content': body,
                    'types': auto_types(body, 'D1'), 'role': role})
    return out


def from_menu(path):
    import pandas as pd
    d = pd.read_excel(path, sheet_name='汇总', header=None).fillna('')
    rows = [[clean(x) for x in r] for r in d.values.tolist()]
    h = next(k for k, r in enumerate(rows) if '菜名（中）' in r)
    head = rows[h]
    col = lambda name: head.index(name) if name in head else None
    ci, cn, cu = col('菜名（中）'), col('分类'), col('单位')
    cd, ct, cs, cw, cb = col('菜品介绍'), col('标签'), col('六大招牌'), col('文字介绍'), col('备注')
    off = {i: x for i, x in enumerate(head)}
    status_off = set()
    for sh in ('华北上市、下架明细',):
        try:
            dd = pd.read_excel(path, sheet_name=sh, header=None).fillna('')
            status_off |= {clean(x) for x in dd.iloc[:, 2].tolist() if clean(x)}
        except Exception:
            pass
    dishes, cat = {}, ''
    for r in rows[h + 2:]:
        if cn is not None and r[cn]:
            cat = r[cn]
        name = r[ci] if ci is not None else ''
        if not name or name in ('菜名（中）',):
            continue
        g = lambda c: r[c] if c is not None and c < len(r) else ''
        tag = '、'.join(x for x in (g(ct), g(cs)) if x)
        desc = '；'.join(x for x in (g(cd), g(cw)) if x)
        status = g(cb)
        if name in status_off and '下架' not in status:
            status = (status + ' 华北下架').strip()
        old = dishes.get(name)
        if old:
            old['分类'] = old['分类'] if cat in old['分类'] else old['分类'] + '、' + cat
            continue
        dishes[name] = {'菜名': name, '分类': cat, '标签': tag, '菜品介绍': desc[:200], '状态': status,
                        '别名': ' '.join(sorted(alias(name)))}
    return list(dishes.values())


MANUAL_ALIAS = {'炭烧蜜汁叉烧': ['叉烧', '蜜汁叉烧'], '玻璃皮润烧乳鸽': ['乳鸽', '烧鸽'], '咖喱面包鸡': ['面包鸡', '咖喱鸡'],
                '大树奶酸鱼': ['奶酸鱼', '酸鱼'], '时令鲜果咕咾肉': ['咕咾肉', '咕噜肉'], '巴旦木安格斯牛肉粒': ['牛肉粒'],
                '现熬鱼汤煮时蔬': ['鱼汤时蔬', '鱼汤煮时蔬']}
GENERIC = {'沙拉', '鸡翅', '豆腐', '米饭', '牛肉', '时蔬', '面包', '奶茶', '甜品', '吐司', '小排', '凤爪', '炒饭', '鱼汤'}


def alias(name):
    a = set(MANUAL_ALIAS.get(name, []))
    core = re.sub(r'[（(].*?[)）]', '', name)
    for n in (3, 4):
        tail = core[-n:]
        if len(core) > n and tail not in GENERIC:
            a.add(tail)
    return a


UNRELATED = re.compile(r'宿舍|消防|经营资格|许可证|手机存放|易耗品|更衣柜|标识牌|排班|交接|检验报告|绿植|云帘|石子地面|宣传物件|工作纪律|团队协作|店长、厨师长未报备')


def finalize(entries):
    entries[:] = [e for e in entries if len(re.sub(r'\s', '', e['content'])) >= 8 and not re.fullmatch(r'\d+分', e['content'].strip())]
    for e in entries:
        e['title'] = re.sub(r'\s+', '', e['title'])
        if UNRELATED.search(e['title'] + e['content'][:40]):
            e['types'] = []
    return entries

# 每个问题优先引用的标准（按顺序）：(来源关键字, 标题)。营运可在“问题对照”表里直接改。
PRIMARY = {
    'A1': [('黄卡', '红线'), ('运营手册', '传菜服务标准（四看八不传）'), ('绿卡', '个人卫生行为｜习惯'), ('神秘顾客', '员工仪容仪表')],
    'A2': [('绿卡', '红线'), ('绿卡', '个人卫生行为｜健康'), ('绿卡', '食材贮存｜店内实际储存'), ('黄卡', '红线')],
    'A3': [('黄卡', '红线'), ('绿卡', '验货收货流程｜验货五不收'), ('绿卡', '食材贮存｜店内实际储存'), ('运营手册', '切配一日工作流程（验货、量化、食品安全）')],
    'B1': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅'), ('运营手册', '厨师长一日工作流程（含抽查试味）')],
    'B2': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅'), ('运营手册', '厨师长一日工作流程（含抽查试味）')],
    'B3': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅'), ('运营手册', '炒锅一日工作流程')],
    'B4': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅'), ('运营手册', '厨师长一日工作流程（含抽查试味）')],
    'B5': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅'), ('运营手册', '厨师长岗位职责'), ('运营手册', '厨师长一日工作流程（含抽查试味）')],
    'B6': [('黄卡', '中厨｜炒锅'), ('运营手册', '厨师长岗位职责')],
    'B7': [('黄卡', '店面管理组｜厨师长是否有试味'), ('黄卡', '中厨｜炒锅')],
    'B8': [('黄卡', '中厨｜炒锅'), ('黄卡', '店面管理组｜厨师长是否有试味'), ('运营手册', '凉菜一日工作流程（叉烧、乳鸽、沙拉）'), ('黄卡', '米饭｜出餐期间')],
    'B9': [('黄卡', '中厨｜炒锅'), ('黄卡', '饼房｜观察5道菜品'), ('运营手册', '饼房一日工作流程（面包、甜品）'), ('黄卡', '米饭｜出餐期间')],
    'B10': [('黄卡', '中厨｜根据出品量化卡'), ('神秘顾客', '本月随机抽查点'), ('黄卡', '中厨｜菜品摆盘是否与量化卡一致'), ('运营手册', '传菜服务标准（四看八不传）'), ('黄卡', '凉菜｜观察5道菜品')],
    'B11': [('黄卡', '出品温度（餐具）｜随机抽查5个'), ('黄卡', '传菜｜是否有及时走菜'), ('黄卡', '中厨｜盛放菜品的器皿是否符合温度要求'), ('运营手册', '传菜服务标准（四看八不传）'), ('黄卡', '米饭｜出餐期间')],
    'B12': [('黄卡', '中厨｜菜品摆盘是否与量化卡一致'), ('神秘顾客', '菜品摆盘'), ('黄卡', '凉菜｜菜品摆盘是否与量化卡一致'), ('运营手册', '传菜服务标准（四看八不传）')],
    'B13': [('绿卡', '验货收货流程｜验货五不收'), ('绿卡', '验货收货流程｜收货流程'), ('黄卡', '中厨｜炒锅'), ('黄卡', '红线')],
    'C1': [('神秘顾客', '上菜速度'), ('黄卡', '传菜｜是否有及时走菜'), ('运营手册', '打荷一日工作流程（排单、摆盘、荷台）'), ('神秘顾客', '餐中服务'), ('运营手册', '店长一日工作流程')],
    'C2': [('神秘顾客', '要求上菜顺序为'), ('运营手册', '上菜标准'), ('红卡', '服务标准(40分)｜餐中服务'), ('黄卡', '传菜｜高峰期观察20分钟')],
    'C3': [('运营手册', '厨师长一日工作流程（含抽查试味）'), ('运营手册', '点菜标准')],
    'C4': [('红卡', '服务标准(40分)｜接待'), ('神秘顾客', '等位服务'), ('运营手册', '迎客带客标准'), ('运营手册', '门迎岗位职责')],
    'D1': [('红卡', '服务质量（40分）｜店长现场参与执行落地'), ('运营手册', '仪容仪表和礼貌用语'), ('神秘顾客', '员工言行规范')],
    'D2': [('神秘顾客', '餐中服务'), ('运营手册', '餐中服务标准'), ('红卡', '服务质量（40分）｜店长现场参与执行落地'), ('红卡', '服务标准(40分)｜餐中服务')],
    'D3': [('神秘顾客', '点单确认'), ('运营手册', '点菜标准'), ('运营手册', '上菜标准'), ('运营手册', '食品打包标准')],
    'D4': [('运营手册', '餐中服务标准'), ('神秘顾客', '餐尾服务')],
    'D5': [('运营手册', '投诉处理流程'), ('红卡', '红线'), ('运营手册', '前厅主管岗位职责')],
    'E1': [('蓝卡', '前厅（A-C类）｜桌面摆台是否标准及餐桌餐具卫生干净'), ('绿卡', '餐具消毒｜消毒记录'), ('运营手册', '洗碗一日工作流程'), ('蓝卡', '后勤（A-B类）｜洗碗区'), ('蓝卡', '前厅（A-C类）｜备餐柜按标签摆放整齐')],
    'E2': [('蓝卡', '前厅（A-C类）｜地面'), ('运营手册', '翻台标准'), ('神秘顾客', '整体卫生'), ('蓝卡', '沙发、桌椅｜沙发整体无污渍、桌椅无晃动、胶渍'), ('红卡', '服务标准(40分)｜翻台')],
    'E3': [],
    'E4': [('蓝卡', '厨房（B类）｜灭蝇灯'), ('蓝卡', '厨房（B类）｜冰箱'), ('神秘顾客', '整体环境')],
    'F1': [('蓝卡', '前厅（A-C类）｜收银台'), ('神秘顾客', '整体环境')],
    'F2': [('神秘顾客', '整体环境'), ('蓝卡', '前厅（A-C类）｜地面'), ('蓝卡', '厨房（B类）｜集烟罩、挡火板'), ('蓝卡', '前厅（A-C类）｜天花板')],
    'F3': [('蓝卡', '沙发、桌椅｜沙发整体无污渍、桌椅无晃动、胶渍'), ('蓝卡', '前厅（A-C类）｜宝宝椅'), ('运营手册', '迎客带客标准')],
    'F4': [('蓝卡', '维修问题｜店内需维修项'), ('蓝卡', '前厅（A-C类）｜天花板'), ('蓝卡', '沙发、桌椅｜沙发整体无污渍、桌椅无晃动、胶渍')],
    'G1': [('神秘顾客', '点菜'), ('运营手册', '点菜标准'), ('神秘顾客', '点单确认')],
    'G2': [('红卡', '服务质量（40分）｜店长现场参与执行落地'), ('运营手册', '结账服务标准')],
    'G3': [('运营手册', '结账服务标准'), ('神秘顾客', '结账服务'), ('红卡', '服务标准(40分)｜送客')],
}


def resolve_primary(entries):
    """把 PRIMARY 的标题对到条目编号；同时把问题编码补进条目的适用问题。返回 {编码: [条目序号]}。"""
    out = {}
    for code, keys in PRIMARY.items():
        ids = []
        for src, title in keys:
            hit = [i for i, e in enumerate(entries) if src in e['source'] and e['title'][:14] == title[:14]]
            if not hit:
                print('  ⚠ 对照表里的标准没找到：', code, src, title)
                continue
            i = hit[0]
            ids.append(i)
            if code not in entries[i]['types']:
                entries[i]['types'].append(code)
        out[code] = ids
    return out



def write(entries, dishes, out, keep=None, primary=None):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    kept = {}
    if keep and Path(keep).exists():
        ws = load_workbook(keep, read_only=True)['知识条目']
        rows = list(ws.iter_rows(values_only=True))
        hd = [str(h) for h in rows[0]]
        for r in rows[1:]:
            rec = dict(zip(hd, r))
            if rec.get('编号'):
                kept[rec['编号']] = rec
    F = 'Arial'
    thin = Side(style='thin', color='D0D0D0')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill, yfill = PatternFill('solid', fgColor='2F5D50'), PatternFill('solid', fgColor='FFF2CC')
    wb = Workbook()
    ws = wb.active
    ws.title = '填写说明'
    for t in ['企业知识库条目表（营运审核）',
              '系统给店长派发差评时，会从这张表里找出相关的标准，让 AI 按这些标准给整改方法，并注明依据。',
              '请营运逐条看“知识条目”表，只填黄色的 3 列：',
              '  审核：对（内容和适用问题都对）/ 改（在“修改后内容”里写正确的内容）/ 删（这条不适合给店长参考）',
              '  修改后内容：审核选“改”时填写；适用问题挂错了，直接在“适用问题编码”列改编码即可。',
              '  没审核的条目系统也会使用；标“删”的从下次派发起不再使用。',
              '“菜品”表用于识别顾客说的是哪道菜；别名列可以补充顾客的常见叫法，用空格隔开。',
              '“问题对照”表：每个问题优先引用哪几条标准（按顺序）。觉得不合适，直接改“首选标准编号”列，用逗号隔开。',
              '“问题编码”表是适用问题编码的对照。',
              '改完把文件上传到服务器 ~/review-bot/config/知识库.xlsx，替换原文件即可，不需要重启。']:
        ws.append([t])
        ws.cell(ws.max_row, 1).font = Font(name=F, bold=ws.max_row == 1, size=14 if ws.max_row == 1 else 11)
    ws.column_dimensions['A'].width = 110

    ws = wb.create_sheet('知识条目')
    head = ['编号', '来源', '标题', '内容', '适用问题编码', '适用问题', '负责岗位', '审核', '修改后内容', '备注']
    ws.append(head)
    for i, w in enumerate([8, 18, 28, 70, 18, 30, 10, 8, 40, 20], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for n, e in enumerate(entries, 1):
        kid = f'K{n:03d}'
        k = kept.get(kid, {})
        codes = ','.join(e['types'])
        ws.append([kid, e['source'], e['title'], e['content'], k.get('适用问题编码') or codes,
                   '、'.join(TYPES[c][1] for c in e['types'] if c in TYPES), e['role'],
                   k.get('审核') or '', k.get('修改后内容') or '', k.get('备注') or ''])
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=F, bold=c.row == 1, color='FFFFFF' if c.row == 1 else '000000')
            c.alignment = Alignment(wrap_text=True, vertical='top')
            c.border = bd
            if c.row == 1:
                c.fill = hfill
            elif c.column in (8, 9, 10):
                c.fill = yfill
    dv = DataValidation(type='list', formula1='"对,改,删"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f'H2:H{ws.max_row}')
    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet('问题对照')
    ws.append(['编码', '大类', '问题', '首选标准编号（按顺序引用）', '首选标准', '说明'])
    for code, (big, small) in TYPES.items():
        if code == 'ALL':
            continue
        ids = [f'K{i + 1:03d}' for i in (primary or {}).get(code, [])]
        names = '\n'.join(f"K{i + 1:03d} {entries[i]['source']}·{entries[i]['title']}" for i in (primary or {}).get(code, []))
        ws.append([code, big, small, ','.join(ids), names, '' if ids else '暂无企业标准，等品牌部资料'])
    for i, w in enumerate([7, 12, 20, 26, 60, 26], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=F, bold=c.row == 1, color='FFFFFF' if c.row == 1 else '000000')
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if c.row == 1:
                c.fill = hfill
            elif c.column == 4:
                c.fill = yfill
    ws.freeze_panes = 'D2'

    ws = wb.create_sheet('菜品')
    ws.append(['菜名', '别名', '分类', '标签', '菜品介绍', '状态'])
    for d in dishes:
        ws.append([d['菜名'], d['别名'], d['分类'], d['标签'], d['菜品介绍'], d['状态']])
    for i, w in enumerate([22, 24, 16, 18, 70, 14], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=F, bold=c.row == 1, color='FFFFFF' if c.row == 1 else '000000')
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if c.row == 1:
                c.fill = hfill
            elif c.column == 2:
                c.fill = yfill
    ws.freeze_panes = 'B2'

    ws = wb.create_sheet('问题编码')
    ws.append(['编码', '大类', '问题'])
    for c, (big, small) in TYPES.items():
        ws.append([c, big, small])
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name=F, bold=c.row == 1)
    ws.column_dimensions['C'].width = 24
    wb.active = 1
    wb.save(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--manual'), ap.add_argument('--cards'), ap.add_argument('--menu'), ap.add_argument('--mystery')
    ap.add_argument('-o', '--out', default='知识库.xlsx')
    ap.add_argument('--keep', help='已审核的旧表，按编号保留审核结果')
    o = ap.parse_args()
    entries = []
    if o.cards:
        entries += from_cards(o.cards)
    if o.mystery:
        entries += from_mystery(o.mystery)
    if o.manual:
        entries += from_manual(o.manual)
    finalize(entries)
    order = {'四色卡': 0, '神秘顾客': 1, '运营手册': 2}
    entries.sort(key=lambda e: order.get(e['source'].split('·')[0], 9))
    primary = resolve_primary(entries)
    dishes = from_menu(o.menu) if o.menu else []
    write(entries, dishes, o.out, o.keep, primary)
    from collections import Counter
    print(f'知识条目 {len(entries)} 条：', dict(Counter(e['source'] for e in entries)), f'；菜品 {len(dishes)} 道')
    cov = Counter(c for e in entries for c in e['types'])
    print('各问题挂到的条目数：', {c: cov.get(c, 0) for c in TYPES})


if __name__ == '__main__':
    main()
