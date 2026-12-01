#!/usr/bin/env python3
"""
企业知识库：读 config/知识库.xlsx（营运审核过的条目），按差评内容找出相关的企业标准，交给 AI 引用。

知识库.xlsx 由 tools/build_kb.py 从运营资料生成，营运在“审核”列标 对/改/删：
  - 删：系统不再使用这条
  - 改：系统使用“修改后内容”列（没填就仍用原内容）
"""
import re
from pathlib import Path

# 问题类型：编码 → (大类, 问题)。和《差评问题类型与解决办法》填写表一致。
TYPES = {
    'A1': ('食品安全', '菜品不干净、有异物'), 'A2': ('食品安全', '吃后不适、拉肚子'),
    'A3': ('食品安全', '食材不新鲜、变质、有怪味'), 'A4': ('食品安全', '噎呛、烫伤、过敏等用餐安全风险'),
    'B1': ('出品', '偏咸'), 'B2': ('出品', '偏甜'), 'B3': ('出品', '油腻'), 'B4': ('出品', '味道淡'),
    'B5': ('出品', '味道差、不好吃'), 'B6': ('出品', '不正宗'), 'B7': ('出品', '太辣太酸太苦等'),
    'B8': ('出品', '肉老、太硬'), 'B9': ('出品', '口感差'), 'B10': ('出品', '份量少'),
    'B11': ('出品', '菜凉了'), 'B12': ('出品', '卖相差'), 'B13': ('出品', '品质差、用料差'),
    'C1': ('上菜与排队', '出餐慢'), 'C2': ('上菜与排队', '上错菜、顺序乱'), 'C3': ('上菜与排队', '售罄未告知'),
    'C4': ('上菜与排队', '排队久、排队乱'),
    'D1': ('服务', '态度差'), 'D2': ('服务', '响应慢、没人接待'), 'D3': ('服务', '服务粗心'),
    'D4': ('服务', '打扰就餐、催促'), 'D5': ('服务', '纠纷处理不当'),
    'E1': ('卫生', '餐具不干净'), 'E2': ('卫生', '环境脏乱'), 'E3': ('卫生', '洗手间'), 'E4': ('卫生', '虫鼠'),
    'F1': ('环境设施', '嘈杂'), 'F2': ('环境设施', '温度、异味、通风'), 'F3': ('环境设施', '座位不适、拥挤'),
    'F4': ('环境设施', '装修、设施损坏'),
    'G1': ('价格与团购', '不实惠'), 'G2': ('价格与团购', '优惠或团购券'), 'G3': ('价格与团购', '结账、发票'),
    'ALL': ('通用', '所有差评'),
}

# 从差评原文识别可能涉及的问题（宁多勿漏，最终由 AI 判断用哪条）
REVIEW_RX = {
    'A1': r'头发|异物|毛发|钢丝|塑料片|指甲|吃出.{0,4}(头发|虫|毛|异物|钢丝|塑料|石子|沙子|东西)|菜里.{0,6}(虫|毛|钉)|苍蝇|小虫',
    'A2': r'拉肚|腹泻|肚子疼|吃坏|呕吐|食物中毒|不舒服|吃完.{0,6}(拉|吐|疼)',
    'A3': r'不新鲜|变质|馊|发臭|臭了|异味|怪味|腥|隔夜|酸了|剩的|剩菜|回锅',
    'A4': r'窒息|噎|呛到|卡喉|卡住喉|卡在喉|烫伤|烫到|过敏|划伤|割伤|割到|碎瓷|有骨头.{0,6}(孩子|小孩|宝宝)',
    'B1': r'咸', 'B2': r'甜|齁', 'B3': r'油腻|太油|好油|腻|油.{0,4}(重|大|多)|比较油|有点油|偏油', 'B4': r'淡|没味|寡淡|平淡|没有味道',
    'B5': r'难吃|不好吃|味道一般|很一般|就一般|(口味|味道).{0,4}一般|普通|踩雷|失望|味道差|不咋|中规中矩|没什么特色|没有特色|无功无过|拉胯',
    'B6': r'不正宗|不地道|四不像|不像粤菜|融合|不够正宗|正宗.{0,6}差|差点意思|粤菜.{0,10}(不|没|到不了|差)',
    'B7': r'太辣|好辣|太酸|好酸|苦|单一', 'B8': r'柴|太老|好老|很老|硬|嚼不动|咬不动|嚼不烂|咬不烂|太韧|有点韧',
    'B9': r'口感|软塌|不脆|不酥|没熟|夹生|生的|糊了|焦', 'B10': r'份量|分量|量少|量太少|量很少|太少|就几块|没几块|几片|量不多|量有点少|量偏少|量.{0,4}再大|量.{0,3}小|量.{0,4}少|量.{0,6}增加|不够吃|吃不饱',
    'B11': r'凉|冷了|不热|温的|不烫', 'B12': r'卖相|摆盘|图片|照片不符|不一样',
    'B13': r'品质|用料|预制|料理包|劣质|冷冻|速冻|以前|上菜.{0,6}(太快|不到.{0,3}分钟)|不到.{0,2}(五|5|三|3).{0,2}分钟',
    'C1': r'上菜.{0,4}慢|出餐.{0,4}慢|上得.{0,3}慢|上菜.{0,4}(久|半天)|等了.{0,8}(分钟|小时|半天|很久)|半天才|催了|等菜|很久才上',
    'C2': r'上错|漏上|没上|少上|顺序|主食.{0,6}先上|甜品.{0,6}先上', 'C3': r'售罄|估清|没有了|卖完|沽清',
    'C4': r'排队|等位|叫号|排号|等了.{0,4}(桌|位)',
    'D1': r'态度|不耐烦|脸色|白眼|冷漠|凶|不理|爱答不理|敷衍|没礼貌|服务.{0,4}(很差|太差|差劲|最差|不好|糟糕)',
    'D2': r'没人理|没人管|叫.{0,4}(半天|没人|不来)|找不到服务员|响应|无人|招手|喊了',
    'D3': r'下错|洒|弄错|忘了|漏单|搞错|打翻|记错', 'D4': r'催促|赶人|翻台|推销|打扰|催我们|赶我们',
    'D5': r'投诉|经理|店长|处理|推诿|解决|说法|道歉',
    'E1': r'(餐具|杯子|碗|筷|盘|勺|骨碟).{0,8}(脏|不干净|污|口红|没洗|油|水渍)',
    'E2': r'脏|不干净|卫生|油腻腻|垃圾|残渣|黏', 'E3': r'洗手间|厕所|卫生间', 'E4': r'苍蝇|蟑螂|老鼠|飞虫|小虫',
    'F1': r'吵|嘈杂|音乐|噪音', 'F2': r'热|空调|通风|油烟|闷|冷|味道大|异味',
    'F3': r'拥挤|挤|座位|椅子|沙发|桌子小|位置', 'F4': r'装修|灯|坏了|设施|破损|晃',
    'G1': r'贵|不值|性价比|价格|价位|不划算', 'G2': r'团购|券|优惠|核销|套餐|会员',
    'G3': r'发票|算错|多收|收费|账单|结账|买单',
}
_RX = {k: re.compile(v) for k, v in REVIEW_RX.items()}

SOURCE_RANK = {'四色卡': 0, '神秘顾客': 1, '运营手册': 2, '品牌部': 0, '出品量化卡': 0}   # 同等相关时优先引用的来源


def detect_types(text):
    text = text or ''
    return [k for k, rx in _RX.items() if rx.search(text)]


class KB:
    def __init__(self, entries, dishes, primary=None):
        self.entries = entries      # [{id, source, title, content, types:set, role}]
        self.dishes = dishes        # [{name, aliases, info}]
        self.primary = primary or {}  # 问题编码 → 首选条目编号（按顺序）
        self.by_id = {e['id']: e for e in entries}

    @classmethod
    def load(cls, path):
        path = Path(path)
        if not path.exists():
            return None
        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        entries, dishes = [], []
        ws = wb['知识条目']
        rows = list(ws.iter_rows(values_only=True))
        head = [str(h or '').strip() for h in rows[0]]
        ix = {h: i for i, h in enumerate(head)}
        for r in rows[1:]:
            g = lambda k: ('' if k not in ix or ix[k] >= len(r) or r[ix[k]] is None else str(r[ix[k]]).strip())
            if not g('编号') or g('审核') == '删':
                continue
            content = g('修改后内容') if g('审核') == '改' and g('修改后内容') else g('内容')
            types = set(re.findall(r'\b([A-G]\d{1,2}|ALL)\b', g('适用问题编码')))
            dish_names = {d for d in re.split(r'[，,、/\s]+', g('适用菜品')) if d}   # 量化卡：只用于这道菜
            entries.append({'id': g('编号'), 'source': g('来源'), 'title': g('标题'), 'content': content,
                            'types': types, 'role': g('负责岗位'), 'dishes': dish_names})
        primary = {}
        if '问题对照' in wb.sheetnames:
            for r in list(wb['问题对照'].iter_rows(values_only=True))[1:]:
                if r and r[0]:
                    primary[str(r[0]).strip()] = re.findall(r'K\d{3}', str(r[3] or ''))
        if '菜品' in wb.sheetnames:
            rows = list(wb['菜品'].iter_rows(values_only=True))
            head = [str(h or '').strip() for h in rows[0]]
            ix = {h: i for i, h in enumerate(head)}
            for r in rows[1:]:
                g = lambda k: ('' if k not in ix or r[ix[k]] is None else str(r[ix[k]]).strip())
                if not g('菜名'):
                    continue
                aliases = [a for a in re.split(r'[，,、/\s]+', g('别名')) if a] + [g('菜名')]
                dishes.append({'name': g('菜名'), 'aliases': sorted(set(aliases), key=len, reverse=True),
                               'info': '；'.join(x for x in (g('分类'), g('标签'), g('菜品介绍'), g('状态')) if x)})
        return cls(entries, dishes, primary)

    def match_dishes(self, text, limit=5):
        out = []
        for d in self.dishes:
            if any(a and a in (text or '') for a in d['aliases']):
                out.append(d)
        out.sort(key=lambda d: -max(len(a) for a in d['aliases'] if a in text))
        return out[:limit]

    def retrieve(self, text, limit=10, max_chars=3200):
        """返回 (相关条目列表, 识别到的问题编码, 提到的菜品)。每个问题轮流挑最相关的标准。"""
        codes = detect_types(text)
        dishes = self.match_dishes(text)
        names = [d['name'] for d in dishes]
        general = [e for e in self.entries if 'ALL' in e['types']][:1]
        per_code = {}
        for c in list(codes):
            cand = []
            for e in self.entries:
                if c not in e['types'] or 'ALL' in e['types'] or e.get('dishes'):
                    continue
                spec = 1 / max(1, len(e['types'])) ** 0.5            # 专项标准优先于泛泛的条目
                both = len(e['types'] & set(codes)) - 1              # 同时覆盖其他问题的，加一点
                dish = 0.3 if any(n in e['content'] for n in names) else 0
                rank = SOURCE_RANK.get(e['source'].split('·')[0], 3)
                cand.append((spec + 0.15 * both + dish - 0.05 * rank, e))
            cand.sort(key=lambda x: -x[0])
            first = [self.by_id[k] for k in self.primary.get(c, []) if k in self.by_id]   # 人工对照的首选标准
            if c in self.primary and not first:
                per_code[c] = []          # 对照表明确没有标准：不拿不相关的条目凑数，让 AI 标“待补充标准”
                continue
            per_code[c] = first + [e for _, e in cand if e['id'] not in {x['id'] for x in first}]
        codes = sorted(codes, key=lambda c: (c[0] != 'A', not self.primary.get(c)))   # 食品安全优先
        cards = self.dish_cards(self.complained_first(text, dishes)) if any(c[0] == 'B' for c in codes) else []   # 出品问题：带上被吐槽那道菜的量化卡
        picked, seen, total = [], set(), sum(len(e['content']) for e in cards)
        room = limit - len(general) - len(cards)
        first_round = 0
        while len(picked) < room and any(per_code.values()):
            for c in codes:
                lst = per_code.get(c) or []
                while lst and lst[0]['id'] in seen:
                    lst.pop(0)
                if not lst or len(picked) >= room:
                    continue
                e = lst.pop(0)
                seen.add(e['id'])
                cont = e['content']
                if total + len(cont) > max_chars:
                    cont = cont[:max(120, max_chars - total)] + '……'
                picked.append({**e, 'content': cont})
                total += len(cont)
            first_round = first_round or len(picked)
            if total >= max_chars:
                break
        picked[first_round:first_round] = cards       # 每个问题的首选（品牌部处理办法）之后，紧跟量化卡
        for e in general:                                  # 投诉处理流程等通用条目，总是带上
            picked.append({**e, 'content': e['content'][:400]})
        return picked, codes, dishes

    def complained_first(self, text, dishes):
        """有量化卡的菜排前面；其中提到菜名后 40 字内出现出品问题词的（被吐槽的那道）再优先。"""
        text = text or ''
        has_card = {n for e in self.entries for n in e.get('dishes', ())}
        first = {d['name']: min((text.find(a) for a in d['aliases'] if a and a in text), default=len(text)) for d in dishes}
        out = []
        for d in dishes:
            pos = first[d['name']]
            nxt = min([p for p in first.values() if p > pos] + [pos + 40])   # 到下一道菜被提到为止
            near = text[pos:min(nxt, pos + 40)]
            bad = any(_RX[c].search(near) for c in _RX if c[0] == 'B')
            out.append((d['name'] not in has_card, not bad, pos, d['name']))
        return [x[-1] for x in sorted(out)]

    def dish_cards(self, names, limit=2, max_chars=700):
        """顾客提到的菜的量化卡：先给每道菜各取“出品”那一条（份量、装盘），还有空位再补第一个组件（通常是酱汁或腌制）。"""
        lists = []
        for n in names:
            cards = [e for e in self.entries if n in e.get('dishes', ())]
            cards.sort(key=lambda e: not e['title'].endswith('出品') and e['title'] != f'{n}｜{n}')
            if cards:
                lists.append(cards)
        order = [c[0] for c in lists] + [x for c in lists for x in c[1:]]
        return [{**e, 'content': e['content'] if len(e['content']) <= max_chars else e['content'][:max_chars] + '……'}
                for e in order[:limit]]

    def prompt_block(self, text):
        picked, codes, dishes = self.retrieve(text)
        if not picked and not dishes:
            return '', []
        lines = ['【大树餐厅企业标准（整改方法必须优先依据这些标准）】']
        for e in picked:
            lines.append(f"[{e['id']}] {e['source']}｜{e['title']}｜负责：{e['role'] or '店长'}\n{e['content']}")
        if dishes:
            lines.append('【顾客提到的菜品资料】')
            for d in dishes:
                lines.append(f"{d['name']}：{d['info']}")
        return '\n\n'.join(lines), picked

    # 知识库大类 → phase1 的派发类型（用来排除 AI 引错大类的品牌部条目）
    BIG_TO_CAT = {'食品安全': ('食品安全', '出品'), '出品': ('出品',), '上菜与排队': ('上菜与排队',), '服务': ('服务',),
                  '卫生': ('卫生与环境',), '环境设施': ('设施', '卫生与环境'), '价格与团购': ('价格与团购',)}

    def evidence(self, refs, cats=None):
        """AI 引用了品牌部处理办法时，取其中的“需回传证据”（多条去重，用；连接）。没有就返回空。
        给了 cats（这条差评的派发类型）时，只用大类对得上的条目，避免 AI 引错时凭证也跟着错。"""
        out = []
        for k in refs or []:
            e = self.by_id.get(k)
            if not e or not e['source'].startswith('品牌部'):
                continue
            code = next(iter(e['types']), '')
            if cats is not None and code in TYPES and not set(self.BIG_TO_CAT.get(TYPES[code][0], ())) & set(cats):
                continue
            m = re.search(r'需回传证据：(.+?)(?=\n回复顾客参考：|\Z)', e['content'], re.S)
            ev = re.sub(r'\s*\n\s*', ' ', m.group(1)).strip() if m else ''
            ev = ev.rstrip('。；; ')
            if ev and ev not in out:
                out.append(ev)
        return '；'.join(out)

    def label(self, kid):
        for e in self.entries:
            if e['id'] == kid:
                return f"{e['source']}·{e['title']}"
        return kid
