#!/usr/bin/env python3
"""
大树口碑助手 · 第一期：中差评 AI 分类 + 派发 + 执行台账

读取每日下载的评价（data/点评美团评价_YYYY-MM-DD.json），做四件事：
  1. 评价存入本地数据库（data/koubei.db），按评价 ID 去重
  2. 3.5 星及以下全部处理；4–4.5 星由 AI 判断有没有指出具体问题
  3. 通义千问给出：问题类型、严重程度、整改方法、凭证要求、回复话术、是否需要申诉
  4. 发钉钉：
       发到哪里（DISPATCH_CHANNEL）：配置了群机器人（DINGTALK_GROUP_WEBHOOK）就发到钉钉群，否则私聊
       测试模式（DISPATCH_MODE=test，默认）：发群但不 @ 任何人；私聊则只发给你
       正式模式（DISPATCH_MODE=live）：发群并 @ 对应店长；私聊则发给店长本人
       试点模式（DISPATCH_MODE=pilot）：人员名单里“是否试点门店”填“是”的门店按正式模式发给真人，
                                       其他门店照测试模式发给管理员；全公司汇总类报表仍只发管理员
     同时更新执行台账 data/执行台账.csv

用法：
  ./process.sh                         # 处理昨天
  ./process.sh --date 2026-11-09       # 处理某一天（该天的评价文件要已下载）
  ./process.sh --date 近7天
  ./process.sh --dry-run               # 只看 AI 结果和消息内容，不发送、不写数据库
  ./process.sh --limit 5               # 本次最多发 5 条（测试时用）
  ./process.sh --resend                # 已发过的也重新发（测试时用）
"""

import argparse
import csv
import datetime as dt
import fcntl
import json
import os
import re
import sqlite3
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import review_bot as rb  # noqa: E402  复用配置、钉钉、日期解析、日志
import kb as kbmod  # noqa: E402

ENV = rb.ENV
log = rb.log
TZ = rb.TZ
BASE = rb.BASE
DATA_DIR = rb.DATA_DIR
DB_PATH = DATA_DIR / 'koubei.db'
LEDGER_CSV = DATA_DIR / '执行台账.csv'

MODE = (ENV.get('DISPATCH_MODE') or 'test').strip().lower()
ROSTER_PATH = Path(ENV.get('STORE_ROSTER') or BASE / 'config' / '门店人员名单.xlsx')
AI_KEY = ENV.get('DASHSCOPE_API_KEY', '')
KB_PATH = Path(ENV.get('KNOWLEDGE_BASE') or BASE / 'config' / '知识库.xlsx')
KB_ON = (ENV.get('KB_ENABLED') or '1').strip() != '0'
_KB = {}


def get_kb():
    """读知识库（文件改了自动重读）；没有文件或已关闭返回 None。"""
    if not KB_ON or not KB_PATH.exists():
        return None
    m = KB_PATH.stat().st_mtime
    if _KB.get('mtime') != m:
        _KB['kb'], _KB['mtime'] = kbmod.KB.load(KB_PATH), m
    return _KB['kb']
AI_MODEL = ENV.get('AI_MODEL') or 'qwen-plus'
AI_BASE = (os.environ.get('DASHSCOPE_BASE_URL') or ENV.get('DASHSCOPE_BASE_URL')
           or 'https://dashscope.aliyuncs.com/compatible-mode/v1').rstrip('/')
GROUP_WEBHOOK = ENV.get('DINGTALK_GROUP_WEBHOOK', '')
GROUP_SECRET = ENV.get('DINGTALK_GROUP_SECRET', '')
CHANNEL = (ENV.get('DISPATCH_CHANNEL') or ('group' if GROUP_WEBHOOK else 'private')).strip().lower()
STAR_MUST = float(ENV.get('STAR_MUST_HANDLE') or 3.5)   # 这个星级及以下必须处理
STAR_CHECK = float(ENV.get('STAR_AI_CHECK') or 4.5)     # 这个星级及以下由 AI 判断是否有问题
# 4–4.5 星里带的小问题：weekly = 不单条发，进门店周报（新流程，默认）；todo = 和以前一样单条发待办
MID_MODE = (ENV.get('MID_REVIEW_MODE') or 'weekly').strip().lower()
QUEUE_DAYS = 3   # 排队待发的差评，超过 3 天没发出就不再补发（避免发很久以前的）

# 问题类型 → 处理时限（小时；'today' = 当天 23:59）和凭证要求
CATEGORIES = {
    '食品安全': (4, '照片 + 情况说明'),
    '疑似恶意或违规': ('today', '平台申诉截图'),
    '卫生与环境': (24, '整改后照片'),
    '出品': (24, '说明：涉及菜品、原因、厨房调整内容'),
    '服务': (24, '说明：涉及员工、培训或谈话记录'),
    '情绪发泄或无具体内容': (24, '回复顾客截图 + 当天时段自查说明'),
    '价格与团购': (24, '说明 + 截图'),
    '设施': (48, '照片或维修单'),
    '上菜与排队': (48, '说明：高峰时段调整措施'),
}
NO_ACTION = '无需处理'
REPLY_ONLY = '仅回复'      # 3.5 星及以下但顾客没指出具体问题（好评/中性描述），或整改只是“记录反馈”：只需回复顾客，不要回传
RECORD_RX = re.compile(r'记录|汇总|反馈给|提交运营|上报品牌部|报品牌部')
CHECK_RX = re.compile(r'检查|核对|核查|复核|称重|试味|试吃|复做|抽查|培训|演练|纠正|还原|清洁|维修|查看出餐')

SYSTEM_PROMPT_TPL = """你是连锁餐饮品牌“大树餐厅”的门店运营督导，负责把顾客在大众点评和美团上的中差评，转成店长当天就能执行的整改动作。

规则：
1. 3.5 星及以下的评价不能判为“无需处理”（会拉低门店星级，至少要回复顾客）。但要先看顾客到底有没有指出问题：
   - 整体是好评，或只是中性描述（“性价比：一般”“排队：有时候需要”“口味：总体还可以”“符合预期”），没有具体的不满 → “需要整改”填 false：类型按顾客提到的方面填，严重程度“低”，整改方法留空 []，只写回复话术。门店只需回复顾客，不派整改、不要回传
   - 只是情绪发泄、没有具体内容 → 归“情绪发泄或无具体内容”，“需要整改”填 true
   - 有具体问题 → 按问题处理，“需要整改”填 true
2. 4 星及以上的评价：如果指出了具体问题（如“炒饭偏咸”“等了很久”），按问题类型处理，严重程度为“低”；如果没有任何负面点，类型填“无需处理”。
3. 类型只能从下面选一个作为主类型，所有涉及的类型都放进“所有类型”，要列全：评价里同时说了菜不好吃和服务差，就是 ["出品", "服务"]；主类型选最严重或顾客最在意的那个：
   食品安全、疑似恶意或违规、卫生与环境、出品、服务、情绪发泄或无具体内容、价格与团购、设施、上菜与排队、无需处理
   各类边界：
   - 出品：口味（咸、淡、甜、腻、腥）、份量少、肉少、温度不对、食材不新鲜、做法或摆盘问题。“量少”“分量不足”一律归出品，不归价格与团购
   - 顾客主观觉得“不新鲜”“像预制菜”“食材差”，但没说变质、发臭、异味、发霉、吃后不适等具体迹象的，归出品，不归食品安全
   - 食材本身有具体异常（蔬菜老、肉质异常、规格不对，多半是来货问题），整改写核对来货、不符的反馈采购
   - 大众点评评价里“口味：/环境：/服务：/性价比：/排队：”这类栏目，后面写的是“一般、还行、可以、中规中矩、符合预期、有时候需要”等中性词的，不算投诉，不据此加类型
   - 只有顾客明确说贵、不值、价格偏高、性价比低，才加“价格与团购”；“性价比：一般”不算
   - 饭点要等位、“有时候需要排队”是生意好的正常现象，不算问题；只有顾客对等位管理不满（没人管、叫号乱、不告知等多久、等位时被怠慢）才归“上菜与排队”。等菜在 20 分钟以内的不算上菜慢
   - 只有顾客说了服务不好（态度、响应慢、不专业、没人理）才加“服务”；“服务：还不错”“其他一般”不算
   - 按整句意思理解，不按关键词归类：如“这么难吃还排队”是说不值得排队，不是排队问题；“玻璃很多”是说装修，不是异物
   - 价格与团购：只用于觉得贵或不值、标价与实收不符、团购券不能用或核销问题、收费不透明
   - 上菜与排队：等位久、上菜慢、上错菜漏菜；服务：态度、响应、专业度
   - 卫生与环境：餐具、桌面、地面、洗手间、异味、虫鼠（菜里吃出虫或异物归食品安全）
   - 设施：座椅、空调、灯光、桌子大小、停车等硬件
4. 疑似恶意或违规：人身攻击或辱骂员工、自称没来过、内容与本店不符（提到本店没有的菜或服务）、疑似同行或刷评、广告引流。此时“需要申诉”为 true，并写明申诉理由（对应平台规则：不实内容、恶意攻击、与消费无关等）。疑似恶意的评价同样要给出回复话术，语气平和、只陈述事实、不争辩。
5. 严重程度：
   - 低：口味一般、没之前好吃、不够惊艳、性价比低、份量偏小、像预制菜、装修质感一般等主观评价，以及单个菜偏咸偏淡这类轻微问题
   - 中：有具体的出品缺陷（没熟透、凉了、明显咸到吃不下、食材有具体异常）、服务态度恶劣或和顾客起冲突、上错菜漏菜、等待明显过长、卫生问题
   - 高：见下一条
   食品安全（异物、吃坏肚子、食材已经变质发臭、肉禽类没熟或带血发粉；顾客提到噎呛或窒息风险、烫伤、过敏、餐具破损划伤，尤其涉及儿童）、员工冲突、人身安全：严重程度“高”，“需上报”为 true；评价里同时有口味等其他问题时，主类型仍填“食品安全”。
6. 整改方法 2–3 条（4 星及以上最多 2 条），“所有类型”里的每一类都至少要有一条对应的整改（顾客同时说了菜和服务，就既要有厨房的，也要有前厅的），每条不超过 40 个字，写清楚谁做、什么时候、查什么或改什么、怎么证明。角色用：店长、厨师长、前厅主管、服务员。禁止“加强管理”“提高意识”这类空话。
   - 门店做不了主的事（新增菜品、改份量规格、出小份或儿童版、套餐内容、定价、到店礼和打卡赠品规则），不让门店去改，写成“店长记录这类建议，每周汇总反馈给品牌部和运营”
   - 用词像门店同事交代工作：不用“确保”“一定”“务必”；“重新试做确认”这类说法不要每条都用，换成具体动作（如“下一份出品前再尝一次”）
   - 顾客说的菜名和菜单不一致时（如“龙井大虾”），整改和回复都用附带资料里的菜单正式菜名；对不上菜单的，用“这道虾的菜”这类说法，不照搬顾客的叫法
7. 不编造门店没有给出的东西：不写具体的克重、温度、时长、尺寸、分数、时间段等数字标准（需要时写“按门店出品标准核对”“按门店现行流程”）；不编造制度、表格、SOP 的名称；不写采购、维修已经安排好；不假设平台有某个功能。
8. 不替门店做标准以外的承诺：整改方法和回复话术里不出现赠送、折扣、优惠、免单、退款、补偿和赔偿金额。只有附带的企业标准里明确写了的处理（如异物“店长当场致歉、免单或重做”）可以照写；写进回复时用“我们会跟进免单或重做的处理”这类按情况处理的说法，不写成无条件承诺，不写具体金额和期限。
9. 回复话术（按品牌部要求）：一段写完，80–120 字，最多不超过 130 字，不加标题、不列清单；问题多时挑顾客最在意的两三件点名，措施合并成一两句，不把整改方法逐条复述给顾客；统一用“我们”，客气真诚，像门店同事认真回应，不用公文腔和“亲亲”“尊敬的贵宾”“感谢您的宝贵意见”这类套话，不必每条都以“您好”“感谢反馈”开头。
   - 准确写出顾客点名的菜名和具体事件（如“叉烧偏咸”“等菜40分钟”），不笼统改成“体验不佳”；多个问题都要回应，相似的可合并
   - 顾客没说清的菜名、原因、时间、经过不补充，不把顾客的猜测写成查实的事实；顾客已经给的信息不重复问
   - 措施要具体、对应问题，把内部做法转成顾客听得懂的话，不写“加强管理、加强培训、加强在岗管理、提升品质、提升服务质量、持续改进、认真改进、避免类似情况再次发生”这类空话，结尾不用“我们会认真改进”收尾
   - 不写“已经整改、已经培训、已联系顾客”等没确认的事，用“我们会核查、复核、调整”
   - 不争辩、不责怪顾客，不拿“众口难调”“高峰期太忙”推脱；不要求修改或删除评价，不强行邀请再来消费
   - 只有需要核对订单、食品安全或后续处理时才请顾客私信，只问缺少的必要信息，不要公开手机号；普通口味反馈不加联系邀请
   - 顾客已经说明现场处理过的（如已重做、已退菜），回复里承认这一点，不再说“会跟进免单或重做”，也不再请顾客补充已经说过的经过
   - 异物、食材异常、吃后不适：先表达关切、说明会核查跟进，不淡化、不擅自判断原因；不出现顾客隐私
10. 只输出一个 JSON 对象，不要输出其他文字。{kb_rules}

JSON 格式：
{"类型": "...", "所有类型": ["..."], "严重程度": "高/中/低", "问题摘要": "一句话，30 字以内", "需要整改": true,
 "整改方法": ["...", "..."], "回复话术": "...", "需要申诉": false, "申诉理由": "", "需上报": false}"""
KB_RULES = """
11. 用户消息后面附有【大树餐厅企业标准】时：整改方法必须优先按这些标准写，每条末尾用全角方括号注明依据的编号，如“……［K023］”；可以直接引用标准里写明的数字、时限和话术（这时不受第 7 条限制），但不能编造标准里没有的数字；每条不超过 60 个字。附有顾客点名菜品的“出品量化卡”时，整改方法要写出卡上和问题直接相关的数字（如份量问题写每份鸡腿肉几块、汤汁多少克；口味问题写关键调料用量），并注明该卡编号；量化卡只用于卡上那道菜，顾客没点名的菜不要套用。
12. 企业标准里找不到对应内容的整改方法，可以写通用做法，末尾标“［待补充标准］”。负责人优先用标准里写的岗位。
13. “品牌部·差评处理办法”是品牌部定的处理方式，整改方法优先按它写并注明编号，只引用和顾客实际提到的问题对得上的那几条（顾客夸“态度好”就不要引用“态度差”）；一条办法里有好几项动作的，只挑和顾客说的对得上的那项（如 D1 里有“态度”和“仪容仪表”，顾客只说态度差，就不写检查仪容仪表）。其中“回复顾客参考”是参考写法：按顾客实际情况改写，【】里换成顾客说的具体内容、回复里不出现【】；不照抄参考里的固定句子，不写顾客没提到的问题；品牌部办法里分情况写的（如异物分“门店加工”和“定制品”），按评价内容选对应的那种，判断不了就写“按实际情况”；顾客说“一点点”“稍微”或整体是好评的，语气相应轻一些，不夸大成严重问题。"""
SYSTEM_PROMPT = SYSTEM_PROMPT_TPL.replace('{kb_rules}', '')


# ---------------- 数据库 ----------------
def db_connect():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.executescript("""
    CREATE TABLE IF NOT EXISTS reviews(
      review_id TEXT PRIMARY KEY, platform TEXT, store TEXT, store_id TEXT, city TEXT,
      review_time TEXT, review_date TEXT, star REAL, taste TEXT, env TEXT, service TEXT, value TEXT,
      source TEXT, deal TEXT, replied INTEGER, merchant_reply TEXT, content TEXT,
      first_seen TEXT);
    CREATE TABLE IF NOT EXISTS cases(
      case_id INTEGER PRIMARY KEY AUTOINCREMENT,
      review_id TEXT UNIQUE, store TEXT, platform TEXT, star REAL, review_time TEXT, content TEXT,
      category TEXT, categories TEXT, severity TEXT, summary TEXT, actions TEXT, evidence TEXT,
      reply_text TEXT, appeal INTEGER, appeal_reason TEXT, escalate INTEGER,
      deadline TEXT, status TEXT, assignee TEXT, mode TEXT, sent_at TEXT, sent_to TEXT,
      returned_count INTEGER DEFAULT 0, overdue_count INTEGER DEFAULT 0, appeal_status TEXT,
      ai_model TEXT, ai_raw TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS events(
      id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER, ts TEXT, type TEXT, actor TEXT, content TEXT);
    CREATE TABLE IF NOT EXISTS kv(key TEXT PRIMARY KEY, value TEXT);
    """)
    have = {r[1] for r in con.execute('PRAGMA table_info(cases)')}
    for col, typ in [('submitted_at', 'TEXT'), ('manager_reply', 'TEXT'), ('reply_photos', 'TEXT'),
                     ('reviewer', 'TEXT'), ('reviewed_at', 'TEXT'), ('review_note', 'TEXT'),
                     ('escalation_level', 'INTEGER DEFAULT 0'), ('reminded', 'INTEGER DEFAULT 0'),
                     ('kb_refs', 'TEXT'), ('kb_gaps', 'INTEGER DEFAULT 0'),
                     ('recur_n', 'INTEGER DEFAULT 0'), ('recur_prev', 'INTEGER'), ('recur_key', 'TEXT'),
                     ('perf_appeal', 'TEXT'), ('perf_appeal_note', 'TEXT'), ('perf_excluded', 'INTEGER DEFAULT 0')]:
        if col not in have:
            con.execute(f'ALTER TABLE cases ADD COLUMN {col} {typ}')
    con.commit()
    return con


def store_reviews(con, rows, day):
    now = dt.datetime.now(TZ).isoformat(timespec='seconds')
    for r in rows:
        con.execute("""INSERT OR IGNORE INTO reviews VALUES
          (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (str(r['评价ID']), r.get('平台'), r.get('门店'), str(r.get('门店ID', '')), r.get('城市'),
                     r.get('评价时间'), day, float(r.get('星级') or 0), r.get('口味'), r.get('环境'),
                     r.get('服务'), r.get('性价比', ''), r.get('来源'), r.get('团购'),
                     1 if r.get('已回复') else 0, r.get('商家回复', ''), r.get('评价内容', ''), now))
    con.commit()


# ---------------- 门店人员名单 ----------------
def norm(name):
    s = str(name or '').strip().replace(' ', '')
    return s.replace('(', '（').replace(')', '）')


def load_roster():
    """读取门店人员名单 xlsx，返回 {规范化门店名: {...}}；文件不存在返回 {}。"""
    if not ROSTER_PATH.exists():
        return {}
    from openpyxl import load_workbook
    ws = load_workbook(ROSTER_PATH, read_only=True, data_only=True).worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    head = [str(h or '').strip() for h in rows[0]]

    def col(*names):
        for n in names:
            for i, h in enumerate(head):
                if h.startswith(n):
                    return i
        return None
    ix = {k: col(*v) for k, v in {
        'store': ('门店名称',), 'manager': ('店长姓名',), 'manager_mobile': ('店长钉钉手机号',),
        'chef': ('厨师长姓名',), 'chef_mobile': ('厨师长钉钉手机号',), 'region': ('区域',),
        'store_id': ('门店美团ID',), 'city': ('城市',),
        'backup': ('代岗人姓名',), 'backup_mobile': ('代岗人钉钉手机号',),
        'area_mgr': ('区域经理姓名',), 'area_mgr_mobile': ('区域经理钉钉手机号',),
        'area_head': ('区域总姓名',), 'area_head_mobile': ('区域总钉钉手机号',),
        'group': ('门店钉钉群名称',), 'pilot': ('是否试点',)}.items()}
    out = {}
    for row in rows[1:]:
        if not row or str(row[0] or '').strip() == '示例':
            continue
        get = lambda k: ('' if ix[k] is None or ix[k] >= len(row) or row[ix[k]] is None
                         else str(row[ix[k]]).strip())
        if not get('store'):
            continue
        info = {k: get(k) for k in ix}
        if info.get('store_id'):
            out['id:' + info['store_id'].split('.')[0]] = info      # 同名门店（如京沪两家合生汇店）按美团 ID 区分
        key = norm(info['store'])
        if key in out and out[key].get('city') != info.get('city'):
            out[key] = {**out[key], 'ambiguous': True}
        else:
            out.setdefault(key, info)
    return out


def roster_get(roster, store, store_id=''):
    sid = str(store_id or '').split('.')[0]
    if sid and ('id:' + sid) in roster:
        return roster['id:' + sid]
    info = roster.get(norm(store))
    if info and sid and (info.get('store_id') or '').split('.')[0] not in ('', sid):
        return None          # 名单里同名门店填了别的美团 ID：不是这家店，不能按名字认
    return info


def is_pilot(info):
    return str((info or {}).get('pilot') or '').strip() in ('是', '试点', 'Y', 'y', '1', 'yes', 'YES')


def live_for(info):
    """这家门店的消息是否发给真人：正式模式全部；试点模式只有试点门店。"""
    return MODE == 'live' or (MODE == 'pilot' and is_pilot(info))


def name_of_mobile(mobile):
    """手机号 → “门店 角色 姓名”，抄送时写明发给了谁。同一人管多家店时只写角色和姓名。"""
    out = []
    for v in {id(x): x for x in load_roster().values()}.values():
        for role, nk, mk in (('店长', 'manager', 'manager_mobile'), ('厨师长', 'chef', 'chef_mobile'),
                             ('区域经理', 'area_mgr', 'area_mgr_mobile'), ('区域总', 'area_head', 'area_head_mobile')):
            if (v.get(mk) or '').split('.')[0] == mobile:
                out.append(f"{v['store'] if role in ('店长', '厨师长') else ''}{role} {v.get(nk, '')}".strip())
    if not out:
        import hq
        out = [f'{role} {n}'.strip() for role, ps in hq.load_hq().items() for n, m in ps if m == mobile]
    if not out and mobile in rb.DT.mobiles:
        out = ['管理员']
    return ' / '.join(dict.fromkeys(out))


rb.DT.namer = name_of_mobile


def pilot_names(roster):
    return sorted({v['store'] for v in roster.values() if is_pilot(v)})


# ---------------- AI ----------------
def ai_classify(review, use_kb=True):
    if not AI_KEY:
        raise RuntimeError('.env 里没有配置 DASHSCOPE_API_KEY（阿里云百炼 API Key）')
    user = {k: review.get(k) for k in ('平台', '门店', '星级', '口味', '环境', '服务', '性价比',
                                       '来源', '团购', '已回复', '评价内容')}
    user_text = json.dumps(user, ensure_ascii=False)
    system = SYSTEM_PROMPT
    kb = get_kb() if use_kb else None
    allowed = None
    if kb:
        block, picked = kb.prompt_block(str(review.get('评价内容') or ''))
        allowed = {e['id'] for e in picked}
        if block:
            system = SYSTEM_PROMPT_TPL.replace('{kb_rules}', KB_RULES)
            user_text += '\n\n' + block
    done = handled_on_site(str(review.get('评价内容') or ''))
    if done:
        user_text += (f'\n\n【顾客说明现场已处理：“{done}”】回复里要承认现场已经处理，不再说“会跟进免单或重做”，'
                      '也不再请顾客私信补充经过；只说明会继续查原因、怎么防止再发生。')
    body = {'model': AI_MODEL, 'temperature': 0.2, 'response_format': {'type': 'json_object'},
            'messages': [{'role': 'system', 'content': system},
                         {'role': 'user', 'content': user_text}]}
    last = None
    for attempt in range(3):
        try:
            req = urllib.request.Request(f'{AI_BASE}/chat/completions', data=json.dumps(body).encode(),
                                         headers={'Content-Type': 'application/json',
                                                  'Authorization': f'Bearer {AI_KEY}'})
            with urllib.request.urlopen(req, timeout=60) as r:
                res = json.loads(r.read().decode())
            text = res['choices'][0]['message']['content']
            m = re.search(r'\{.*\}', text, re.S)
            data = json.loads(m.group(0) if m else text)
            res_v = validate(data, review, allowed)
            if len(res_v['reply']) > 135:                       # 超长：再请 AI 压一次，失败就保留原文
                res_v['reply'] = shorten_reply(res_v['reply']) or res_v['reply']
            return res_v, text
        except urllib.error.HTTPError as e:
            last = f'HTTP {e.code} {e.read().decode(errors="ignore")[:200]}'
            if e.code in (400, 401, 403):
                break
        except Exception as e:  # 网络抖动、JSON 不合法
            last = str(e)
        time.sleep(3 * (attempt + 1))
    raise RuntimeError(f'AI 分析失败：{last}')


_HANDLED_RX = re.compile(r'[^，。！？\s]{0,12}(重新做了|重做了|重新上了|重新给.{0,4}做|换了一份|已退菜|退了菜|当场.{0,3}退|给.{0,3}退了|免单了|已经免单)[^，。！？\s]{0,8}')


def handled_on_site(text):
    """顾客自己说现场已经重做、退菜、免单的，返回原文片段。"""
    m = _HANDLED_RX.search(text or '')
    return m.group(0) if m else ''


def shorten_reply(reply):
    """回复超过 135 字时，请 AI 压到 120 字以内（意思、菜名、措施不变）。失败返回空串。"""
    body = {'model': AI_MODEL, 'temperature': 0.2,
            'messages': [{'role': 'system', 'content': '你是餐厅的点评回复编辑。把下面这段回复压缩到 100–120 字，一段写完：'
                          '保留顾客提到的菜名和具体问题、保留每项措施的意思和语气，删掉重复和客套，不新增内容。只输出改好的回复。'},
                         {'role': 'user', 'content': reply}]}
    try:
        req = urllib.request.Request(f'{AI_BASE}/chat/completions', data=json.dumps(body).encode(),
                                     headers={'Content-Type': 'application/json', 'Authorization': f'Bearer {AI_KEY}'})
        with urllib.request.urlopen(req, timeout=60) as r:
            out = clean_reply(json.loads(r.read().decode())['choices'][0]['message']['content'].strip().strip('“”"'))
        return out if 40 <= len(out) < len(reply) else ''
    except Exception:
        return ''


def clean_reply(s):
    """回复话术兜底：去掉没替换的【】括号；品牌部明确不让用的“感谢您的宝贵意见”换成平常说法。"""
    s = re.sub(r'【?尚缺的[^】，。；]{0,12}】?', '相关信息', s)     # 参考话术里没替换的占位
    s = re.sub(r'【([^】]{1,30})】', r'\1', s).strip()
    s = re.sub(r'再次感谢您的宝贵意见[。！!]?$', '', s).strip()
    s = re.sub(r'[，,]?\s*我们会(认真|持续)(改进|跟进调整)[。！!]?$', '。', s).strip()     # 套话收尾
    s = re.sub(r'([。！!])。$', r'\1', s)
    return s.replace('感谢您的宝贵意见', '感谢您的反馈')


def validate(d, review, allowed=None):
    star = float(review.get('星级') or 0)
    cat = str(d.get('类型') or '').strip()
    cats = [c for c in (d.get('所有类型') or []) if c in CATEGORIES]
    if cat not in CATEGORIES and cat != NO_ACTION:
        cat = cats[0] if cats else '情绪发泄或无具体内容'
    if cat == NO_ACTION and star <= STAR_MUST:  # 规则兜底：3.5 星及以下必须处理
        cat = '情绪发泄或无具体内容'
    if cat != NO_ACTION and cat not in cats:
        cats.insert(0, cat)
    actions, refs, gaps = [], [], 0
    for a in [str(a).strip() for a in (d.get('整改方法') or []) if str(a).strip()][:2 if star >= 4 else 3]:
        tags = re.findall(r'[［\[]\s*(K\d{3}|待补充标准)\s*[］\]]', a)
        a = re.sub(r'\s*[［\[]\s*(K\d{3}|待补充标准)\s*[］\]]', '', a).strip()
        if '待补充标准' in tags:
            gaps += 1
            a += '（暂无企业标准）'
        # 只认这次真正给了 AI 的编号（AI 偶尔会编一个没给过的编号）
        refs += [t for t in tags if t != '待补充标准' and t not in refs and (allowed is None or t in allowed)]
        actions.append(a)
    # 引用了某类问题的品牌部办法，说明评价里有这类问题：补进“所有类型”（食品安全仍要 AI 明确判断）
    kbm = get_kb()
    for k in refs:
        e = kbm.by_id.get(k) if kbm else None
        code = next(iter(e['types']), '') if e and e['source'].startswith('品牌部') else ''
        if code[:1] in 'BCDEFG' and code in kbm_types():
            c2 = kbm.BIG_TO_CAT.get(kbm_types()[code][0], ('',))[0]
            if c2 and c2 not in cats and cat != NO_ACTION:
                cats.append(c2)
    # 引用的非品牌部条目（四色卡、运营手册）和这单的类型对不上的，不算依据（如菜品问题引用了“天花板”）
    if kbm:
        def cats_of(e):
            return {kbm.BIG_TO_CAT.get(kbm_types()[c][0], ('',))[0] for c in e['types'] if c in kbm_types()}
        refs = [k for k in refs if not (kbm.by_id.get(k) and kbm.by_id[k]['types'] and kbm.by_id[k]['source'] != '出品量化卡'
                                        and not cats_of(kbm.by_id[k]) & set(cats))]
    sev = d.get('严重程度') if d.get('严重程度') in ('高', '中', '低') else '中'
    if cat == '食品安全':
        sev = '高'
    fix = d.get('需要整改', True)
    need = not (fix is False or str(fix).strip().lower() in ('false', '否', '0'))
    if cat in ('食品安全', '疑似恶意或违规', NO_ACTION):
        need = True
    if not need:
        actions, refs, gaps, sev = [], [], 0, '低'
    elif actions and all(RECORD_RX.search(a) and not CHECK_RX.search(a) for a in actions):
        need = False                         # 只有“店长记录、汇总反馈”：不用回传
    return {
        'category': cat, 'categories': cats, 'severity': sev,
        'summary': str(d.get('问题摘要') or '')[:60],
        'actions': actions, 'reply': clean_reply(str(d.get('回复话术') or '')),
        'appeal': bool(d.get('需要申诉')) or cat == '疑似恶意或违规',
        'appeal_reason': str(d.get('申诉理由') or ''),
        'escalate': bool(d.get('需上报')) or cat == '食品安全',
        'kb_refs': refs, 'kb_gaps': gaps, 'reply_only': not need and cat != NO_ACTION,
    }


def kbm_types():
    import kb as _kb
    return _kb.TYPES


def evidence_of(kb_now, refs, cats):
    """需回传：品牌部办法里写的优先；引用了量化卡的出品问题，份量和用料类改成对照量化卡回传。"""
    if not kb_now:
        return evidence_for(cats)
    cards = [k for k in refs if k in kb_now.by_id and kb_now.by_id[k]['source'] == '出品量化卡']
    use = refs
    if cards:
        use = [k for k in refs if not (kb_now.by_id.get(k, {}).get('source', '').startswith('品牌部')
                                        and kb_now.by_id[k]['types'] & {'B10', 'B13'})]
    ev = kb_now.evidence(use, cats)
    if cards:
        ev = '；'.join(x for x in (f"对照量化卡 {'、'.join(cards)} 核对后的出品照片或称重记录", ev) if x)
    return ev or evidence_for(cats)


def deadline_for(cats, start):
    best = None
    for c in cats:
        lim = CATEGORIES.get(c, (24, ''))[0]
        t = (start.replace(hour=23, minute=59, second=0, microsecond=0) if lim == 'today'
             else start + dt.timedelta(hours=lim))
        best = t if best is None or t < best else best
    return best or start + dt.timedelta(hours=24)


def evidence_for(cats):
    seen, out = set(), []
    for c in cats:
        e = CATEGORIES.get(c, (0, ''))[1]
        e = (e or '').rstrip('。；; ')
        if e and e not in seen:
            seen.add(e)
            out.append(e)
    return '；'.join(out)


# ---------------- 消息 ----------------
def fmt_dt(t):
    return f'{t.month}/{t.day} {t:%H:%M}'


def recipients(info, category):
    """按问题类型决定发给谁：出品→厨师长；食品安全→店长+厨师长；其他→店长。返回 [(角色, 姓名, 手机号)]。
    category 可以是一个类型，也可以是全部类型：同时有出品和其他问题时，厨师长和店长都发。"""
    info = info or {}
    cats = [category] if isinstance(category, str) else list(category or [])
    mgr = ('店长', info.get('manager', ''), info.get('manager_mobile', ''))
    chef = ('厨师长', info.get('chef', ''), info.get('chef_mobile', ''))
    if '食品安全' in cats or ('出品' in cats and len(set(cats) - {'出品'}) > 0):
        return [mgr] + ([chef] if chef[2] else [])
    if set(cats) == {'出品'}:          # 调用方会传“主类型 + 全部类型”，可能重复，不能直接和 ['出品'] 比
        return [chef] if chef[2] else [mgr]
    return [mgr]


def who_for(store, roster, category='', store_id=''):
    info = roster_get(roster, store, store_id)
    if not info:
        return None, None
    return info, '、'.join(f"{store}{role} {name}".strip() for role, name, _ in recipients(info, category))


def city_of(review):
    c = str(review.get('城市') or review.get('city') or '').strip()
    return c[:-1] if c.endswith('市') else c


def store_label(review):
    c = city_of(review)
    return f"{c}·{review['门店']}" if c else review['门店']


def build_message(case, review, roster):
    cats = [case['category']] + [c for c in case.get('categories', []) if c != case['category']]
    info, who = who_for(review['门店'], roster, cats, review.get('门店ID', ''))
    name = store_label(review)
    sev_tag = {'高': '🔴 高', '中': '🟠 中', '低': '🟢 低'}[case['severity']]
    ro = case.get('reply_only')
    lines = [f"### 【{'差评待回复' if ro else '差评待处理'}】{name} · {'、'.join(cats)}"]
    if not live_for(info):
        verb = '会 @' if CHANNEL == 'group' else '私聊发给'
        tag = '非试点门店' if MODE == 'pilot' else '测试模式'
        lines.append(f"> {tag}：正式上线后{verb} {who}" if who
                     else f"> 测试模式：这家门店还不在人员名单里，补充后正式上线才能发给店长")
    elif not (info or {}).get('manager_mobile'):
        lines.append("> ⚠ 这家门店不在人员名单里（或没有店长手机号），没能通知到店长，请补充名单"
                     + ("，先 @ 管理员" if CHANNEL == 'group' else "，先发给你"))
    content = (review.get('评价内容') or '（顾客只打了星级，没有写内容）').replace('\n', ' ')
    if len(content) > 150:
        content = content[:150] + '……'
    meta = f"{review['平台']} · {review['星级']} 星 · {review.get('评价时间', '')} · 严重程度 {sev_tag}"
    if review.get('已回复'):
        meta += ' · 已回复顾客'
    if ro:                                   # 只需回复：没有具体问题，或只需记录反馈
        lines += [meta.replace(f' · 严重程度 {sev_tag}', ''), f"> {content}"]
        if case['actions']:
            lines += ['**顺手记一下**'] + [f"{i}. {a}" for i, a in enumerate(case['actions'], 1)]
        lines.append('**无需整改、无需回传**' + ('。' if review.get('已回复') else '，请今天在平台回复顾客。'))
        if not review.get('已回复') and case['reply']:
            lines.append(f"**建议回复顾客**：{case['reply']}")
        lines.append(f"编号 #{case['case_id']}")
        return f"{name}·{case['category']}", '\n\n'.join(lines), info
    lines += [meta, f"> {content}", f"**问题**：{case['summary']}", '**整改方法**']
    lines += [f"{i}. {a}" for i, a in enumerate(case['actions'], 1)]
    kb = get_kb()
    if case.get('kb_refs') and kb:
        lines.append('**依据**：' + '；'.join(f"{k} {kb.label(k)}" for k in case['kb_refs']))
    if kb and case['category'] in ('出品', '食品安全'):       # 顾客点名的菜有量化卡：直接告诉厨师长对照哪张
        text = str(review.get('评价内容') or '')
        cards = kb.dish_cards(kb.complained_first(text, kb.match_dishes(text)))
        if cards:
            lines.append('**对照量化卡**：' + '；'.join(f"{e['id']} {e['title']}" for e in cards))
    lines.append(f"**截止**：{fmt_dt(case['deadline_dt'])}　**需回传**：{case['evidence']}")
    if case['appeal']:
        lines.append(f"**⚠ 疑似恶意，请今天内向平台申诉**：{case['appeal_reason'] or '内容疑似不实或恶意攻击'}")
    if not review.get('已回复') and case['reply']:
        lines.append(f"**建议回复顾客**：{case['reply']}")
    if case['escalate']:
        lines.append('**已同时上报区域经理、区域总**')
    if case.get('recur_line'):
        lines.append(case['recur_line'])
    if CHANNEL != 'group' and card_on():
        lines.append('处理完点下方「处理完了」；做不到点「执行有困难」；引用的标准不对点「标准有误」')
    elif CHANNEL != 'group':
        lines.append(f"**处理完后，直接在这里回复**：#{case['case_id']} 原因：…… 做法：……，再发照片作证据")
        lines.append(f"**执行有困难**：回复 #{case['case_id']} 反馈 + 原因，品牌部或运营部会回复你")
    lines.append(f"编号 #{case['case_id']}")
    return f"{name}·{case['category']}", '\n\n'.join(lines), info


def group_send(title, text, at_mobiles=None):
    """自定义群机器人发群消息（加签），按手机号 @ 人。每分钟最多 20 条。"""
    import base64, hashlib, hmac, urllib.parse
    if not GROUP_WEBHOOK:
        raise RuntimeError('.env 里没有配置 DINGTALK_GROUP_WEBHOOK（群机器人地址）')
    url = GROUP_WEBHOOK
    if GROUP_SECRET:
        ts = str(round(time.time() * 1000))
        sign = base64.b64encode(hmac.new(GROUP_SECRET.encode(), f'{ts}\n{GROUP_SECRET}'.encode(),
                                         hashlib.sha256).digest()).decode()
        url += ('&' if '?' in url else '?') + f'timestamp={ts}&sign={urllib.parse.quote_plus(sign)}'
    at_mobiles = [m for m in (at_mobiles or []) if m]
    if at_mobiles:
        text += '\n\n' + ' '.join(f'@{m}' for m in at_mobiles)
    body = {'msgtype': 'markdown', 'markdown': {'title': title, 'text': text},
            'at': {'atMobiles': at_mobiles, 'isAtAll': False}}
    req = urllib.request.Request(url, data=json.dumps(body).encode(), headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=15) as r:
        res = json.loads(r.read().decode() or '{}')
    if res.get('errcode', 0) != 0:
        raise RuntimeError(f'群消息发送失败：{res}')


def card_on():
    try:
        import cards
        return cards.enabled()
    except Exception:
        return False


def send_card(case_id, title, text, mobiles, status):
    """派单用钉钉互动卡片发（私聊每人一张）。失败返回 False，由调用方改发普通消息。"""
    import cards
    try:
        uids = [rb.DT.userid(m) for m in mobiles]
        con = db_connect()
        cards.deliver(con, case_id, title, text, status, uids=uids)
        con.close()
        return True
    except Exception as e:
        log(f'  卡片发送失败，改发普通消息：{e}')
        return False


def send_case(title, text, info, category='', case_id=None, status=''):
    mobiles = [m for _, _, m in recipients(info, category) if m]
    live = live_for(info)
    use_card = CHANNEL != 'group' and case_id and card_on()
    if CHANNEL == 'group':
        at = []
        if live:
            at = mobiles or list(rb.DT.mobiles)  # 名单里没有这家店：@ 管理员
        group_send(title, text, at)
        return 'group' + (f":{','.join(at)}" if at else '')
    if live:
        if mobiles:
            if not (use_card and send_card(case_id, title, text, mobiles, status)):
                rb.DT.send('sampleMarkdown', {'title': title, 'text': text}, mobiles=mobiles)
            return ','.join(mobiles)
        # 名单里没有这家店：转给管理员，避免差评没人处理
    if not (use_card and send_card(case_id, title, text, list(rb.DT.mobiles), status)):
        rb.DT.markdown(title, text)
    return ','.join(rb.DT.mobiles)


# ---------------- 台账 ----------------
LEDGER_COLS = [('case_id', '编号'), ('city', '城市'), ('store', '门店'), ('platform', '平台'), ('star', '星级'),
               ('review_time', '评价时间'), ('category', '问题类型'), ('severity', '严重程度'),
               ('summary', '问题摘要'), ('actions', '整改方法'), ('evidence', '需回传'),
               ('deadline', '截止时间'), ('status', '状态'), ('assignee', '负责人'),
               ('appeal', '需申诉'), ('appeal_status', '申诉状态'), ('escalate', '已上报'),
               ('submitted_at', '店长提交时间'), ('manager_reply', '店长回复'), ('reply_photos', '照片数'),
               ('kb_refs', '整改依据'), ('reviewer', '验收人'), ('reviewed_at', '验收时间'), ('review_note', '验收意见'),
               ('returned_count', '退回次数'), ('overdue_count', '逾期次数'),
               ('mode', '发送模式'), ('sent_at', '发送时间'), ('content', '评价原文')]


def export_ledger(con):
    rows = con.execute("""SELECT c.*, r.city AS city FROM cases c LEFT JOIN reviews r ON r.review_id = c.review_id
                          WHERE c.status != ? ORDER BY c.case_id""", (NO_ACTION,)).fetchall()
    tmp = LEDGER_CSV.with_suffix('.csv.part')
    with open(tmp, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow([c[1] for c in LEDGER_COLS])
        for r in rows:
            vals = []
            for k, _ in LEDGER_COLS:
                v = r[k]
                if k == 'actions':
                    v = '\n'.join(f'{i}. {a}' for i, a in enumerate(json.loads(v or '[]'), 1))
                elif k in ('appeal', 'escalate'):
                    v = '是' if v else '否'
                elif k == 'reply_photos':
                    v = len(json.loads(v or '[]'))
                elif k == 'mode':
                    v = '测试' if v == 'test' else '正式'
                elif k == 'city':
                    v = (v or '')[:-1] if (v or '').endswith('市') else (v or '')
                vals.append('' if v is None else v)
            w.writerow(vals)
    tmp.replace(LEDGER_CSV)
    return len(rows)


# ---------------- 汇总 ----------------
def day_summary(con, days, label):
    ds = [d.isoformat() for d in days]
    q = ','.join('?' * len(ds))
    revs = con.execute(f"SELECT review_id, store, star FROM reviews WHERE review_date IN ({q})", ds).fetchall()
    cases = con.execute(f"""SELECT c.* FROM cases c JOIN reviews r ON r.review_id = c.review_id
                            WHERE r.review_date IN ({q})""", ds).fetchall()
    total = len(revs)
    stores = len({norm(r['store']) for r in revs})
    low = sum(1 for r in revs if r['star'] <= STAR_MUST)
    mid = sum(1 for r in revs if STAR_MUST < r['star'] <= STAR_CHECK)
    high = total - low - mid
    handled = [c for c in cases if c['status'] != NO_ACTION]
    h = len(handled)
    h_low = sum(1 for c in handled if c['star'] <= STAR_MUST)
    h_mid = h - h_low
    no_action = sum(1 for c in cases if c['status'] == NO_ACTION)
    sent = sum(1 for c in handled if c['sent_at'])
    unanalyzed = (low + mid) - len(cases)
    cats = {}
    for c in handled:
        cats[c['category']] = cats.get(c['category'], 0) + 1
    cat_txt = '，'.join(f'{k}{v}' for k, v in sorted(cats.items(), key=lambda x: -x[1]))
    if '食品安全' not in cats:
        cat_txt = (cat_txt + '，' if cat_txt else '') + '食品安全0'
    appeal = sum(1 for c in handled if c['appeal'])
    escalate = sum(1 for c in handled if c['escalate'])
    lo, hi = f'{STAR_MUST:g}', f'{STAR_MUST + 0.5:g}'
    mid_name = f'{hi}星-{STAR_CHECK:g}星' if STAR_CHECK > STAR_MUST + 0.5 else f'{STAR_CHECK:g}星'
    lines = [
        f'### 中差评处理汇总 {label}',
        f'门店数：{stores}家，总评价：{total}条，中差评：{h}条，已发送：{sent}条',
        f'问题类型：{cat_txt}',
        f'疑似恶意需申诉{appeal}条，需上报{escalate}条',
        f'{mid_name}评价：{mid}条（有具体问题{h_mid}条，无需处理{no_action}条）',
        f'> 核对：总评价{total} = {lo}星及以下{low} + {mid_name}{mid} + 5星{high}；'
        f'中差评{h} = {lo}星及以下{h_low} + {mid_name}有问题{h_mid}',
    ]
    if get_kb():
        cited = sum(1 for c in handled if (c['kb_refs'] or ''))
        gaps = sum(c['kb_gaps'] or 0 for c in handled)
        lines.append(f'知识库：{cited}条整改引用了企业标准，{gaps}条整改方法暂无企业标准（待补充）')
    if unanalyzed > 0:
        lines.append(f'⚠ 还有 {unanalyzed} 条 AI 分析失败，没有处理。重跑 ./process.sh --date {ds[0]} 可补上')
    if sent < h:
        lines.append(f'⚠ 中差评里有 {h - sent} 条还没发送。重跑同一命令可补发，已发的不会重复')
    return '\n\n'.join(lines)


# ---------------- 主流程 ----------------
def summary_text(con, days, label, title='中差评处理汇总'):
    """新流程的汇总（也给周报用）：中差评 = 3.5 星及以下 + 4–4.5 星里有具体问题的；后者进周报不单条发。"""
    if MID_MODE == 'todo':
        return day_summary(con, days, label)
    import analyze
    analyze.ensure_tables(con)
    ds = [d.isoformat() for d in days]
    q = ','.join('?' * len(ds))
    revs = con.execute(f"SELECT review_id, store, store_id, star FROM reviews WHERE review_date IN ({q})", ds).fetchall()
    total = len(revs)
    stores = len({r['store_id'] or norm(r['store']) for r in revs})
    low_ids = {r['review_id'] for r in revs if r['star'] <= STAR_MUST}
    mid_ids = {r['review_id'] for r in revs if STAR_MUST < r['star'] <= STAR_CHECK}
    high = total - len(low_ids) - len(mid_ids)
    iss = {}
    for row in con.execute(f"SELECT review_id, code FROM issues WHERE review_date IN ({q}) ORDER BY id", ds):
        iss.setdefault(row['review_id'], []).append(row['code'])
    real = lambda rid: [c for c in iss.get(rid, []) if not c.startswith('H')]
    mid_issue = {rid for rid in mid_ids if real(rid)}
    cases = {c['review_id']: c for c in con.execute(
        f"SELECT c.* FROM cases c JOIN reviews r ON r.review_id = c.review_id WHERE r.review_date IN ({q})", ds)}
    fs_mid = {rid for rid in mid_ids | (set(cases) - low_ids)
              if any(c.startswith('A') for c in iss.get(rid, []))}
    cats = {}
    for rid in low_ids | mid_issue:
        c = cases.get(rid)
        cat = (c['category'] if c and c['category'] != NO_ACTION
               else analyze.category_of(sorted(real(rid) or iss.get(rid) or ['H2'])[0]))
        cats[cat] = cats.get(cat, 0) + 1
    cat_txt = '，'.join(f'{k}{v}' for k, v in sorted(cats.items(), key=lambda x: -x[1]))
    if '食品安全' not in cats:
        cat_txt = (cat_txt + '，' if cat_txt else '') + '食品安全0'
    all_handled = [c for c in cases.values() if c['status'] != NO_ACTION]
    scope = low_ids | mid_issue | fs_mid
    handled = [c for c in all_handled if c['review_id'] in scope]       # 只统计属于中差评的待办
    legacy = len(all_handled) - len(handled)                            # 旧规则下单条发出的 4–4.5 星（无具体问题）
    weekly = len(mid_issue - {c['review_id'] for c in all_handled})     # 没有单条发过待办的，才是进周报的
    sent = sum(1 for c in handled if c['sent_at'])
    queued = sum(1 for c in handled if not c['sent_at'])
    appeal = sum(1 for c in handled if c['appeal'])
    escalate = sum(1 for c in handled if c['escalate'])
    h = len(low_ids) + len(mid_issue)
    lo = f'{STAR_MUST:g}'
    mid_name = f'{STAR_MUST + 0.5:g}星-{STAR_CHECK:g}星'
    lines = [
        f'### {title} {label}',
        f'门店数：{stores}家，总评价：{total}条，中差评：{h}条，已发待办：{sent}条'
        + (f'（待 14:00 发送 {queued} 条）' if queued else '') + f'，进周报：{weekly}条',
        f'问题类型：{cat_txt}',
        f'疑似恶意需申诉{appeal}条，需上报{escalate}条',
        f'{mid_name}评价：{len(mid_ids)}条（有具体问题{len(mid_issue)}条，无需处理{len(mid_ids) - len(mid_issue)}条）',
        f'> 核对：总评价{total} = {lo}星及以下{len(low_ids)} + {mid_name}{len(mid_ids)} + 5星{high}；'
        f'中差评{h} = {lo}星及以下{len(low_ids)} + {mid_name}有问题{len(mid_issue)}',
    ]
    if fs_mid:
        lines.append(f'其中 4 星以上涉及食品安全 {len(fs_mid)} 条，已按食品安全立即发出')
    if legacy:
        lines.append(f'另有 {legacy} 条 4–4.5 星是按旧规则单条发出的（升级到新流程之前），不计入上面的统计')
    if get_kb() and handled:
        cited = sum(1 for c in handled if (c['kb_refs'] or ''))
        gaps = sum(c['kb_gaps'] or 0 for c in handled)
        lines.append(f'知识库：{cited}条整改引用了企业标准，{gaps}条整改方法暂无企业标准（待补充）')
    unanalyzed = len(low_ids - {c['review_id'] for c in handled})
    if unanalyzed > 0:
        lines.append(f'⚠ 还有 {unanalyzed} 条 3.5 星及以下没有处理成功。重跑 ./process.sh --date {ds[0]} 可补上')
    return '\n\n'.join(lines)


def load_day(day):
    p = DATA_DIR / f'点评美团评价_{day}.json'
    if not p.exists():
        return None
    return json.loads(p.read_text(encoding='utf-8'))['评价']


def review_from_db(con, rid):
    r = con.execute('SELECT * FROM reviews WHERE review_id=?', (rid,)).fetchone()
    if not r:
        return None
    return {'评价ID': r['review_id'], '平台': r['platform'], '门店': r['store'], '门店ID': r['store_id'],
            '城市': r['city'], '评价时间': r['review_time'], '星级': r['star'], '评价内容': r['content'],
            '已回复': bool(r['replied'])}


def case_from_db(c):
    cats = json.loads(c['categories'] or '[]') or [c['category']]
    return {'case_id': c['case_id'], 'category': c['category'], 'categories': cats, 'severity': c['severity'] or '中',
            'summary': c['summary'] or '', 'actions': json.loads(c['actions'] or '[]'), 'reply': c['reply_text'] or '',
            'appeal': bool(c['appeal']), 'appeal_reason': c['appeal_reason'] or '', 'escalate': bool(c['escalate']),
            'evidence': c['evidence'] or '', 'kb_refs': [k for k in (c['kb_refs'] or '').split(',') if k],
            'reply_only': c['status'] == REPLY_ONLY}


def send_one(con, case_id, roster, stats):
    """发送一条已入库的差评（截止时间从发送时起算）。"""
    c = con.execute('SELECT * FROM cases WHERE case_id=?', (case_id,)).fetchone()
    r = review_from_db(con, c['review_id'])
    case = case_from_db(c)
    send_at = dt.datetime.now(TZ)
    case['deadline_dt'] = deadline_for(case['categories'], send_at)
    if case['reply_only'] and r.get('已回复'):          # 只需回复，而门店已经回复过：不用再发
        con.execute("UPDATE cases SET sent_at=?, sent_to='已回复，未发送' WHERE case_id=?",
                    (send_at.isoformat(timespec='seconds'), case_id))
        con.commit()
        log(f'  · #{case_id} {store_label(r)} 只需回复，门店已回复过，不发送')
        return True
    recur = (1, None, None)
    if not case['reply_only']:               # 复发：同店同问题 30 天内再次出现（只需回复的不算）
        try:
            import ledger
            recur = ledger.recurrence(con, c)
            case['recur_line'] = ledger.recur_line(*recur)
        except Exception as e:
            log(f'  复发检查失败：{e}')
    title, text, info = build_message(case, r, roster)
    try:
        to = send_case(title, text, info, [case['category']] + case['categories'],
                       case_id=None if case['reply_only'] else case_id,
                       status=f"⏳ 待处理 · 截止 {fmt_dt(case['deadline_dt'])}")
        con.execute('UPDATE cases SET sent_at=?, sent_to=?, deadline=?, recur_n=?, recur_prev=?, recur_key=?, mode=? '
                    'WHERE case_id=?',
                    (send_at.isoformat(timespec='seconds'), to, case['deadline_dt'].isoformat(timespec='minutes'),
                     recur[0], recur[1]['case_id'] if recur[1] is not None else None,
                     ledger.key_label(recur[2]) if recur[2] else None, 'live' if live_for(info) else 'test', case_id))
        con.commit()
        if recur[0] >= 2:
            recur_notice(r, case_id, case['recur_line'], live_for(info))
        if case['escalate']:
            escalate_notice(r, case_id, case, live_for(info))
        stats['sent'] += 1
        log(f'  ✓ #{case_id} {store_label(r)} {r["星级"]}星 → {case["category"]}（{case["severity"]}）已发送')
        time.sleep(3.5 if CHANNEL == 'group' else 1.2)
        return True
    except Exception as e:
        stats['failed'] += 1
        log(f'  ✗ #{case_id} 发送失败：{e}')
        return False


def escalate_notice(r, case_id, case, live=None):
    """上报：同时发给这家店的区域经理、区域总（测试模式发管理员）。门店照常处理，上报是让上级知道并跟进。"""
    try:
        import hq
        content = (r['评价内容'] or '').replace('\n', ' ')[:150]
        problem = f"**问题**：{case['summary']}\n\n" if case['summary'] else ''
        text = (f"### ⬆ 差评上报 · {store_label(r)} · {case['category']}\n\n{r['平台']} · {r['星级']} 星 · {r['评价时间']}"
                f" · 严重程度 {case['severity']}\n\n> {content}\n\n{problem}"
                f"已发给门店处理（#{case_id}），截止 {fmt_dt(case['deadline_dt'])}。请跟进门店处理，必要时到店核实。")
        hq.notify_roles([], f'差评上报 #{case_id}', text,
                        extra=hq.store_targets(r['门店'], ['区域经理', '区域总'], r.get('门店ID', '')), live=live)
    except Exception as e:
        log('  上报发送失败：', e)


def recur_notice(r, case_id, line, live=None):
    """复发抄送区域经理（测试模式发管理员）。"""
    try:
        import hq
        content = (r['评价内容'] or '').replace('\n', ' ')[:120]
        text = (f"### 🔁 复发抄送 · {store_label(r)}\n\n{r['平台']} · {r['星级']} 星 · {r['评价时间']}\n\n> {content}"
                f"\n\n{line}\n\n已发给门店处理（#{case_id}），请跟进门店为什么没管住。")
        hq.notify_roles([], f'复发抄送 #{case_id}', text, extra=hq.store_targets(r['门店'], ['区域经理'], r.get('门店ID', '')),
                        live=live)
    except Exception as e:
        log('  复发抄送失败：', e)


def food_safety_notice(con, case_id, codes):
    """食品安全知会：吃坏肚子/变质/用餐安全风险 → 行政总厨、产品研发负责人（区域经理、区域总走“差评上报”）。"""
    try:
        import hq
        c = con.execute('SELECT * FROM cases WHERE case_id=?', (case_id,)).fetchone()
        r = review_from_db(con, c['review_id'])
        risk = 'A4' in codes and not set(codes) & {'A1', 'A2', 'A3'}      # 噎呛、烫伤、过敏等用餐安全
        sick = not risk and (bool(set(codes) & {'A2', 'A3'}) or not set(codes) & {'A1'})
        roles = ['行政总厨', '产品研发负责人'] if (sick or risk) else []
        content = (r['评价内容'] or '').replace('\n', ' ')[:120]
        text = (f"### 🔴 食品安全知会 · {store_label(r)}\n\n{r['平台']} · {r['星级']} 星 · {r['评价时间']}\n\n> {content}"
                f"\n\n**问题**：{c['summary']}\n\n已发给门店店长、厨师长处理（#{case_id}）。"
                + ('\n\n请评估这道菜（尤其儿童餐）是否要调整做法或增加提示，例如切小块、去骨去核、上桌提醒温度；'
                   '门店先对带孩子的桌主动提醒。' if risk else
                   '\n\n请判断是否涉及同批次食材或供应商，需要其他门店一起排查。' if sick
                   else '\n\n请作为下次到店抽查的重点（帽子、头套、操作规范）。'))
        if roles:                                      # 区域经理、区域总已经收到“差评上报”，这里只知会行政总厨、研发
            hq.notify_roles(roles, f'食品安全知会 #{case_id}', text, live=(c['mode'] == 'live'))
    except Exception as e:
        log('  食品安全知会发送失败：', e)


def send_queued(con, roster, stats, limit):
    since = (dt.datetime.now(TZ) - dt.timedelta(days=QUEUE_DAYS)).isoformat(timespec='seconds')
    rows = con.execute("SELECT case_id FROM cases WHERE sent_at IS NULL AND status IN ('待处理', '仅回复') AND created_at >= ? "
                       "ORDER BY star, case_id", (since,)).fetchall()
    log(f'待发送的差评：{len(rows)} 条')
    for row in rows[:limit]:
        send_one(con, row['case_id'], roster, stats)


def check_roster():
    """上线前检查名单：试点门店的人员手机号是否填全、能否在钉钉里找到。不发任何消息。"""
    roster = load_roster()
    if not roster:
        print(f'没有找到人员名单 {ROSTER_PATH}')
        return 1
    stores = {id(v): v for v in roster.values()}.values()
    pilots = [v for v in stores if is_pilot(v)]
    print(f'当前模式：{ {"live": "正式", "pilot": "试点"}.get(MODE, "测试")}　名单门店 {len(stores)} 家，'
          f'试点门店 {len(pilots)} 家：{"、".join(v["store"] for v in pilots) or "无"}')
    bad = 0
    for v in (pilots if MODE != 'live' else stores):
        print(f'\n【{v.get("city", "")} {v["store"]}】美团ID {v.get("store_id") or "（未填，同名门店会认错）"}')
        for role, nk, mk in (('店长', 'manager', 'manager_mobile'), ('厨师长', 'chef', 'chef_mobile'),
                             ('区域经理', 'area_mgr', 'area_mgr_mobile'), ('区域总', 'area_head', 'area_head_mobile')):
            name, mob = v.get(nk, ''), (v.get(mk) or '').split('.')[0]
            if not mob:
                print(f'  ✗ {role} {name}：没填手机号' + ('（出品问题会改发店长）' if role == '厨师长' else ''))
                bad += role != '厨师长'
                continue
            try:
                rb.DT.userid(mob)
                print(f'  ✓ {role} {name} {mob[:3]}****{mob[-4:]}：钉钉能找到')
            except Exception as e:
                print(f'  ✗ {role} {name} {mob[:3]}****{mob[-4:]}：{e}')
                bad += 1
    try:
        import hq
        h = {r: [n for n, m in ps if n and m] for r, ps in hq.load_hq().items() if r in hq.ROLES}
        h = {r: ns for r, ns in h.items() if ns}
        print('\n【总部人员】' + ('；'.join(f'{r} {"、".join(ns)}' for r, ns in h.items()) if h else '没有填')
              + '（试点期间，试点门店的上报、复发、食品安全知会会发给他们；周报等汇总仍发管理员）')
    except Exception as e:
        print('总部人员表读取失败：', e)
    print('\n' + ('全部正常，可以开始试点。' if not bad else f'有 {bad} 处问题，请改好名单再检查。'))
    return 1 if bad else 0


def main():
    if '--check-roster' in sys.argv:
        sys.exit(check_roster())
    ap = argparse.ArgumentParser()
    ap.add_argument('--date', '-d', default='')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--limit', type=int, default=int(ENV.get('MAX_SEND_PER_RUN') or 40))
    ap.add_argument('--resend', action='store_true')
    ap.add_argument('--no-notify', action='store_true')
    ap.add_argument('--queue', action='store_true', help='早上：分析 + 食品安全立即发，其余排队到下午发')
    ap.add_argument('--send-queued', action='store_true', help='下午：发送排队的差评 + 每日汇总')
    opt, _ = ap.parse_known_args()  # 忽略只给下载用的参数（如 --platform）

    days, label = rb.resolve_range(opt.date)
    roster = load_roster()
    log(f'处理范围：{label}　模式：{ {"live": "正式", "pilot": "试点"}.get(MODE, "测试")}　'
        f'发送到：{"钉钉群" if CHANNEL == "group" else "私聊"}　'
        f'人员名单：{"已加载 " + str(len(roster)) + " 家门店" if roster else "未配置"}'
        + ('　（早上：只发食品安全，其余下午发）' if opt.queue else '') + ('　（下午：发送排队的差评）' if opt.send_queued else ''))
    if MODE in ('live', 'pilot') and not roster:
        raise RuntimeError(f'正式/试点模式需要门店人员名单，没有找到 {ROSTER_PATH}')
    if MODE == 'pilot':
        if not pilot_names(roster):
            raise RuntimeError('试点模式：人员名单里没有“是否试点门店”填“是”的门店')
        log(f'试点门店：{"、".join(pilot_names(roster))}（其他门店发给管理员）')

    con = db_connect()
    stats = {'total': 0, 'candidates': 0, 'handled': 0, 'no_action': 0, 'sent': 0, 'skipped_dup': 0, 'queued': 0,
             'weekly': 0, 'failed': 0, 'cats': {}, 'appeal': 0, 'escalate': 0, 'missing_days': []}
    sent_left = opt.limit
    now = dt.datetime.now(TZ)

    if opt.send_queued:
        send_queued(con, roster, stats, opt.limit)
        export_ledger(con)
        days = [d for d in days if load_day(d.isoformat()) is not None] or days
        return daily_notify(con, opt, days, label, stats)

    import analyze
    for day in [d.isoformat() for d in days]:
        rows = load_day(day)
        if rows is None:
            stats['missing_days'].append(day)
            log(f'{day}：没有找到评价文件，先运行 ./run.sh --date {day} 下载')
            continue
        stats['total'] += len(rows)
        if not opt.dry_run:
            store_reviews(con, rows, day)
            parts = analyze.extract_rows(con, rows, day) if MID_MODE != 'todo' else {}
        else:
            parts = {}
        fs_ids = set()
        for r in rows:
            codes = (analyze.codes_of(parts.get(str(r['评价ID']))) if parts
                     else kbmod.detect_types(str(r.get('评价内容') or '')))
            if set(codes) & analyze.FOOD_SAFETY:
                fs_ids.add(str(r['评价ID']))
        if MID_MODE == 'todo':
            cands = [r for r in rows if float(r.get('星级') or 0) <= STAR_CHECK]
        else:
            cands = [r for r in rows if float(r.get('星级') or 0) <= STAR_MUST or str(r['评价ID']) in fs_ids]
            stats['weekly'] += sum(1 for r in rows if STAR_MUST < float(r.get('星级') or 0) <= STAR_CHECK
                                   and str(r['评价ID']) not in fs_ids
                                   and any(not c.startswith('H') for c in analyze.codes_of(parts.get(str(r['评价ID'])))))
        stats['candidates'] += len(cands)
        log(f'{day}：{len(rows)} 条评价，{len(cands)} 条发待办'
            + (f'（{STAR_MUST:g} 星及以下 + 食品安全）' if MID_MODE != 'todo' else f'（{STAR_CHECK} 星及以下由 AI 判断）'))

        for r in sorted(cands, key=lambda x: float(x.get('星级') or 0)):
            rid = str(r['评价ID'])
            old = con.execute('SELECT case_id, status, sent_at FROM cases WHERE review_id=?', (rid,)).fetchone()
            if old and not opt.resend and (old['sent_at'] or old['status'] == NO_ACTION):
                stats['skipped_dup'] += 1
                continue
            try:
                res, raw = ai_classify(r)
            except Exception as e:
                stats['failed'] += 1
                log(f'  ✗ {r["门店"]} {r["星级"]}星：{e}')
                if 'API Key' in str(e) or 'HTTP 401' in str(e) or 'HTTP 403' in str(e):
                    raise
                continue
            urgent = rid in fs_ids or res['category'] == '食品安全'
            if urgent and res['category'] != '食品安全':
                res['category'] = '食品安全'
                res['categories'] = ['食品安全'] + [c for c in res['categories'] if c != '食品安全']
                res['severity'], res['escalate'] = '高', True
            if res['category'] == NO_ACTION:
                stats['no_action'] += 1
                if not opt.dry_run and not old:
                    con.execute("""INSERT INTO cases(review_id, store, platform, star, review_time, content,
                        category, status, ai_model, ai_raw, created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                                (rid, r['门店'], r['平台'], r['星级'], r.get('评价时间'), r.get('评价内容'),
                                 NO_ACTION, NO_ACTION, AI_MODEL, raw, now.isoformat(timespec='seconds')))
                    con.commit()
                continue

            stats['handled'] += 1
            stats['cats'][res['category']] = stats['cats'].get(res['category'], 0) + 1
            stats['appeal'] += res['appeal']
            stats['escalate'] += res['escalate']
            ddl = deadline_for(res['categories'], now)
            info, who = who_for(r['门店'], roster, [res['category']] + res['categories'], r.get('门店ID', ''))
            kb_now = get_kb()
            case = {**res, 'deadline_dt': ddl, 'evidence': ('无需回传' if res['reply_only']
                                                             else evidence_of(kb_now, res['kb_refs'], res['categories']))}

            if opt.dry_run:
                case['case_id'] = '预览'
                title, text, _ = build_message(case, r, roster)
                print('\n' + '─' * 60 + ('\n【下午 14:00 发送】' if not urgent and MID_MODE != 'todo' else '') + '\n' + text)
                continue

            fields = (r['门店'], r['平台'], r['星级'], r.get('评价时间'), r.get('评价内容'), res['category'],
                      json.dumps(res['categories'], ensure_ascii=False), res['severity'], res['summary'],
                      json.dumps(res['actions'], ensure_ascii=False), case['evidence'], res['reply'],
                      int(res['appeal']), res['appeal_reason'], int(res['escalate']),
                      ddl.isoformat(timespec='minutes'), REPLY_ONLY if res['reply_only'] else '待处理', (info or {}).get('manager', ''), 'live' if live_for(info) else 'test',
                      '待申诉' if res['appeal'] else '', AI_MODEL, raw)
            if old:
                con.execute("""UPDATE cases SET store=?, platform=?, star=?, review_time=?, content=?, category=?,
                    categories=?, severity=?, summary=?, actions=?, evidence=?, reply_text=?, appeal=?,
                    appeal_reason=?, escalate=?, deadline=?, status=?, assignee=?, mode=?, appeal_status=?,
                    ai_model=?, ai_raw=? WHERE review_id=?""", fields + (rid,))
                case_id = old['case_id']
                con.execute('UPDATE cases SET sent_at=NULL, created_at=? WHERE case_id=?',
                            (now.isoformat(timespec='seconds'), case_id))
            else:
                cur = con.execute("""INSERT INTO cases(store, platform, star, review_time, content, category,
                    categories, severity, summary, actions, evidence, reply_text, appeal, appeal_reason,
                    escalate, deadline, status, assignee, mode, appeal_status, ai_model, ai_raw, review_id,
                    created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                                  fields + (rid, now.isoformat(timespec='seconds')))
                case_id = cur.lastrowid
            con.execute('UPDATE cases SET kb_refs=?, kb_gaps=? WHERE case_id=?',
                        (','.join(res['kb_refs']), res['kb_gaps'], case_id))
            con.commit()

            if opt.queue and not urgent:
                stats['queued'] += 1
                log(f'  · #{case_id} {store_label(r)} {r["星级"]}星 → {res["category"]}：已排队，下午发送')
                continue
            if sent_left <= 0:
                log(f'  · #{case_id} 已记入台账，本次发送数量已达上限 {opt.limit}，未发送')
                continue
            if send_one(con, case_id, roster, stats):
                sent_left -= 1
                if urgent:
                    food_safety_notice(con, case_id, analyze.codes_of(parts.get(rid)))

    if opt.dry_run:
        log(f'预览结束：{stats["handled"]} 条需处理，{stats["no_action"]} 条无需处理'
            + (f'，{stats["weekly"]} 条 4–4.5 星小问题进周报' if MID_MODE != 'todo' else '') + '。未发送。')
        return
    if MID_MODE != 'todo':
        try:
            import escalate
            n = escalate.run(con)
            if n:
                log(f'累计升级：发出 {n} 条')
        except Exception as e:
            log('累计升级检查失败：', e)
    n_ledger = export_ledger(con)
    log(f'✓ 完成：需处理 {stats["handled"]} 条，已发送 {stats["sent"]} 条'
        + (f'，排队下午发 {stats["queued"]} 条' if opt.queue else '')
        + (f'，4–4.5 星小问题进周报 {stats["weekly"]} 条' if MID_MODE != 'todo' else
           f'，4–4.5 星无需处理 {stats["no_action"]} 条')
        + f'，跳过已处理 {stats["skipped_dup"]} 条，失败 {stats["failed"]} 条')
    log(f'  执行台账：{LEDGER_CSV}（共 {n_ledger} 条）')
    if opt.queue:
        return              # 汇总等下午发完再发
    daily_notify(con, opt, days, label, stats)


def daily_notify(con, opt, days, label, stats):
    if opt.no_notify or not (stats['total'] or stats['missing_days'] or opt.send_queued):
        return
    txt = summary_text(con, days, label)
    if stats['missing_days']:
        txt += f"\n\n⚠ 缺少评价文件：{'、'.join(stats['missing_days'])}"
    if MODE == 'pilot':
        txt += f"\n\n> 试点模式：只有试点门店（{'、'.join(pilot_names(load_roster()))}）发给了店长，其他门店发给管理员"
    elif MODE != 'live':
        txt += ('\n\n> 测试模式：没有 @ 店长' if CHANNEL == 'group'
                else '\n\n> 测试模式：差评消息只私聊发给了管理员，没有发给店长')
    try:
        import tracker
        txt += '\n\n' + tracker.exec_section(con)
        if tracker.supervise_send('中差评处理汇总', txt):
            return
    except Exception as e:
        log('执行情况统计或发监督群失败：', e)
    if CHANNEL == 'group':
        try:
            group_send('中差评处理汇总', txt)
        except Exception as e:
            log('汇总发群失败：', e)
            rb.ding('中差评处理汇总', txt)
    else:
        rb.ding('中差评处理汇总', txt)


def run():
    (BASE / 'logs').mkdir(exist_ok=True)
    lock = open(BASE / '.process.lock', 'w')
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        log('已有一个处理任务在运行，本次跳过')
        sys.exit(0)
    try:
        main()
    except Exception as e:
        log('✗', e)
        if '--dry-run' not in sys.argv and '--no-notify' not in sys.argv:
            rb.ding('中差评处理失败', f'### ❌ 中差评处理失败\n\n{e}\n\n可在服务器执行 `./process.sh` 重试')
        sys.exit(1)


if __name__ == '__main__':
    run()
