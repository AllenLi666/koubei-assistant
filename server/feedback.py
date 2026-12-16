#!/usr/bin/env python3
"""
门店执行反馈：店长执行整改遇到困难时提出，由品牌部或运营部回复、决定。

店长（私聊机器人，或点钉钉卡片上的“执行有困难”后补一句话）：
  #379 反馈 这批牛腩本身就柴        也认“有困难”“做不到”“需要支持”
  反馈 店里电子秤坏了               不针对某一单的反馈

分类和负责人（店长不用选，系统按内容分；负责人回复时可以改）：
  来货问题、缺工具或人手            → 运营总（私聊）+ 监督群
  方法或标准不对、菜品配方问题、
  不是这个问题、其他                → 品牌部（监督群）

负责人（监督群里 @大树口碑助手，或运营总、品牌总、管理员私聊机器人）：
  #379 延期 3天        截止时间往后推（也可写“延期 12小时”），重新计时
  #379 改为 ……        换成店里做得到的要求，至少给 24 小时
  #379 回复 ……        只回复说明（如不同意，请照原要求做）
  F12 回复 ……         按反馈编号回复（不针对某一单的反馈用这个）

规则：提了反馈不暂停截止时间，店长能做的部分先做；反馈不扣绩效分。
3 天没人回复会提醒负责人；每周一“门店反馈清单”发品牌部、品牌总、运营总。
"""

import datetime as dt
import re

KINDS = [  # (类型, 负责人, 关键词)
    ('来货问题', '运营总', r'来货|到货|供应商|送来|送的|这批|批次|原料|食材本身|本身就|进货|配送|规格不对|货不对'),
    ('缺工具或人手', '运营总', r'没有.{0,6}(秤|工具|设备|量勺|模具|机器|冰箱|锅)|(秤|工具|设备|冰箱|机器|空调).{0,4}(坏|没有|不够)'
                         r'|人手|人不够|缺人|人少|忙不过来|排班|招不到'),
    ('菜品配方问题', '品牌总', r'配方|本来就|按标准做就是|做法就是|菜品设计|研发'),
    ('方法或标准不对', '品牌总', r'标准|量化卡|克数|方法|要求不合理|做不了这么|不现实|规定'),
    ('不是这个问题', '品牌总', r'不是本店|隔壁|没来过|不是我们|判断错|理解错|顾客说的不是|不是这个问题|没有这回事'),
]
OWNER_TEXT = {'运营总': '运营总', '品牌总': '品牌部'}
RX_FEEDBACK = re.compile(r'^\s*(?:反馈|执行有困难|有困难|做不到|需要支持)\s*[:：，,]?\s*(.*)$', re.S)
RX_DECIDE = re.compile(r'^\s*#\s*(\d+)\s*(延期|改为|改成|回复)\s*[:：]?\s*(.*)$', re.S)
RX_FB_REPLY = re.compile(r'^\s*[Ff]\s*(\d+)\s*(?:回复)?\s*[:：]?\s*(.+)$', re.S)
REMIND_DAYS = 3


def ensure(con):
    con.execute('''CREATE TABLE IF NOT EXISTS store_feedback(
        id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER, store TEXT, kind TEXT, owner TEXT, content TEXT,
        who TEXT, mobile TEXT, created_at TEXT, status TEXT DEFAULT '待回复', decision TEXT, reply TEXT,
        replier TEXT, replied_at TEXT, reminded_at TEXT)''')
    con.commit()


def classify(text):
    for kind, owner, rx in KINDS:
        if re.search(rx, text or ''):
            return kind, owner
    return '其他', '品牌总'


def add(con, case, store, content, who, mobile, created_at):
    ensure(con)
    kind, owner = classify(content)
    cur = con.execute('INSERT INTO store_feedback(case_id, store, kind, owner, content, who, mobile, created_at) '
                      'VALUES (?,?,?,?,?,?,?,?)', (case['case_id'] if case else None, store, kind, owner, content,
                                                    who, mobile, created_at))
    con.commit()
    return cur.lastrowid, kind, owner


def open_for_case(con, case_id):
    ensure(con)
    return con.execute("SELECT * FROM store_feedback WHERE case_id=? AND status='待回复' ORDER BY id", (case_id,)).fetchall()


def latest_for_case(con, case_id):
    ensure(con)
    return con.execute('SELECT * FROM store_feedback WHERE case_id=? ORDER BY id DESC LIMIT 1', (case_id,)).fetchone()


def close(con, ids, decision, reply, replier, at):
    for i in ids:
        con.execute("UPDATE store_feedback SET status='已回复', decision=?, reply=?, replier=?, replied_at=? WHERE id=?",
                    (decision, reply, replier, at, i))
    con.commit()


def parse_delay(text):
    """“3天”“12小时”“2天半” → timedelta；认不出返回 None。"""
    m = re.match(r'\s*(\d+(?:\.\d+)?)\s*(天|日|小时|h|H)(半)?', text or '')
    if not m:
        return None
    n = float(m.group(1)) + (0.5 if m.group(3) else 0)
    td = dt.timedelta(days=n) if m.group(2) in ('天', '日') else dt.timedelta(hours=n)
    return td if dt.timedelta(hours=1) <= td <= dt.timedelta(days=30) else None


def due_reminders(con, now):
    """超过 REMIND_DAYS 天没人回复、且今天还没提醒过的反馈。"""
    ensure(con)
    rows = con.execute("SELECT * FROM store_feedback WHERE status='待回复' ORDER BY id").fetchall()
    out = []
    for r in rows:
        made = dt.datetime.fromisoformat(r['created_at'])
        if made.tzinfo is None:
            made = made.replace(tzinfo=now.tzinfo)
        if now - made < dt.timedelta(days=REMIND_DAYS):
            continue
        if r['reminded_at'] and r['reminded_at'][:10] == now.date().isoformat():
            continue
        out.append(r)
    return out


def week_rows(con, d0, d1):
    ensure(con)
    return con.execute('SELECT * FROM store_feedback WHERE substr(created_at,1,10) BETWEEN ? AND ? ORDER BY id',
                       (d0.isoformat(), d1.isoformat())).fetchall()


def pending_rows(con):
    ensure(con)
    return con.execute("SELECT * FROM store_feedback WHERE status='待回复' ORDER BY id").fetchall()


def write_xlsx(rows, pending, path, label):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = '本周反馈'
    cols = ['反馈编号', '单号', '门店', '类型', '负责人', '店长反馈', '反馈人', '反馈时间', '状态', '处理决定', '回复内容',
            '回复人', '回复时间']
    widths = [9, 8, 22, 13, 8, 40, 14, 17, 8, 10, 40, 10, 17]

    def fill(sheet, data):
        sheet.append(cols)
        for c, w in zip(sheet[1], widths):
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = PatternFill('solid', fgColor='1F4E79')
            sheet.column_dimensions[c.column_letter].width = w
        for r in data:
            sheet.append([f"F{r['id']}", f"#{r['case_id']}" if r['case_id'] else '', r['store'], r['kind'],
                          OWNER_TEXT.get(r['owner'], r['owner']), r['content'], r['who'],
                          (r['created_at'] or '')[:16].replace('T', ' '), r['status'], r['decision'] or '',
                          r['reply'] or '', r['replier'] or '', (r['replied_at'] or '')[:16].replace('T', ' ')])
            if r['status'] == '待回复':
                sheet.cell(sheet.max_row, 9).fill = PatternFill('solid', fgColor='FCE4D6')
        for row in sheet.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical='top')
        sheet.freeze_panes = 'A2'

    fill(ws, rows)
    fill(wb.create_sheet('全部待回复'), pending)
    st = wb.create_sheet('按类型')
    st.append(['类型', '负责人', '本周反馈', '其中待回复', '涉及门店'])
    for kind, owner, _ in KINDS + [('其他', '品牌总', '')]:
        rs = [r for r in rows if r['kind'] == kind]
        st.append([kind, OWNER_TEXT.get(owner, owner), len(rs), sum(r['status'] == '待回复' for r in rs),
                   '、'.join(sorted({r['store'] for r in rs if r['store']}))])
    for c, w in zip(st[1], [16, 10, 10, 12, 60]):
        c.font = Font(bold=True)
        st.column_dimensions[c.column_letter].width = w
    ws2 = wb.create_sheet('说明')
    for line in (__doc__ or '').strip().splitlines():
        ws2.append([line])
    ws2.column_dimensions['A'].width = 100
    wb.save(path)


def summary(rows, pending, label, fname):
    if not rows and not pending:
        return ''
    by = {}
    for r in rows:
        by[r['kind']] = by.get(r['kind'], 0) + 1
    stores = {}
    for r in rows:
        if r['store']:
            stores[r['store']] = stores.get(r['store'], 0) + 1
    lines = [f'#### 门店反馈清单 {label}',
             f'本周门店反馈 {len(rows)} 条：' + ('，'.join(f'{k} {v}' for k, v in sorted(by.items(), key=lambda x: -x[1])) or '无')]
    if pending:
        lines.append(f'**还没回复 {len(pending)} 条**：' + '；'.join(
            f"F{r['id']} {r['store'] or ''} {r['kind']}（{OWNER_TEXT.get(r['owner'], r['owner'])}）" for r in pending[:8])
            + ('……' if len(pending) > 8 else ''))
    many = [f'{s} {n} 条' for s, n in sorted(stores.items(), key=lambda x: -x[1]) if n >= 2]
    if many:
        lines.append('**反馈较多的门店**：' + '、'.join(many[:5]))
    lines.append(f'明细见表格：{fname}')
    return '\n\n'.join(lines)
