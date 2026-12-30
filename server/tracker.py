#!/usr/bin/env python3
"""
大树口碑助手 · 第二期：执行追踪

流程：
  派发（phase1，私聊店长）→ 店长在私聊里回复“#编号 + 执行情况”，可附照片
  → 自动转到监督群（只有老板和品牌部，机器人「大树口碑助手」在群里）
  → 品牌部在监督群里 @大树口碑助手 “#编号 通过” 或 “#编号 退回 原因”
  → 退回的私聊通知店长，重新计时
  → 逾期：截止前 2 小时提醒店长；逾期提醒店长；超 24 小时通知区域经理；
    超 48 小时通知区域总；超 72 小时在监督群列出

测试模式（DISPATCH_MODE=test）：本该发给店长、区域经理、区域总的消息，都发给管理员
（DINGTALK_NOTIFY_MOBILES），并注明正式上线后发给谁；管理员可以代任何门店回复。

用法：
  ./track.sh listen                常驻运行：接收钉钉消息 + 每 10 分钟检查逾期（由系统服务启动）
  ./track.sh tick                  立即检查一次逾期
  ./track.sh 状态 379              查看 #379 的全部记录
  ./track.sh 模拟回复 379 内容     不经过钉钉，模拟店长回复（排查问题用）
  ./track.sh 模拟逾期 379 25       把 #379 的截止时间改到 25 小时前，再检查一次（测试升级用）
  ./track.sh 待验收                列出已提交、待品牌部验收的
  ./track.sh 从现在开始追踪        之前派发的差评（比如测试发的）不再提醒，正式上线前执行一次
  ./track.sh 模拟点击 379 hard     不经过钉钉，模拟店长点卡片按钮（done/hard/wrong）
  ./track.sh 测试卡片 379          把 #379 用卡片发给管理员（试按钮用，不改这一单的状态）

门店执行反馈（店长“#379 反馈 原因”，品牌部/运营总“#379 延期 3天”“#379 改为 ……”“#379 回复 ……”）见 feedback.py；
钉钉互动卡片见 cards.py。
"""

import datetime as dt
import json
import re
import sys
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import review_bot as rb  # noqa: E402
import phase1 as p1      # noqa: E402
import feedback as fb    # noqa: E402
import cards             # noqa: E402

ENV, log, TZ, DT = rb.ENV, rb.log, rb.TZ, rb.DT
PHOTO_DIR = p1.DATA_DIR / 'photos'

REMIND_BEFORE_H = float(ENV.get('REMIND_BEFORE_HOURS') or 2)
ESC_H = [float(x) for x in (ENV.get('ESCALATE_HOURS') or '24,48,72').split(',')]
QUIET = tuple(int(x) for x in (ENV.get('QUIET_HOURS') or '22,8').split(','))   # 22 点到 8 点不发提醒
REVIEWER_MOBILES = [m.strip() for m in (ENV.get('DINGTALK_REVIEWER_MOBILES') or '').split(',') if m.strip()]
FORWARD_WAIT = float(ENV.get('FORWARD_WAIT_SECONDS') or 300)   # 店长停止发送多少秒后合并转发
OPEN = ('待处理', '已退回')


def now():
    return dt.datetime.now(TZ)


def ts():
    return now().isoformat(timespec='seconds')


def parse_dt(s):
    d = dt.datetime.fromisoformat(s)
    return d if d.tzinfo else d.replace(tzinfo=TZ)


# ---------------- 基础 ----------------
def con_():
    return p1.db_connect()


def kv_get(con, k):
    r = con.execute('SELECT value FROM kv WHERE key=?', (k,)).fetchone()
    return r[0] if r else None


def kv_set(con, k, v):
    con.execute('INSERT OR REPLACE INTO kv(key, value) VALUES (?,?)', (k, v))
    con.commit()


def event(con, case_id, typ, actor, content=''):
    con.execute('INSERT INTO events(case_id, ts, type, actor, content) VALUES (?,?,?,?,?)',
                (case_id, ts(), typ, actor, content))
    con.commit()


def admins():
    return list(DT.mobiles)


def reviewers():
    return REVIEWER_MOBILES or admins()


def roster_info(case):
    """按差评对应门店的美团 ID 找人员（同名门店不混）。"""
    r = con_().execute('SELECT store_id FROM reviews WHERE review_id=?', (case['review_id'],)).fetchone()
    return p1.roster_get(p1.load_roster(), case['store'], r[0] if r else '') or {}


def store_label(con, case):
    r = con.execute('SELECT city FROM reviews WHERE review_id=?', (case['review_id'],)).fetchone()
    city = (r[0] if r else '') or ''
    city = city[:-1] if city.endswith('市') else city
    return f'{city}·{case["store"]}' if city else case['store']


def known_mobiles():
    """本程序可能遇到的所有人：管理员、品牌部、名单里的店长/代岗/区域经理/区域总。"""
    ms = set(admins()) | set(reviewers())
    for info in p1.load_roster().values():
        for k in ('manager_mobile', 'backup_mobile', 'area_mgr_mobile', 'area_head_mobile'):
            if info.get(k):
                ms.add(info[k])
    return ms


def mobile_of(uid):
    m = DT.mobile_of(uid)
    if m:
        return m
    for mob in known_mobiles():   # 预先把已知手机号换成 userId，建立反查表
        try:
            DT.userid(mob)
        except Exception as e:
            log('手机号查钉钉用户失败：', mob[:3] + '****', e)
    return DT.mobile_of(uid)


# ---------------- 发送 ----------------
def supervision_conv():
    return kv_get(con_(), 'supervision_conv') or ENV.get('SUPERVISION_CONVERSATION_ID', '')


def supervise_send(title, text, images=()):
    """发到监督群（老板 + 品牌部）。没绑定时返回 False，由调用方决定怎么办。"""
    cid = supervision_conv()
    if not cid:
        return False
    DT.group_send(cid, 'sampleMarkdown', {'title': title, 'text': text})
    for png in images:
        DT.group_send(cid, 'sampleImageMsg', {'photoURL': DT.upload_image(png)})
    return True


def to_supervision(title, text, images=()):
    """发监督群；没绑定或失败就私聊管理员并提醒绑定。"""
    try:
        if supervise_send(title, text, images):
            return 'group'
    except Exception as e:
        log('发监督群失败，改为私聊管理员：', e)
    DT.markdown(title, text + '\n\n> 监督群还没绑定：在监督群里 @大树口碑助手 发送“绑定监督群”')
    for png in images:
        DT.image(png)
    return 'admin'


def notify_person(role_name, mobile, title, text, who_desc='', info=None):
    """发给店长 / 区域经理 / 区域总。测试模式（试点模式下的非试点门店）或没有手机号时发给管理员。"""
    live = p1.live_for(info) if info is not None else p1.MODE == 'live'
    if live and mobile:
        DT.markdown(title, text, mobiles=[mobile])
        return mobile
    if live:
        text = f'> ⚠ 人员名单里没有{role_name}的手机号，先发给你\n\n' + text
    else:
        tag = '非试点门店' if p1.MODE == 'pilot' else '测试模式'
        text = f'> {tag}：正式上线后发给 {who_desc or role_name}\n\n' + text
    DT.markdown(title, text)
    return ','.join(admins())


def case_brief(con, c):
    acts = json.loads(c['actions'] or '[]')
    content = (c['content'] or '（只打了星级）').replace('\n', ' ')
    content = content[:80] + ('……' if len(content) > 80 else '')
    return (f"{store_label(con, c)} · {c['category']} · {c['platform']} {c['star']} 星\n\n"
            f"> {content}\n\n**整改要求**：" + '；'.join(acts))


# ---------------- 收到消息 ----------------
HELP_MANAGER = ('**怎么回复差评处理情况**\n\n'
                '1. 直接回复：#编号 原因：…… 做法：……，例如“#379 原因：装盘没称重 做法：已按量化卡称重纠正”\n\n'
                '2. 照片：先发文字，再直接发照片，会自动归到刚才那条\n\n'
                '3. 发“待办”查看你还没处理的差评\n\n'
                '4. 对绩效扣分有异议：#编号 绩效申诉 原因，例如“#379 绩效申诉 这位顾客去的是隔壁店”\n\n'
                '5. 引用的标准不对：#编号 标准有误 K编号 原因，例如“#379 标准有误 K176 克数和量化卡对不上”\n\n'
                '6. 执行有困难（来货、缺工具人手、方法不对等）：#编号 反馈 原因，例如“#379 反馈 这批牛腩本身就柴”。'
                '品牌部或运营部会回复你；截止时间不变，能做的部分请先做')
HELP_REVIEWER = ('**监督群可用的指令**（先 @大树口碑助手）\n\n'
                 '- #379 通过\n\n- #379 退回 原因\n\n- #379：查看详情\n\n- 待验收：列出已提交、待验收的\n\n'
                 '- #379 剔除 原因：这一单不计入门店绩效（处理门店申诉）\n\n- #379 不剔除 原因：驳回门店申诉\n\n'
                 '- #379 标准有误 K176 原因：这一单引用的知识库条目不对，下周一进知识库待补清单\n\n'
                 '- 回复门店反馈：#379 延期 3天 ／ #379 改为 新的要求 ／ #379 回复 说明 ／ F12 回复 说明\n\n'
                 '- 待回复反馈：列出门店提的、还没人回复的反馈\n\n'
                 '- 绑定监督群：把当前群设为监督群（只需一次）')


KB_FEEDBACK_RX = re.compile(r'^\s*(?:标准有误|标准不对|依据有误|依据不对)\s*(.*)$', re.S)


def kb_feedback(con, case, rest, who, role):
    """记录“这一单引用的知识库条目不对”。下周一的知识库待补清单里列为“条目有误”。返回回复给发消息人的话。"""
    import hashlib
    refs = [k for k in (case['kb_refs'] or '').split(',') if k]
    ids = list(dict.fromkeys(re.findall(r'K\d{3}', (rest or '').upper())))
    reason = re.sub(r'[Kk]\d{3}', '', rest or '').strip(' ，,、：:；;。')
    if not ids:
        if len(refs) == 1:
            ids = refs
        else:
            tip = ('这一单引用了 ' + '、'.join(refs) + '，') if refs else ''
            return f'请写明是哪一条标准，{tip}例如“#{case["case_id"]} 标准有误 {refs[0] if refs else "K176"} 原因”'
    if not reason:
        return f'请写上原因，例如“#{case["case_id"]} 标准有误 {ids[0]} 门店没有这个工具”'
    kb = p1.get_kb()
    unknown = [k for k in ids if kb and k not in kb.by_id]
    if unknown:
        return f'知识库里没有 {"、".join(unknown)}，请核对编号（这一单引用的是 {"、".join(refs) or "无"}）'
    con.execute('''CREATE TABLE IF NOT EXISTS kb_feedback(id INTEGER PRIMARY KEY AUTOINCREMENT, case_id INTEGER,
                   kb_id TEXT, who TEXT, role TEXT, reason TEXT, entry_hash TEXT, created_at TEXT, status TEXT DEFAULT '待处理')''')
    for k in ids:
        h = hashlib.md5(kb.by_id[k]['content'].encode()).hexdigest() if kb else ''
        con.execute('INSERT INTO kb_feedback(case_id, kb_id, who, role, reason, entry_hash, created_at) VALUES (?,?,?,?,?,?,?)',
                    (case['case_id'], k, who, role, reason, h, ts()))
    con.commit()
    event(con, case['case_id'], '标准有误', who, f'{"、".join(ids)}：{reason}')
    return (f'已记下：#{case["case_id"]} 引用的 {"、".join(ids)} 有问题（{reason}）。'
            '下周一会列进知识库待补清单，由品牌总、运营总决定怎么改。')


def perf_month_locked(con, case):
    month = (case['sent_at'] or case['created_at'] or '')[:7]
    r = con.execute("SELECT value FROM kv WHERE key=?", (f'perf_lock:{month}',)).fetchone()
    return month if r else ''


def open_cases_for(con, mobile):
    rows = con.execute(f"SELECT * FROM cases WHERE status IN ('待处理','已退回') AND sent_at IS NOT NULL "
                       f"ORDER BY case_id").fetchall()
    if mobile in admins() and p1.MODE != 'live':
        return rows                                   # 测试模式：管理员代所有门店
    return [r for r in rows if mobile and mobile in (r['sent_to'] or '').split(',')]


def can_handle(con, mobile, c):
    if mobile in admins():
        return True
    return bool(mobile) and mobile in (c['sent_to'] or '').split(',')


def card_status(con, case):
    """卡片上的处理进度。"""
    st = case['status']
    if st == '已验收':
        line = '✅ 验收通过' + (f"：{case['review_note']}" if case['review_note'] else '')
    elif st == '已提交':
        line = '📤 已提交，等待品牌部验收'
    elif st == '已退回':
        line = f"↩️ 被退回：{case['review_note'] or ''}" + (f" · 新截止 {p1.fmt_dt(parse_dt(case['deadline']))}" if case['deadline'] else '')
    elif st == p1.REPLY_ONLY:
        line = '💬 只需回复顾客，无需回传'
    else:
        line = '⏳ 待处理' + (f" · 截止 {p1.fmt_dt(parse_dt(case['deadline']))}" if case['deadline'] else '')
    f = fb.latest_for_case(con, case['case_id'])
    if f:
        who = fb.OWNER_TEXT.get(f['owner'], f['owner'])
        line += (f"\n\n🙋 已反馈 F{f['id']}（{f['kind']}），等{who}回复" if f['status'] == '待回复'
                 else f"\n\n💬 {f['replier'] or who}回复 F{f['id']}：{f['decision'] or ''} {f['reply'] or ''}".rstrip())
    return line


def refresh_card(con, case_id):
    if not cards.enabled():
        return
    c = con.execute('SELECT * FROM cases WHERE case_id=?', (case_id,)).fetchone()
    if c:
        cards.update(con, case_id, card_status(con, c), closed=c['status'] in ('已验收', p1.REPLY_ONLY))


def store_feedback(con, case, content, nick, mobile):
    """店长提反馈：记下、分类、转负责人。返回回复店长的话。"""
    store = store_label(con, case) if case else (roster_by_mobile(mobile) or '')
    fid, kind, owner = fb.add(con, case, store, content, f'{nick}({mobile[-4:] if mobile else "?"})', mobile, ts())
    who = fb.OWNER_TEXT.get(owner, owner)
    head = (f'### 门店反馈 F{fid}：{kind}（{who}回复）\n\n' + (case_brief(con, case) + '\n\n' if case else f'{store}\n\n')
            + f'**店长反馈**（{nick}）：{content}\n\n')
    how = (f'> 回复：@大树口碑助手 #{case["case_id"]} 延期 3天 ／ #{case["case_id"]} 改为 新的要求 ／ '
           f'#{case["case_id"]} 回复 说明' if case else f'> 回复：@大树口碑助手 F{fid} 回复 说明')
    to_supervision(f'门店反馈 F{fid}', head + how)
    if owner == '运营总':
        import hq
        info = roster_info(case) if case else {}
        hq.notify_roles(['运营总'], f'门店反馈 F{fid}', head + how.replace('> 回复：@大树口碑助手 ', '> 直接回复我：')
                        + '（在监督群里回复也可以）', live=p1.live_for(info) if info else None)
    if case:
        event(con, case['case_id'], '门店反馈', f'{nick}({mobile[-4:] if mobile else "?"})', f'F{fid} {kind}：{content}')
        refresh_card(con, case['case_id'])
    return (f'已收到反馈 F{fid}（{kind}），已转{who}，回复后会通知你。'
            + (f'#{case["case_id"]} 的截止时间不变，能做的部分请先做。' if case and case['status'] in OPEN else ''))


def roster_by_mobile(mobile):
    for v in p1.load_roster().values():
        if mobile and mobile in (v.get('manager_mobile'), v.get('chef_mobile')):
            return f"{v.get('city', '')}·{v['store']}".lstrip('·')
    return ''


def decide(con, text, nick):
    """品牌部、运营总回复反馈：#379 延期 3天 ／ #379 改为 …… ／ #379 回复 …… ／ F12 回复 ……。
    不是这类指令返回 None。"""
    m = fb.RX_DECIDE.match(text)
    mf = None if m else fb.RX_FB_REPLY.match(text)
    if not m and not mf:
        return None
    if mf:
        fb.ensure(con)
        f = con.execute('SELECT * FROM store_feedback WHERE id=?', (int(mf.group(1)),)).fetchone()
        if not f:
            return f'没有找到反馈 F{mf.group(1)}'
        if f['case_id']:
            text = f"#{f['case_id']} 回复 {mf.group(2)}"
            m = fb.RX_DECIDE.match(text)
        else:
            note = mf.group(2).strip()
            fb.close(con, [f['id']], '回复', note, nick, ts())
            if f['mobile']:
                notify_person('店长', f['mobile'], f'反馈 F{f["id"]} 已回复',
                              f'### 你的反馈 F{f["id"]} 已回复\n\n**你的反馈**：{f["content"]}\n\n**{nick}回复**：{note}',
                              f'{f["store"]}店长')
            return f'已回复 F{f["id"]}，已通知店长。'
    case = con.execute('SELECT * FROM cases WHERE case_id=?', (int(m.group(1)),)).fetchone()
    if not case:
        return f'没有找到 #{m.group(1)}'
    verb, note = m.group(2), (m.group(3) or '').strip()
    cid, info, label = case['case_id'], roster_info(case), store_label(con, case)
    open_fb = fb.open_for_case(con, cid)
    if verb == '延期':
        td = fb.parse_delay(note)
        if not td:
            return f'请写清延期多久，例如“#{cid} 延期 3天”或“#{cid} 延期 12小时”（最多 30 天）'
        if case['status'] not in OPEN:
            return f'#{cid} 当前是“{case["status"]}”，不需要延期'
        ddl = max(parse_dt(case['deadline']) if case['deadline'] else now(), now()) + td
        con.execute('UPDATE cases SET deadline=?, reminded=0, escalation_level=0 WHERE case_id=?',
                    (ddl.isoformat(timespec='minutes'), cid))
        decision, msg = '延期', f'截止时间延到 {p1.fmt_dt(ddl)}'
        reason = note[re.match(r'\s*\d+(?:\.\d+)?\s*(?:天|日|小时|h|H)半?', note).end():].strip(' ，,：:')
        reply_txt = msg + (f'。{reason}' if reason else '')
    elif verb in ('改为', '改成'):
        if not note:
            return f'请写上新的要求，例如“#{cid} 改为 先用量勺控制份量，回传出餐照片”'
        if case['status'] == '已验收':
            return f'#{cid} 已验收，不能再改要求'
        ddl = max(parse_dt(case['deadline']) if case['deadline'] else now(), now() + dt.timedelta(hours=24))
        acts = json.loads(case['actions'] or '[]')
        con.execute("UPDATE cases SET actions=?, deadline=?, reminded=0, escalation_level=0, "
                    "status=CASE WHEN status='已提交' THEN '待处理' ELSE status END WHERE case_id=?",
                    (json.dumps([f'（已调整）{note}'], ensure_ascii=False), ddl.isoformat(timespec='minutes'), cid))
        event(con, cid, '原要求', nick, '；'.join(acts))
        decision, msg = '改要求', f'整改要求改为：{note}；截止 {p1.fmt_dt(ddl)}'
        reply_txt = msg
    else:
        if not note:
            return f'请写上回复内容，例如“#{cid} 回复 这批货已经反馈采购，请先按标准挑选”'
        decision, msg, reply_txt = '回复', note, note
    con.commit()
    fb.close(con, [f['id'] for f in open_fb], decision, reply_txt, nick, ts())
    event(con, cid, f'反馈处理：{decision}', nick, reply_txt)
    fb_line = ''.join(f"\n\n**你的反馈** F{f['id']}：{f['content']}" for f in open_fb)
    for mob in {f['mobile'] for f in open_fb if f['mobile'] and f['mobile'] != info.get('manager_mobile')}:
        notify_person('厨师长', mob, f'#{cid} {decision}', f'### #{cid} 你的反馈已回复\n\n{label} · {case["category"]}'
                      + fb_line + f'\n\n**{nick}**：{msg}', f'{label}反馈人', info)
    notify_person('店长', info.get('manager_mobile'), f'#{cid} {decision}',
                  f'### #{cid} {nick}已回复' + (f'：{decision}' if decision != '回复' else '') + f'\n\n{label} · {case["category"]}'
                  + fb_line + f'\n\n**{"回复" if decision == "回复" else "决定"}**：{reply_txt}'
                  + ('' if decision == '回复' else f'\n\n处理完后回复：#{cid} + 执行情况，可附照片'),
                  f'{label}店长 {info.get("manager", "")}', info)
    p1.export_ledger(con)
    refresh_card(con, cid)
    return f'#{cid} 已{decision if decision != "回复" else "回复"}，已通知店长。' + (f'（{msg}）' if decision != '回复' else '')


def is_decider(mobile):
    if mobile in admins() or mobile in reviewers():
        return True
    try:
        import hq
        h = hq.load_hq()
        return any(mobile == m for r in ('运营总', '品牌总', '品牌部') for _, m in h.get(r, []))
    except Exception:
        return False


def handle_card_action(uid, out_track_id, action):
    """店长点了卡片上的按钮：私聊提示他发一句话；接下来 30 分钟内发的话归到这一单。返回发给店长的提示。"""
    con = con_()
    cid = cards.case_of(con, out_track_id)
    case = con.execute('SELECT * FROM cases WHERE case_id=?', (cid,)).fetchone() if cid else None
    if not case or not action:
        return None
    if case['status'] == '已验收' and action == 'done':
        return f'#{cid} 已经验收通过，不需要再提交。'
    kv_set(con, f'pending:{uid}', json.dumps({'case_id': cid, 'mode': action, 't': time.time()}))
    if action == 'done':
        kv_set(con, f'ctx:{uid}', f'{cid}|{time.time()}')
        ev = case['evidence'] or '整改照片'
        return f'#{cid}：请直接发一句执行情况（原因和做法），再发照片。需回传：{ev}'
    if action == 'hard':
        return (f'#{cid}：遇到什么困难？直接发一句话，例如“这批牛腩本身就柴”“店里没有电子秤”。'
                '会转给品牌部或运营部回复你；截止时间不变，能做的部分请先做。')
    refs = case['kb_refs'] or ''
    return (f'#{cid}：哪条标准不对、为什么？直接发一句话，例如“{(refs.split(",")[0] if refs else "K176")} 克数和量化卡对不上”。'
            + (f'这一单引用了 {refs.replace(",", "、")}。' if refs else ''))


def handle_message(sender_uid, sender_nick, conv_type, conv_id, texts, image_loader=None, n_images=0):
    """处理一条收到的消息，返回要回复给发送者的 markdown 文字（None 表示不回复）。
    conv_type: '1' 私聊，'2' 群聊；image_loader(i) 返回第 i 张图片的字节。"""
    con = con_()
    mobile = mobile_of(sender_uid) or ''
    text = ' '.join(t for t in texts if t).strip()
    text = re.sub(r'@\S+', '', text).strip()

    if conv_type == '2':
        return handle_group(con, mobile, sender_nick, conv_id, text)

    # ---- 私聊：店长 ----
    if not text and not n_images:
        return '目前只支持文字和图片，请用文字回复执行情况，例如“#379 已处理……”'
    if text in ('帮助', '?', '？', 'help'):
        return HELP_MANAGER
    if text.startswith('待回复反馈') and is_decider(mobile):
        return pending_feedback_text(con)
    if is_decider(mobile):
        r = decide(con, text, sender_nick)
        if r:
            return r
    # 点过卡片按钮：接下来发的一句话归到那一单
    pend = kv_get(con, f'pending:{sender_uid}')
    if pend and text and not re.search(r'#\s*\d+', text):
        pd = json.loads(pend)
        if time.time() - pd['t'] < cards.PENDING_MIN * 60:
            text = f"#{pd['case_id']} " + {'hard': '反馈 ', 'wrong': '标准有误 '}.get(pd['mode'], '') + text
        con.execute('DELETE FROM kv WHERE key=?', (f'pending:{sender_uid}',))
        con.commit()
    if text in ('待办', '我的待办'):
        rows = open_cases_for(con, mobile)
        if not rows:
            return '你目前没有待处理的差评 👍'
        return '**你的待办**\n\n' + '\n\n'.join(
            f"- #{r['case_id']} {store_label(con, r)} · {r['category']} · 截止 {p1.fmt_dt(parse_dt(r['deadline']))}"
            + ('（已退回）' if r['status'] == '已退回' else '') for r in rows)

    m = re.search(r'#\s*(\d+)', text)
    case = None
    if m:
        case = con.execute('SELECT * FROM cases WHERE case_id=?', (int(m.group(1)),)).fetchone()
        if not case:
            return f'没有找到编号 #{m.group(1)}，请核对后重发'
        if not can_handle(con, mobile, case):
            return f'#{case["case_id"]} 不是发给你的差评，如有疑问请联系品牌部'
        body = (text[:m.start()] + text[m.end():]).strip(' ，,：:')
    else:
        last = kv_get(con, f'ctx:{sender_uid}')
        if last and n_images and not text:
            cid, t0 = last.split('|')
            if time.time() - float(t0) < 1800:
                case = con.execute('SELECT * FROM cases WHERE case_id=?', (int(cid),)).fetchone()
        if case is None:
            rows = open_cases_for(con, mobile)
            gen = fb.RX_FEEDBACK.match(text)
            if len(rows) == 1:
                case = rows[0]
            elif gen and gen.group(1).strip():               # 不针对某一单的反馈
                return store_feedback(con, None, gen.group(1).strip(' ，,：:'), sender_nick, mobile)
            elif not rows:
                return '没有需要你回复的差评。发“帮助”查看用法'
            else:
                return ('请在开头写上编号，例如“#' + str(rows[0]['case_id']) + ' 已处理……”。你的待办：\n\n'
                        + '\n\n'.join(f"- #{r['case_id']} {store_label(con, r)} · {r['category']}" for r in rows[:10]))
        body = text

    # 执行反馈：#379 反馈 原因
    mfb = fb.RX_FEEDBACK.match(body)
    if mfb:
        reason = mfb.group(1).strip(' ，,：:')
        if not reason:
            return f'请写上遇到的困难，例如“#{case["case_id"]} 反馈 这批牛腩本身就柴”'
        return store_feedback(con, case, reason, sender_nick, mobile)

    # 标准有误：#379 标准有误 K176 原因
    mk = KB_FEEDBACK_RX.match(body) if m else None
    if mk:
        reply = kb_feedback(con, case, mk.group(1), f'{sender_nick}({mobile[-4:] if mobile else "?"})', '门店')
        if reply.startswith('已记下'):
            to_supervision(f'#{case["case_id"]} 门店反馈标准有误', f'### #{case["case_id"]} 门店反馈：引用的标准有误\n\n'
                           + case_brief(con, case) + f'\n\n**反馈**：{mk.group(1).strip()}\n\n下周一列进知识库待补清单。')
        return reply

    # 绩效申诉：#379 绩效申诉 原因（不用单独的“申诉”二字：店长回复“已向平台申诉”是在处理恶意差评）
    ma = re.match(r'^\s*(?:绩效申诉|扣分申诉)\s*(.*)$', body, re.S) if m else None
    if ma:
        reason = ma.group(1).strip(' ，,：:')
        if not reason:
            return f'请写上申诉原因，例如“#{case["case_id"]} 绩效申诉 这位顾客去的是隔壁店”'
        locked_m = perf_month_locked(con, case)
        if locked_m:
            return f'{locked_m} 的门店绩效已经定版，#{case["case_id"]} 不能再申诉，如有疑问请联系品牌部'
        con.execute("UPDATE cases SET perf_appeal='待处理', perf_appeal_note=? WHERE case_id=?", (reason, case['case_id']))
        con.commit()
        event(con, case['case_id'], '绩效申诉', f'{sender_nick}({mobile[-4:] if mobile else "?"})', reason)
        to_supervision(f'#{case["case_id"]} 门店申诉',
                       f'### #{case["case_id"]} 门店对绩效扣分提出申诉\n\n' + case_brief(con, case)
                       + f'\n\n**申诉理由**：{reason}\n\n请 @大树口碑助手 回复“#{case["case_id"]} 剔除 原因”'
                       f'或“#{case["case_id"]} 不剔除 原因”')
        return f'已收到 #{case["case_id"]} 的申诉，已转给品牌部，处理结果会通知你。'

    if case['status'] == '已验收':
        return f'#{case["case_id"]} 已经验收通过，不需要再提交。'
    if case['status'] == p1.REPLY_ONLY:
        return f'#{case["case_id"]} 只需要在平台回复顾客，不用回传。有疑问可以用“#{case["case_id"]} 标准有误 K编号 原因”反馈。'

    # 保存照片
    photos = json.loads(case['reply_photos'] or '[]')
    new_pngs = []
    for i in range(n_images):
        try:
            png = image_loader(i)
            d = PHOTO_DIR / str(case['case_id'])
            d.mkdir(parents=True, exist_ok=True)
            f = d / f'{now():%Y%m%d_%H%M%S}_{len(photos) + 1}.png'
            f.write_bytes(png)
            photos.append(str(f.relative_to(p1.DATA_DIR)))
            new_pngs.append(png)
        except Exception as e:
            log('保存照片失败：', e)

    prev = case['manager_reply'] or ''
    reply_all = (prev + '\n' + body).strip() if body else prev
    first_submit = case['status'] in OPEN and bool(body or photos)
    status = '已提交' if (body or photos) else case['status']
    con.execute('UPDATE cases SET manager_reply=?, reply_photos=?, status=?, submitted_at=COALESCE(?, submitted_at) '
                'WHERE case_id=?', (reply_all, json.dumps(photos, ensure_ascii=False), status,
                                     ts() if first_submit else None, case['case_id']))
    con.commit()
    event(con, case['case_id'], '店长回复', f'{sender_nick}({mobile[-4:] if mobile else "?"})',
          body + (f'［照片 {len(new_pngs)} 张］' if new_pngs else ''))
    kv_set(con, f'ctx:{sender_uid}', f'{case["case_id"]}|{time.time()}')
    p1.export_ledger(con)
    if first_submit:
        refresh_card(con, case['case_id'])

    # 转监督群：先攒着，店长停止发送 FORWARD_WAIT 秒后合并成一条再转（文字 + 全部照片）
    late = now() > parse_dt(case['deadline'])
    if body or new_pngs:
        queue_forward(con, case['case_id'], sender_nick, body, photos[len(photos) - len(new_pngs):],
                      late and first_submit)

    tip = '可以继续发照片，会归到这一条。' if body and not new_pngs else ''
    return (f'已收到 #{case["case_id"]}' + (f'（照片 {len(new_pngs)} 张）' if new_pngs else '')
            + '，稍后会合并转给品牌部验收。' + tip)


_fwd_lock = threading.Lock()


def queue_forward(con, case_id, nick, body, photo_paths, late):
    with _fwd_lock:
        d = json.loads(kv_get(con, f'fwd:{case_id}') or '{"bodies": [], "photos": [], "late": false}')
        if body:
            d['bodies'].append(body)
        d['photos'] += photo_paths
        d['late'] = d['late'] or bool(late)
        d['nick'], d['ts'] = nick, time.time()
        kv_set(con, f'fwd:{case_id}', json.dumps(d, ensure_ascii=False))


def flush_forwards(force=False):
    """把攒够时间的店长回复合并成一条转到监督群。返回转发的条数。"""
    con = con_()
    n = 0
    with _fwd_lock:
        rows = con.execute("SELECT key, value FROM kv WHERE key LIKE 'fwd:%'").fetchall()
        for key, val in rows:
            d = json.loads(val)
            if not force and time.time() - d['ts'] < FORWARD_WAIT:
                continue
            con.execute('DELETE FROM kv WHERE key=?', (key,))
            con.commit()
            cid = int(key.split(':')[1])
            case = con.execute('SELECT * FROM cases WHERE case_id=?', (cid,)).fetchone()
            if not case:
                continue
            pngs = []
            for ph in d['photos']:
                try:
                    pngs.append((p1.DATA_DIR / ph).read_bytes())
                except Exception as e:
                    log('读取照片失败：', e)
            body = '；'.join(d['bodies'])
            tag = '（逾期提交）' if d.get('late') else ''
            msg = (f'### #{cid} 店长已回复{tag}\n\n' + case_brief(con, case)
                   + (f'\n\n**店长回复**（{d["nick"]}）：{body}' if body else f'\n\n**店长补充照片**（{d["nick"]}）')
                   + (f'\n\n照片 {len(pngs)} 张，见下方' if pngs else '')
                   + f'\n\n> 验收：@大树口碑助手 #{cid} 通过 / #{cid} 退回 原因')
            to_supervision(f'#{cid} 店长已回复', msg, pngs)
            n += 1
    return n


def handle_group(con, mobile, nick, conv_id, text):
    is_rev = mobile in reviewers() or mobile in admins()
    if text in ('帮助', '?', '？', 'help'):
        return HELP_REVIEWER
    if text.startswith('绑定监督群'):
        if not is_rev:
            return '只有品牌部或管理员可以绑定监督群'
        kv_set(con, 'supervision_conv', conv_id)
        return '已把本群设为监督群：店长回复、每日汇总、逾期提醒都会发到这里。发“帮助”查看验收指令。'
    bound = kv_get(con, 'supervision_conv') or ENV.get('SUPERVISION_CONVERSATION_ID', '')
    if conv_id != bound:
        return None                                   # 其他群里不处理
    if not is_rev:
        return '只有品牌部可以验收，如需开通请联系管理员'
    if text.startswith('待验收'):
        rows = con.execute("SELECT * FROM cases WHERE status='已提交' ORDER BY submitted_at").fetchall()
        if not rows:
            return '目前没有待验收的。'
        return f'**待验收 {len(rows)} 条**\n\n' + '\n\n'.join(
            f"- #{r['case_id']} {store_label(con, r)} · {r['category']} · 提交 {r['submitted_at'][5:16].replace('T', ' ')}"
            for r in rows[:20])
    if text.startswith('待回复反馈'):
        return pending_feedback_text(con)
    r = decide(con, text, nick)
    if r:
        return r
    mf = re.match(r'#\s*(\d+)\s*(?:标准有误|标准不对|依据有误|依据不对)\s*(.*)$', text, re.S)
    if mf:
        case = con.execute('SELECT * FROM cases WHERE case_id=?', (int(mf.group(1)),)).fetchone()
        return kb_feedback(con, case, mf.group(2), nick, '品牌部') if case else f'没有找到 #{mf.group(1)}'
    m = re.match(r'#\s*(\d+)\s*(通过|合格|退回|不合格|不剔除|剔除)?\s*(.*)$', text, re.S)
    if not m:
        return HELP_REVIEWER
    case = con.execute('SELECT * FROM cases WHERE case_id=?', (int(m.group(1)),)).fetchone()
    if not case:
        return f'没有找到 #{m.group(1)}'
    action, note = m.group(2), (m.group(3) or '').strip()
    flush_forwards(force=True)
    if not action:
        return detail(con, case)
    if action in ('剔除', '不剔除'):
        return handle_exclude(con, case, action, note, nick)
    if action in ('通过', '合格') and case['status'] == '已验收':
        return f'#{case["case_id"]} 已经验收过了'
    if case['status'] in OPEN:
        return f'#{case["case_id"]} 店长还没有提交执行情况（当前：{case["status"]}），暂不能验收'
    info = roster_info(case)
    label = store_label(con, case)
    if action in ('通过', '合格'):
        con.execute("UPDATE cases SET status='已验收', reviewer=?, reviewed_at=?, review_note=? WHERE case_id=?",
                    (nick, ts(), note, case['case_id']))
        con.commit()
        event(con, case['case_id'], '验收通过', nick, note)
        refresh_card(con, case['case_id'])
        notify_person('店长', info.get('manager_mobile'), f'#{case["case_id"]} 验收通过',
                      f'### #{case["case_id"]} 验收通过 ✅\n\n{label} · {case["category"]}'
                      + (f'\n\n品牌部意见：{note}' if note else ''), f'{label}店长 {info.get("manager", "")}', info)
        p1.export_ledger(con)
        return f'#{case["case_id"]} 已验收通过，已通知店长。'
    # 退回
    if not note:
        return f'请写上退回原因，例如“#{case["case_id"]} 退回 没有拍整改后的照片”'
    n = (case['returned_count'] or 0) + 1
    ddl = now() + dt.timedelta(hours=24)
    con.execute("UPDATE cases SET status='已退回', returned_count=?, deadline=?, reminded=0, escalation_level=0, "
                "reviewer=?, reviewed_at=?, review_note=? WHERE case_id=?",
                (n, ddl.isoformat(timespec='minutes'), nick, ts(), note, case['case_id']))
    con.commit()
    event(con, case['case_id'], '退回', nick, note)
    refresh_card(con, case['case_id'])
    notify_person('店长', info.get('manager_mobile'), f'#{case["case_id"]} 被退回',
                  f'### #{case["case_id"]} 被退回，请重新整改 ↩️\n\n{label} · {case["category"]}\n\n'
                  f'**退回原因**：{note}\n\n**新的截止时间**：{p1.fmt_dt(ddl)}\n\n'
                  f'处理完后直接回复：#{case["case_id"]} + 执行情况，可附照片', f'{label}店长 {info.get("manager", "")}', info)
    extra = ''
    if n >= 2:
        notify_person('区域总', info.get('area_head_mobile'), f'#{case["case_id"]} 已退回 {n} 次',
                      f'### #{case["case_id"]} 已被退回 {n} 次\n\n' + case_brief(con, case) + f'\n\n**本次退回原因**：{note}',
                      f'区域总 {info.get("area_head", "")}', info)
        extra = f'这是第 {n} 次退回，已通知区域总。'
    p1.export_ledger(con)
    return f'#{case["case_id"]} 已退回，已通知店长，新的截止时间 {p1.fmt_dt(ddl)}。{extra}'


def pending_feedback_text(con):
    rows = fb.pending_rows(con)
    if not rows:
        return '目前没有待回复的门店反馈。'
    return f'**待回复的门店反馈 {len(rows)} 条**\n\n' + '\n\n'.join(
        f"- F{r['id']}" + (f" #{r['case_id']}" if r['case_id'] else '') + f" {r['store'] or ''} · {r['kind']}"
        f"（{fb.OWNER_TEXT.get(r['owner'], r['owner'])}）：{(r['content'] or '')[:40]}" for r in rows[:20])


def handle_exclude(con, case, action, note, nick):
    """品牌部处理绩效申诉：剔除 = 这一单不计入门店绩效；不剔除 = 驳回申诉。"""
    if not note:
        return f'请写上原因，例如“#{case["case_id"]} {action} 顾客去的是隔壁店”'
    locked_m = perf_month_locked(con, case)
    if locked_m:
        return f'{locked_m} 的门店绩效已经定版，不能再改 #{case["case_id"]}'
    ex = action == '剔除'
    con.execute('UPDATE cases SET perf_excluded=?, perf_appeal=? WHERE case_id=?',
                (int(ex), '已剔除' if ex else ('已驳回' if case['perf_appeal'] else ''), case['case_id']))
    con.commit()
    event(con, case['case_id'], '绩效剔除' if ex else '申诉驳回', nick, note)
    info = roster_info(case)
    label = store_label(con, case)
    notify_person('店长', info.get('manager_mobile'), f'#{case["case_id"]} 申诉结果',
                  f'### #{case["case_id"]} 绩效申诉：' + ('已剔除，不计入本店绩效 ✅' if ex else '未通过')
                  + f'\n\n{label} · {case["category"]}\n\n品牌部意见：{note}', f'{label}店长 {info.get("manager", "")}', info)
    return f'#{case["case_id"]} ' + ('已剔除，不计入门店绩效' if ex else '申诉已驳回') + '，已通知店长。'


def detail(con, c):
    evs = con.execute('SELECT * FROM events WHERE case_id=? ORDER BY id', (c['case_id'],)).fetchall()
    lines = [f'### #{c["case_id"]} {c["status"]}', case_brief(con, c),
             f'截止 {p1.fmt_dt(parse_dt(c["deadline"]))}　退回 {c["returned_count"] or 0} 次　逾期 {c["overdue_count"] or 0} 次']
    if c['manager_reply']:
        lines.append(f'**店长回复**：{c["manager_reply"]}')
    if evs:
        lines.append('**记录**\n\n' + '\n\n'.join(f'- {e["ts"][5:16].replace("T", " ")} {e["type"]} {e["actor"]} {e["content"] or ""}'
                                               for e in evs[-8:]))
    return '\n\n'.join(lines)


# ---------------- 逾期检查 ----------------
def quiet_now():
    h = now().hour
    a, b = QUIET
    return (h >= a or h < b) if a > b else (a <= h < b)


def track_since(con):
    """只追踪这个时间之后派发的差评（第一次运行时记为当时，避免对以前测试派发的旧单发提醒）。"""
    v = ENV.get('TRACK_SINCE') or kv_get(con, 'track_since')
    if not v:
        v = ts()
        kv_set(con, 'track_since', v)
    return v


def tick(force=False):
    """检查截止和逾期。同一个人的提醒合并成一条消息；一条差评一次只发当前最高一级，不逐级补发。"""
    if quiet_now() and not force:
        return 0
    con = con_()
    since = track_since(con)
    rows = con.execute("SELECT * FROM cases WHERE status IN ('待处理','已退回') AND sent_at IS NOT NULL "
                       "AND deadline IS NOT NULL AND sent_at >= ? ORDER BY case_id", (since,)).fetchall()
    batches = {}      # (角色, 手机号, 收件人说明) → [(标题类别, 一行内容)]
    over_72 = []

    def add(role, mob, who, kind, line):
        batches.setdefault((role, mob or '', who, p1.live_for(info)), []).append((kind, line))

    for c in rows:
        ddl = parse_dt(c['deadline'])
        hours = (now() - ddl).total_seconds() / 3600
        info = roster_info(c)
        label = store_label(con, c)
        mgr = f'{label}店长 {info.get("manager", "")}'.strip()
        lvl = c['escalation_level'] or 0
        line = f"#{c['case_id']} {label} · {c['category']} · {(c['summary'] or '')[:30]}"
        ofb = fb.open_for_case(con, c['case_id'])
        if ofb:                                         # 店长提过困难、还没人回复：升级时一并说明
            line += f"（店长已反馈 F{ofb[-1]['id']} {ofb[-1]['kind']}，待{fb.OWNER_TEXT.get(ofb[-1]['owner'], '')}回复）"
        if hours < 0:
            if -hours <= REMIND_BEFORE_H and not c['reminded']:
                add('店长', info.get('manager_mobile'), mgr, 'remind', f'{line}（{p1.fmt_dt(ddl)} 截止）')
                con.execute('UPDATE cases SET reminded=1 WHERE case_id=?', (c['case_id'],))
                event(con, c['case_id'], '截止前提醒', '系统')
            continue
        target = 1 + (hours >= ESC_H[0]) + (hours >= ESC_H[1]) + (hours >= ESC_H[2])
        if target <= lvl:
            continue
        if lvl == 0:
            con.execute('UPDATE cases SET overdue_count=overdue_count+1 WHERE case_id=?', (c['case_id'],))
        con.execute('UPDATE cases SET escalation_level=? WHERE case_id=?', (target, c['case_id']))
        late = f'{line}（逾期 {hours:.0f} 小时，{mgr}）'
        if target == 1:
            add('店长', info.get('manager_mobile'), mgr, 'overdue', f'{line}（{p1.fmt_dt(ddl)} 已截止）')
            event(con, c['case_id'], '逾期提醒店长', '系统', f'逾期 {hours:.0f} 小时')
        elif target == 2:
            add('区域经理', info.get('area_mgr_mobile'), f'区域经理 {info.get("area_mgr", "")}'.strip(), 'esc', late)
            event(con, c['case_id'], '逾期升级到区域经理', '系统', f'逾期 {hours:.0f} 小时')
        elif target == 3:
            add('区域总', info.get('area_head_mobile'), f'区域总 {info.get("area_head", "")}'.strip(), 'esc', late)
            event(con, c['case_id'], '逾期升级到区域总', '系统', f'逾期 {hours:.0f} 小时')
        else:
            over_72.append((c, hours))
            event(con, c['case_id'], '逾期报老板', '系统', f'逾期 {hours:.0f} 小时')
    con.commit()

    n = 0
    titles = {'remind': f'⏰ 还有不到 {REMIND_BEFORE_H:g} 小时截止', 'overdue': '⚠ 已逾期，请尽快处理',
              'esc': '⚠ 逾期未处理，请督促'}
    for (role, mob, who, live), items in batches.items():
        parts = []
        for kind in ('overdue', 'esc', 'remind'):
            lines = [l for k, l in items if k == kind]
            if lines:
                parts.append(f'**{titles[kind]}（{len(lines)} 条）**\n\n' + '\n\n'.join(f'- {l}' for l in lines[:30])
                             + (f'\n\n……另有 {len(lines) - 30} 条' if len(lines) > 30 else ''))
        foot = '\n\n处理完直接回复：#编号 + 执行情况，可附照片；发“待办”查看全部' if role == '店长' else ''
        notify_person(role, mob, f'差评处理提醒（{len(items)} 条）', f'### 差评处理提醒\n\n' + '\n\n'.join(parts) + foot, who,
                      {'pilot': '是'} if live else {})
        n += 1
    if over_72:
        to_supervision('超期未办', f'### ⚠ 逾期超过 {ESC_H[2]:g} 小时仍未处理（{len(over_72)} 条）\n\n' + '\n\n'.join(
            f'- #{c["case_id"]} {store_label(con, c)} · {c["category"]} · 逾期 {h:.0f} 小时' for c, h in over_72))
        n += 1
    # 门店反馈超过 3 天没人回复：提醒负责人（每天最多一次）
    due = fb.due_reminders(con, now())
    if due:
        ops = [r for r in due if r['owner'] == '运营总']
        lines = lambda rs: '\n\n'.join(f"- F{r['id']}" + (f" #{r['case_id']}" if r['case_id'] else '')
                                         + f" {r['store'] or ''} · {r['kind']}：{(r['content'] or '')[:40]}"
                                         f"（{(r['created_at'] or '')[5:10]} 提出）" for r in rs)
        if ops:
            import hq
            hq.notify_roles(['运营总'], '门店反馈待回复', f'### 门店反馈超过 {fb.REMIND_DAYS} 天未回复（{len(ops)} 条）\n\n'
                            + lines(ops) + '\n\n回复：#编号 延期 3天 ／ #编号 改为 …… ／ #编号 回复 …… ／ F编号 回复 ……')
            n += 1
        to_supervision('门店反馈待回复', f'### 门店反馈超过 {fb.REMIND_DAYS} 天未回复（{len(due)} 条）\n\n' + lines(due)
                       + '\n\n> 回复：@大树口碑助手 #编号 延期 3天 ／ #编号 改为 …… ／ #编号 回复 …… ／ F编号 回复 ……')
        n += 1
        for r in due:
            con.execute('UPDATE store_feedback SET reminded_at=? WHERE id=?', (ts(), r['id']))
        con.commit()
    if n:
        p1.export_ledger(con)
    return n


def exec_section(con):
    """每日汇总里的“执行情况”段落。"""
    since = track_since(con)
    cnt = dict(con.execute("SELECT status, COUNT(*) FROM cases WHERE status != ? AND sent_at IS NOT NULL "
                           "AND sent_at >= ? GROUP BY status", (p1.NO_ACTION, since)).fetchall())
    overdue = con.execute("SELECT * FROM cases WHERE status IN ('待处理','已退回') AND sent_at IS NOT NULL "
                          "AND deadline < ? AND sent_at >= ? ORDER BY deadline",
                          (now().isoformat(timespec='minutes'), since)).fetchall()
    lines = [f'**执行情况（{since[5:10].replace("-", "/")} 开始追踪后派发的）**',
             f'待处理{cnt.get("待处理", 0)}条，已提交待验收{cnt.get("已提交", 0)}条，'
             f'已验收{cnt.get("已验收", 0)}条，已退回待重做{cnt.get("已退回", 0)}条，逾期未办{len(overdue)}条']
    if overdue:
        lines.append('逾期未办：' + '；'.join(f'#{c["case_id"]} {store_label(con, c)}' for c in overdue[:10])
                     + ('……' if len(overdue) > 10 else ''))
    return '\n\n'.join(lines)


# ---------------- 常驻服务 ----------------
def listen():
    import asyncio  # noqa: F401
    import dingtalk_stream
    from dingtalk_stream import AckMessage

    class Handler(dingtalk_stream.ChatbotHandler):
        async def process(self, callback):
            try:
                msg = dingtalk_stream.ChatbotMessage.from_dict(callback.data)
                texts = msg.get_text_list() or []
                codes = msg.get_image_list() or []
                reply = handle_message(msg.sender_staff_id, msg.sender_nick or '', str(msg.conversation_type),
                                       msg.conversation_id, texts,
                                       image_loader=lambda i: DT.download_file(codes[i]), n_images=len(codes))
                log(f'收到 {msg.sender_nick}（{"群" if str(msg.conversation_type) == "2" else "私聊"}）：'
                    f'{" ".join(texts)[:60]} 图片{len(codes)}')
                if reply:
                    self.reply_markdown('大树口碑助手', reply, msg)
                    if DT.cc_mobiles:                    # 机器人的回复也抄送，连同对方说的话
                        where = '监督群里的' if str(msg.conversation_type) == '2' else ''
                        said = ' '.join(texts)[:200] + (f'（图片 {len(codes)} 张）' if codes else '')
                        DT.cc_copy('sampleMarkdown', {'title': '机器人回复', 'text': f'**对方说**：{said}\n\n**机器人回复**：\n\n{reply}'},
                                   f'{where}{msg.sender_nick or msg.sender_staff_id}', [msg.sender_staff_id])
            except Exception as e:
                log('处理消息出错：', e)
                try:
                    self.reply_text('处理出错了，请稍后再试或联系管理员', msg)
                except Exception:
                    pass
            return AckMessage.STATUS_OK, 'OK'

    def ticker():
        while True:
            try:
                n = tick()
                if n:
                    log(f'逾期检查：发出 {n} 条提醒')
            except Exception as e:
                log('逾期检查出错：', e)
            time.sleep(600)

    def forwarder():
        while True:
            try:
                flush_forwards()
            except Exception as e:
                log('转发监督群出错：', e)
            time.sleep(5)

    class CardHandler(dingtalk_stream.CallbackHandler):
        async def process(self, callback):
            try:
                data = callback.data if isinstance(callback.data, dict) else json.loads(callback.data or '{}')
                out, uid, act = cards.parse_callback(data)
                log(f'卡片点击：{out} {uid} {act or "（没认出按钮）"}；原始：{json.dumps(data, ensure_ascii=False)[:300]}')
                tip = handle_card_action(uid, out, act)
                if tip and uid:
                    DT.send_uids([uid], 'sampleMarkdown', {'title': '大树口碑助手', 'text': tip})
            except Exception as e:
                log('处理卡片点击出错：', e)
            return AckMessage.STATUS_OK, {}

    threading.Thread(target=ticker, daemon=True).start()
    threading.Thread(target=forwarder, daemon=True).start()
    cred = dingtalk_stream.Credential(DT.app_key, DT.app_secret)
    client = dingtalk_stream.DingTalkStreamClient(cred)
    client.register_callback_handler(dingtalk_stream.ChatbotMessage.TOPIC, Handler())
    client.register_callback_handler('/v1.0/card/instances/callback', CardHandler())   # 卡片按钮回调
    log(f'执行追踪已启动（{ {"live": "正式", "pilot": "试点"}.get(p1.MODE, "测试")}模式），等待钉钉消息…')
    client.start_forever()


# ---------------- 命令行 ----------------
def cli(argv):
    if not argv or argv[0] in ('-h', '--help', '帮助'):
        print(__doc__)
        return
    cmd = argv[0]
    con = con_()
    if cmd == 'listen':
        return listen()
    if cmd == 'tick':
        print(f'发出 {tick(force=True)} 条提醒')
    elif cmd == '状态':
        c = con.execute('SELECT * FROM cases WHERE case_id=?', (int(argv[1].lstrip('#')),)).fetchone()
        print(detail(con, c) if c else '没有这个编号')
    elif cmd == '待验收':
        for r in con.execute("SELECT * FROM cases WHERE status='已提交' ORDER BY submitted_at"):
            print(f"#{r['case_id']} {store_label(con, r)} {r['category']} 提交 {r['submitted_at']}")
    elif cmd == '模拟回复':
        uid = DT.userid(admins()[0])
        print(handle_message(uid, '测试店长', '1', 'private', [f'#{argv[1].lstrip("#")} ' + ' '.join(argv[2:])]))
        flush_forwards(force=True)
    elif cmd == '测试卡片':
        if not cards.enabled():
            print('.env 里还没有填 CARD_TEMPLATE_ID')
            return
        c = con.execute('SELECT * FROM cases WHERE case_id=?', (int(argv[1].lstrip('#')),)).fetchone()
        if not c:
            print('没有这个编号')
            return
        case = p1.case_from_db(c)
        case['deadline_dt'] = parse_dt(c['deadline']) if c['deadline'] else now()
        title, text, _ = p1.build_message(case, p1.review_from_db(con, c['review_id']), p1.load_roster())
        uids = [DT.userid(m) for m in admins()]
        cards.deliver(con, c['case_id'], title, '> 测试卡片，只发给管理员\n\n' + text, card_status(con, c), uids=uids)
        print(f'已把 #{c["case_id"]} 的卡片发给管理员，点按钮试试；服务日志里会有“卡片点击”记录')
    elif cmd == '模拟点击':
        uid = DT.userid(admins()[0])
        cid, act = int(argv[1].lstrip('#')), (argv[2] if len(argv) > 2 else 'done')
        print(handle_card_action(uid, f'kb{cid}-sim', act))
        if len(argv) > 3:
            print(handle_message(uid, '测试店长', '1', 'private', [' '.join(argv[3:])]))
            flush_forwards(force=True)
    elif cmd == '从现在开始追踪':
        kv_set(con, 'track_since', ts())
        print(f'已设置：只追踪 {kv_get(con, "track_since")} 之后派发的差评，之前的不再提醒')
    elif cmd == '模拟逾期':
        cid, h = int(argv[1].lstrip('#')), float(argv[2] if len(argv) > 2 else 1)
        con.execute('UPDATE cases SET deadline=? WHERE case_id=?',
                    ((now() - dt.timedelta(hours=h)).isoformat(timespec='minutes'), cid))
        con.commit()
        print(f'#{cid} 截止时间已改到 {h:g} 小时前；发出 {tick(force=True)} 条提醒')
    else:
        print(__doc__)


if __name__ == '__main__':
    cli(sys.argv[1:])
