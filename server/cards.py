#!/usr/bin/env python3
"""
钉钉互动卡片：派单用卡片发，店长点按钮反馈；处理进度在卡片上原地更新。

开启：.env 里填 CARD_TEMPLATE_ID=（钉钉开发者后台“卡片平台”建好的模板 ID），不填就照旧发普通消息。
卡片模板需要的变量（都是字符串）：
  title    标题，如“差评待处理 · 南京·景枫中心店 · 出品”
  content  正文（Markdown）：顾客原话、问题、整改方法、需回传、截止时间
  status   处理进度（Markdown），如“⏳ 待处理 · 截止 12月17日 18:00”，店长提交、退回、验收、反馈后会更新
  closed   "true"/"false"：已验收后为 true，模板里可以用它隐藏按钮（不做也行，点了会提示已验收）
三个按钮，动作选“回传请求”，按钮 ID（actionId）分别是：
  done   处理完了，去回传
  hard   执行有困难
  wrong  标准有误
点击后：机器人私聊店长，请他直接发一句话（和照片）；这句话会自动归到这一单。

发送失败（模板没建好、没开权限）会自动改发普通消息，不影响派单。
"""

import json
import re
import secrets
import time

import review_bot as rb

ENV, log, DT = rb.ENV, rb.log, rb.DT
TEMPLATE = (ENV.get('CARD_TEMPLATE_ID') or '').strip()
ACTIONS = {'done': '处理完了', 'hard': '执行有困难', 'wrong': '标准有误'}
PENDING_MIN = 30          # 点按钮后多少分钟内发的话归到这一单


def enabled():
    return bool(TEMPLATE)


def ensure(con):
    con.execute('''CREATE TABLE IF NOT EXISTS card_instances(out_track_id TEXT PRIMARY KEY, case_id INTEGER,
                   uid TEXT, space TEXT, created_at TEXT)''')
    con.commit()


def _headers():
    return {'x-acs-dingtalk-access-token': DT.token()}


def _params(d):
    return {k: ('' if v is None else str(v)) for k, v in d.items()}


def deliver(con, case_id, title, content, status, uids=(), group_conv='', at_uids=()):
    """给每个收件人各发一张卡片（私聊）；或发到群里并 @ 相关人。返回卡片数。出错抛异常，由调用方改发普通消息。"""
    ensure(con)
    # 卡片标题栏已经显示门店和类型，正文去掉开头重复的“### 【差评待处理】……”
    content = re.sub(r'^###[^\n]*\n+', '', content.lstrip(), count=1, flags=re.M)
    params = _params({'title': title, 'content': content, 'status': status, 'closed': 'false', 'case_id': case_id})
    targets = [('group', group_conv)] if group_conv else [('robot', u) for u in uids]
    n = 0
    for kind, sid in targets:
        out = f'kb{case_id}-{secrets.token_hex(4)}'
        body = {'cardTemplateId': TEMPLATE, 'outTrackId': out, 'callbackType': 'STREAM',
                'cardData': {'cardParamMap': params}, 'userIdType': 1}
        if kind == 'group':
            body['openSpaceId'] = f'dtv1.card//IM_GROUP.{sid}'
            body['imGroupOpenSpaceModel'] = {'supportForward': True}
            dm = {'robotCode': DT.robot_code}
            if at_uids:
                dm['atUserIds'] = {u: u for u in at_uids}
            body['imGroupOpenDeliverModel'] = dm
        else:
            body['openSpaceId'] = f'dtv1.card//im_robot.{sid}'      # 与卡片平台“接入代码示例”一致
            body['userId'] = sid
            body['imRobotOpenSpaceModel'] = {'supportForward': False}
            body['imRobotOpenDeliverModel'] = {'spaceType': 'IM_ROBOT', 'robotCode': DT.robot_code}
        r = DT._req(f'{rb.DT_API}/v1.0/card/instances/createAndDeliver', body, headers=_headers())
        res = r.get('result') or {}
        fails = [x for x in (res.get('deliverResults') or []) if x.get('success') is False]
        if r.get('success') is False or (fails and len(fails) == len(res.get('deliverResults') or [])):
            raise RuntimeError(f'卡片发送失败：{json.dumps(r, ensure_ascii=False)[:300]}')
        con.execute('INSERT OR REPLACE INTO card_instances VALUES (?,?,?,?,?)',
                    (out, case_id, sid if kind == 'robot' else '', kind, time.strftime('%Y-%m-%dT%H:%M:%S')))
        con.commit()
        n += 1
    if DT.cc_mobiles and targets:                 # 抄送一份普通消息（不带按钮，免得误点）
        who = '监督群' if group_conv else '、'.join(DT.who(DT.mobile_of(u)) if DT.mobile_of(u) else u for u in uids)
        DT.cc_copy('sampleMarkdown', {'title': title, 'text': f'### {title}\n\n{content}'}, who, uids)
    return n


def update(con, case_id, status, closed=False):
    """更新这一单所有卡片上的处理进度。没开卡片或没发过卡片时什么也不做。"""
    if not enabled():
        return 0
    ensure(con)
    n = 0
    for (out,) in con.execute('SELECT out_track_id FROM card_instances WHERE case_id=?', (case_id,)).fetchall():
        try:
            DT._req(f'{rb.DT_API}/v1.0/card/instances',
                    {'outTrackId': out, 'cardData': {'cardParamMap': _params({'status': status,
                                                                             'closed': 'true' if closed else 'false'})},
                     'cardUpdateOptions': {'updateCardDataByKey': True}},
                    headers=_headers(), method='PUT')
            n += 1
        except Exception as e:
            log(f'更新卡片 #{case_id} 失败：{e}')
    return n


def _find(obj, keys):
    """在回调内容里找第一个出现的键（钉钉不同版本的回调格式不完全一样）。"""
    if isinstance(obj, str):
        try:
            obj = json.loads(obj)
        except Exception:
            return None
    if isinstance(obj, dict):
        for k in keys:
            if k in obj and obj[k] not in (None, '', []):
                return obj[k]
        for v in obj.values():
            f = _find(v, keys)
            if f is not None:
                return f
    if isinstance(obj, list):
        for v in obj:
            f = _find(v, keys)
            if f is not None:
                return f
    return None


def parse_callback(data):
    """钉钉卡片回调 → (outTrackId, userId, action)；action 是 done/hard/wrong 之一，认不出为 ''。"""
    if isinstance(data, str):
        data = json.loads(data)
    out = data.get('outTrackId') or _find(data, ['outTrackId']) or ''
    uid = data.get('userId') or _find(data, ['userId', 'staffId']) or ''
    act = _find(data.get('content') or data, ['actionIds', 'actionId', 'action'])
    if isinstance(act, list):
        act = act[0] if act else ''
    act = str(act or '')
    if act not in ACTIONS:                         # 按钮 ID 写成中文或带前缀的也认
        for k, name in ACTIONS.items():
            if k in act or name in act:
                act = k
                break
        else:
            act = ''
    return out, uid, act


def case_of(con, out_track_id):
    ensure(con)
    r = con.execute('SELECT case_id FROM card_instances WHERE out_track_id=?', (out_track_id,)).fetchone()
    if r:
        return r[0]
    m = re.match(r'kb(\d+)-', out_track_id or '')
    return int(m.group(1)) if m else None
