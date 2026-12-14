#!/usr/bin/env python3
"""
总部人员和按角色发消息。

人员名单（config/门店人员名单.xlsx）里加一张表“总部人员”：角色、姓名、钉钉手机号、备注。
同一角色可以有多人（多行）。角色名用下面 ROLES 里的写法。
测试模式（DISPATCH_MODE=test）：所有消息发给管理员，并注明正式上线后发给谁。
试点模式（DISPATCH_MODE=pilot）：关于试点门店的单条消息（live=True）发给真人，其余发给管理员。
"""
import phase1 as p1
import review_bot as rb

ROLES = ['创始人', '合伙人', '运营总', '品牌部', '行政总厨', '产品研发负责人', '饮品研发总监', '工程总监',
         '品牌总', '财务总']


def load_hq():
    """返回 {角色: [(姓名, 手机号)]}；没有这张表返回 {}。"""
    if not p1.ROSTER_PATH.exists():
        return {}
    from openpyxl import load_workbook
    wb = load_workbook(p1.ROSTER_PATH, read_only=True, data_only=True)
    if '总部人员' not in wb.sheetnames:
        return {}
    out = {}
    for r in list(wb['总部人员'].iter_rows(values_only=True))[1:]:
        if not r or not r[0] or str(r[0]).strip() == '示例':
            continue
        role, name = str(r[0]).strip(), str(r[1] or '').strip()
        mob = str(r[2] or '').strip() if len(r) > 2 else ''
        out.setdefault(role, []).append((name, mob))
    return out


def notify_roles(roles, title, text, extra=(), live=None):
    """发给若干角色（总部人员表）+ extra 里的 (说明, 手机号)。返回实际收件说明。
    live：这条消息是否发给真人；不传时按模式（只有正式模式发真人；试点模式下汇总类消息发管理员）。"""
    live = (p1.MODE == 'live') if live is None else bool(live)
    hq = load_hq()
    targets = []                                  # (说明, 手机号)
    for role in roles:
        people = hq.get(role) or []
        if not people:
            targets.append((f'{role}（名单未填）', ''))
        for name, mob in people:
            targets.append((f'{role} {name}'.strip(), mob))
    targets += [t for t in extra if t]
    who = '、'.join(t[0] for t in targets) or '、'.join(roles)
    mobiles = sorted({m for _, m in targets if m})
    if live and mobiles:
        missing = [t[0] for t in targets if not t[1]]
        if missing:
            text += f"\n\n> ⚠ 名单里没有{'、'.join(missing)}的手机号，没能通知到"
        rb.DT.markdown(title, text, mobiles=mobiles)
        return who
    tag = '试点模式' if p1.MODE == 'pilot' else '测试模式'
    head = f'> {tag}：正式上线后发给 {who}' if not live else f'> ⚠ 名单里没有 {who} 的手机号，先发给你'
    rb.DT.markdown(title, head + '\n\n' + text)
    return who


def send_file_roles(roles, path):
    """把文件私聊发给若干角色；测试模式或没有手机号时发给管理员。失败只记日志（正文消息里已写了文件位置）。"""
    hq = load_hq()
    mobiles = sorted({m for r in roles for _, m in (hq.get(r) or []) if m})
    try:
        rb.DT.file(path, mobiles if p1.MODE == 'live' and mobiles else None)
        return True
    except Exception as e:  # 钉钉文件消息失败时不影响清单本身
        p1.log(f'⚠ 文件没发出去（{e}），文件在 {path}')
        return False


def store_people(store, store_id=''):
    """门店人员：{店长、厨师长、区域经理、区域总} → (姓名, 手机号)。有美团门店 ID 时按 ID 找（同名门店不混）。"""
    info = p1.roster_get(p1.load_roster(), store, store_id) or {}
    return {'店长': (info.get('manager', ''), info.get('manager_mobile', '')),
            '厨师长': (info.get('chef', ''), info.get('chef_mobile', '')),
            '区域经理': (info.get('area_mgr', ''), info.get('area_mgr_mobile', '')),
            '区域总': (info.get('area_head', ''), info.get('area_head_mobile', '')),
            '区域': info.get('region', '')}


def store_targets(store, roles, store_id=''):
    p = store_people(store, store_id)
    return [(f'{store}{r} {p[r][0]}'.strip(), p[r][1]) for r in roles if r in p]
