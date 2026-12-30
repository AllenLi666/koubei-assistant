#!/usr/bin/env python3
"""
美团经营宝 · 点评 + 美团评价 每日下载（服务器版）

做的事：
  1. 打开经营宝评价页（浏览器登录状态保存在 chrome-profile/，下次直接复用）
  2. 如果登录已过期：截取扫码登录二维码 → 发到钉钉 → 等你用经营宝 App 扫码
  3. 按天逐日、逐页读取全部门店的点评 + 美团评价
  4. 保存 CSV + JSON 到 data/，并在钉钉发一条简短结果

用法：
  ./run.sh                          # 下载昨天（T-1），定时任务就是这样调用的
  ./run.sh --date 2026-11-05        # 下载某一天
  ./run.sh --date 2026-11-01~2026-11-07
  ./run.sh --date 近7天
  ./run.sh --platform dp            # 只下点评（mt = 只下美团，默认两个一起）
  ./run.sh --login                  # 只检查/完成登录，不下载
  ./run.sh --no-notify              # 不发钉钉（登录二维码除外）
  ./run.sh --test-notify            # 发一条测试消息，检查钉钉配置

只读取评价，不回复、不投诉、不修改任何数据。账号密码不保存在任何地方。
"""

import argparse
import asyncio
import base64
import csv
import datetime as dt
import fcntl
import json
import os
import re
import secrets
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from zoneinfo import ZoneInfo

from playwright.async_api import async_playwright

BASE = Path(__file__).resolve().parent
TZ = ZoneInfo('Asia/Shanghai')

EVAL_URL = os.environ.get('REVIEW_EVAL_URL') or 'https://ecom.meituan.com/emis/evaluation/poi'
LOGIN_URL = os.environ.get('REVIEW_LOGIN_URL') or (
    'https://epassport.meituan.com/portal/login?bg_source=1&service=com.sankuai.meishi.fe.ecom'
    '&part_type=0&feconfig=bssoify&biz_line=1&leftBottomLink=&signUpTarget=self&continue='
    + urllib.parse.quote('https://ecom.meituan.com/bizaccount/biz-choice.html?redirect_uri='
                         + urllib.parse.quote('https://ecom.meituan.com/meishi', safe=''), safe='')
)

PAGE_SIZE = 50
PAGE_GAP = 1.5          # 翻页间隔（秒），放慢一点
QR_REFRESH_SEC = 150    # 二维码多久刷新重发一次
QR_MAX_ROUNDS = 4       # 最多发几次二维码（约 10 分钟）

CSV_COLS = ['评价ID', '平台', '门店', '门店ID', '城市', '评价时间', '星级', '口味', '环境', '服务', '性价比',
            '来源', '团购', '回头客', '已回复', '商家回复', '图片数', '视频数', '差评标签', '评价内容']


def log(*a):
    print(f"[{dt.datetime.now(TZ):%m-%d %H:%M:%S}]", *a, flush=True)


# ---------------- 配置 ----------------
def load_env():
    env = {}
    p = BASE / '.env'
    if p.exists():
        for line in p.read_text(encoding='utf-8').splitlines():
            line = line.strip()
            if not line or line.startswith('#') or '=' not in line:
                continue
            k, v = line.split('=', 1)
            env[k.strip()] = v.strip().strip('"').strip("'")
    for k in list(env):
        env[k] = os.environ.get(k, env[k])
    return env


ENV = load_env()
DATA_DIR = Path(ENV.get('DATA_DIR') or BASE / 'data')
PROFILE_DIR = BASE / 'chrome-profile'

# 钉钉开放平台地址（测试时可用环境变量指向模拟服务）
DT_API = (os.environ.get('DINGTALK_API_BASE') or 'https://api.dingtalk.com').rstrip('/')
DT_OAPI = (os.environ.get('DINGTALK_OAPI_BASE') or 'https://oapi.dingtalk.com').rstrip('/')


# ---------------- 钉钉（企业内部应用机器人） ----------------
class DingTalk:
    """用企业内部应用的机器人私聊发消息、发图片。"""

    def __init__(self, env):
        self.app_key = env.get('DINGTALK_APP_KEY', '')
        self.app_secret = env.get('DINGTALK_APP_SECRET', '')
        self.robot_code = env.get('DINGTALK_ROBOT_CODE', '') or self.app_key
        self.mobiles = [m.strip() for m in env.get('DINGTALK_NOTIFY_MOBILES', '').split(',') if m.strip()]
        self._token, self._token_exp = '', 0
        self._uid = {}
        # 抄送：发给别人的消息另发一份给这些人过目。CC_MOBILES 没填时，试点模式抄送管理员；填 off 关闭
        cc = env.get('CC_MOBILES', '').strip()
        if cc.lower() == 'off':
            self.cc_mobiles = []
        elif cc:
            self.cc_mobiles = [m.strip() for m in cc.replace('，', ',').split(',') if m.strip()]
        else:
            pilot = env.get('DISPATCH_MODE', '').strip().lower() == 'pilot'
            self.cc_mobiles = list(self.mobiles) if pilot else []
        self.namer = None          # 手机号 → “门店 角色 姓名”，由 phase1 提供

    @property
    def ready(self):
        return bool(self.app_key and self.app_secret and self.mobiles)

    def _req(self, url, body=None, headers=None, data=None, method='POST'):
        h = {'Content-Type': 'application/json'}
        h.update(headers or {})
        if data is None and body is not None:
            data = json.dumps(body).encode()
        req = urllib.request.Request(url, data=data, headers=h, method=method)
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode() or '{}')
        except urllib.error.HTTPError as e:
            txt = e.read().decode(errors='ignore')[:300]
            raise RuntimeError(f'钉钉接口 HTTP {e.code}：{txt}')

    def token(self):
        if self._token and time.time() < self._token_exp - 300:
            return self._token
        r = self._req(f'{DT_API}/v1.0/oauth2/accessToken', {'appKey': self.app_key, 'appSecret': self.app_secret})
        if not r.get('accessToken'):
            raise RuntimeError(f'获取钉钉凭证失败，请检查 AppKey/AppSecret：{r}')
        self._token, self._token_exp = r['accessToken'], time.time() + int(r.get('expireIn', 7200))
        return self._token

    def userid(self, mobile):
        if mobile in self._uid:
            return self._uid[mobile]
        r = self._req(f'{DT_OAPI}/topapi/v2/user/getbymobile?access_token={self.token()}', {'mobile': mobile})
        uid = (r.get('result') or {}).get('userid') or r.get('userid')
        if r.get('errcode', 0) != 0 or not uid:
            raise RuntimeError(f'按手机号 {mobile[:3]}****{mobile[-4:]} 找不到钉钉成员'
                               f'（{r.get("errmsg", r)}）。请确认手机号正确、此人在组织内，且应用已开通“根据手机号获取成员”权限')
        self._uid[mobile] = uid
        return uid

    def upload_image(self, png, filename='qr.png'):
        boundary = '----rb' + secrets.token_hex(8)
        data = (f'--{boundary}\r\nContent-Disposition: form-data; name="media"; filename="{filename}"\r\n'
                f'Content-Type: image/png\r\n\r\n').encode() + png + f'\r\n--{boundary}--\r\n'.encode()
        r = self._req(f'{DT_OAPI}/media/upload?access_token={self.token()}&type=image', data=data,
                      headers={'Content-Type': f'multipart/form-data; boundary={boundary}'})
        if r.get('errcode', 0) != 0 or not r.get('media_id'):
            raise RuntimeError(f'上传二维码图片到钉钉失败：{r}')
        return r['media_id']

    def upload_file(self, path):
        """上传文件（如 xlsx）到钉钉，返回 media_id，用于发文件消息。"""
        path = Path(path)
        boundary = '----rb' + secrets.token_hex(8)
        fname = urllib.parse.quote(path.name)
        data = (f'--{boundary}\r\nContent-Disposition: form-data; name="media"; filename="{fname}"; '
                f"filename*=UTF-8''{fname}\r\nContent-Type: application/octet-stream\r\n\r\n").encode() \
            + path.read_bytes() + f'\r\n--{boundary}--\r\n'.encode()
        r = self._req(f'{DT_OAPI}/media/upload?access_token={self.token()}&type=file', data=data,
                      headers={'Content-Type': f'multipart/form-data; boundary={boundary}'})
        if r.get('errcode', 0) != 0 or not r.get('media_id'):
            raise RuntimeError(f'上传文件到钉钉失败：{r}')
        return r['media_id']

    def file(self, path, mobiles=None):
        path = Path(path)
        return self.send('sampleFile', {'mediaId': self.upload_file(path), 'fileName': path.name,
                                        'fileType': path.suffix.lstrip('.') or 'xlsx'}, mobiles)

    def who(self, mobile):
        try:
            name = self.namer(mobile) if self.namer else ''
        except Exception:
            name = ''
        return name or f'{mobile[:3]}****{mobile[-4:]}'

    def cc_copy(self, msg_key, msg_param, who, skip_uids=()):
        """把刚发出去的消息抄送一份，开头写明发给了谁。失败只记日志，不影响正式消息。"""
        for m in self.cc_mobiles:
            try:
                uid = self.userid(m)
                if uid in skip_uids:           # 本来就收到了，不重复发
                    continue
                if msg_key == 'sampleMarkdown':
                    param = {'title': '抄送 · ' + msg_param.get('title', ''),
                             'text': f'> 📋 抄送给你过目：已发给 {who}\n\n' + msg_param.get('text', '')}
                    self.send_uids([uid], msg_key, param, cc=False)
                else:
                    self.send_uids([uid], 'sampleMarkdown', {
                        'title': '抄送', 'text': f'> 📋 抄送给你过目：下面这个文件或图片已发给 {who}'}, cc=False)
                    self.send_uids([uid], msg_key, msg_param, cc=False)
            except Exception as e:
                log('抄送失败（不影响正式消息）：', e)

    def send(self, msg_key, msg_param, mobiles=None, cc=True):
        uids = [self.userid(m) for m in (mobiles or self.mobiles)]
        r = self._req(f'{DT_API}/v1.0/robot/oToMessages/batchSend',
                      {'robotCode': self.robot_code, 'userIds': uids, 'msgKey': msg_key,
                       'msgParam': json.dumps(msg_param, ensure_ascii=False)},
                      headers={'x-acs-dingtalk-access-token': self.token()})
        if not r.get('processQueryKey'):
            raise RuntimeError(f'钉钉发送失败：{r}')
        bad = (r.get('invalidStaffIdList') or []) + (r.get('flowControlledStaffIdList') or [])
        if bad:
            log(f'⚠ 有 {len(bad)} 人没收到（不在应用可见范围或被限流）')
        if cc and self.cc_mobiles:
            who = '、'.join(self.who(m) for m in (mobiles or self.mobiles))
            self.cc_copy(msg_key, msg_param, who + (f'（⚠ 其中 {len(bad)} 人没收到）' if bad else ''), uids)
        return True

    def send_uids(self, uids, msg_key, msg_param, cc=True):
        """按钉钉 userId 私聊发送（店长回复时已知 userId，不必再查手机号）。"""
        r = self._req(f'{DT_API}/v1.0/robot/oToMessages/batchSend',
                      {'robotCode': self.robot_code, 'userIds': list(uids), 'msgKey': msg_key,
                       'msgParam': json.dumps(msg_param, ensure_ascii=False)},
                      headers={'x-acs-dingtalk-access-token': self.token()})
        if not r.get('processQueryKey'):
            raise RuntimeError(f'钉钉发送失败：{r}')
        if cc and self.cc_mobiles:
            ms = [self.mobile_of(u) for u in uids]
            self.cc_copy(msg_key, msg_param, '、'.join(self.who(m) if m else u for m, u in zip(ms, uids)), uids)
        return True

    def group_send(self, open_conversation_id, msg_key, msg_param):
        """企业应用机器人发群消息（机器人需已在群里）。"""
        r = self._req(f'{DT_API}/v1.0/robot/groupMessages/send',
                      {'robotCode': self.robot_code, 'openConversationId': open_conversation_id,
                       'msgKey': msg_key, 'msgParam': json.dumps(msg_param, ensure_ascii=False)},
                      headers={'x-acs-dingtalk-access-token': self.token()})
        if not r.get('processQueryKey'):
            raise RuntimeError(f'群消息发送失败：{r}')
        if self.cc_mobiles:
            self.cc_copy(msg_key, msg_param, '监督群')
        return True

    def download_file(self, download_code):
        """下载用户发给机器人的图片，返回字节。"""
        r = self._req(f'{DT_API}/v1.0/robot/messageFiles/download',
                      {'robotCode': self.robot_code, 'downloadCode': download_code},
                      headers={'x-acs-dingtalk-access-token': self.token()})
        url = r.get('downloadUrl')
        if not url:
            raise RuntimeError(f'获取图片下载地址失败：{r}')
        with urllib.request.urlopen(url, timeout=30) as resp:
            return resp.read()

    def mobile_of(self, uid):
        for m, u in self._uid.items():
            if u == uid:
                return m
        return None

    def markdown(self, title, text, mobiles=None, cc=True):
        return self.send('sampleMarkdown', {'title': title, 'text': text}, mobiles, cc)

    def image(self, png, mobiles=None, cc=True):
        return self.send('sampleImageMsg', {'photoURL': self.upload_image(png)}, mobiles, cc)


DT = DingTalk(ENV)


def ding(title, text, **_):
    """发文字通知；失败只记日志，不影响主流程。"""
    if not DT.ready:
        log('（未配置钉钉，跳过通知）', title)
        return False
    try:
        return DT.markdown(title, text)
    except Exception as e:
        log('钉钉通知失败：', e)
        return False


# ---------------- 日期 ----------------
def parse_one(s, today):
    s = s.strip()
    if s in ('昨天', '昨日'):
        return today - dt.timedelta(days=1)
    if s == '前天':
        return today - dt.timedelta(days=2)
    if s in ('今天', '今日'):
        return today
    m = re.fullmatch(r'(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?', s) or re.fullmatch(r'(\d{4})(\d{2})(\d{2})', s)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r'(\d{1,2})[-/.月](\d{1,2})日?', s) or re.fullmatch(r'(\d{2})(\d{2})', s)
    if m:
        d = dt.date(today.year, int(m[1]), int(m[2]))
        return d.replace(year=today.year - 1) if d > today else d
    raise ValueError(f'看不懂「{s}」这个日期，可以写成 2026-11-05／11-05／昨天')


def resolve_range(arg, today=None):
    today = today or dt.datetime.now(TZ).date()
    yesterday = today - dt.timedelta(days=1)
    s = (arg or '').replace(' ', '')
    if not s:
        b = e = yesterday
    elif re.fullmatch(r'(近|最近)\d{1,2}天', s):
        n = int(re.search(r'\d+', s)[0])
        e, b = yesterday, yesterday - dt.timedelta(days=max(n, 1) - 1)
    elif re.search(r'~|～|至|到', s):
        a, c = re.split(r'~|～|至|到', s, maxsplit=1)
        b, e = parse_one(a, today), parse_one(c, today)
    else:
        b = e = parse_one(s, today)
    if b > e:
        b, e = e, b
    if b > today:
        raise ValueError(f'{b} 还没到，没有评价可下载')
    if (e - b).days + 1 > 90:
        raise ValueError('单次最多 90 天，请分段下载')
    days = [b + dt.timedelta(days=i) for i in range((e - b).days + 1)]
    label = f'{b}' if b == e else f'{b}_至_{e}'
    return days, label


# ---------------- 页面内代码 ----------------
# 在经营宝页面里发请求：美团安全组件会自动给请求加签名，所以必须在页面内发。
FETCH_JS = r"""
async (body) => {
  function clean(html){
    return String(html || '')
      .replace(/<img[^>]*>/gi, '').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')
      .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
      .replace(/[ \t]+\n/g, '\n').trim();
  }
  function slim(f){
    const sub = {};
    (f.subScoreList || []).forEach(s => { sub[s.name] = s.score; });
    const rep = (f.merchantReplyList && f.merchantReplyList[0]) || (f.replyList && f.replyList[0]) || null;
    return {
      评价ID: f.feedbackId,
      平台: f.platform === 1 ? '点评' : (f.platform === 0 ? '美团' : String(f.platform)),
      门店ID: f.poiId, 门店: f.poiName || '', 城市: f.city || '',
      评价时间: f.feedbackTime || '', 时间戳: f.addTime || null,
      星级: f.accurateScore != null ? f.accurateScore : f.score,
      口味: sub['口味'] || '', 环境: sub['环境'] || '', 服务: sub['服务'] || '', 性价比: sub['性价比'] || '',
      来源: f.feedbackSource || f.sourceDesc || '', 团购: f.dealName || '',
      回头客: !!f.returnedCustomer,
      已回复: !!(f.hasBizReplyed || (f.merchantReplyList || []).length || (f.replyList || []).length),
      商家回复: rep ? clean(rep.content) : '',
      图片数: (f.pictures || []).length, 视频数: (f.videos || []).length,
      差评标签: (f.badTags || []).map(t => typeof t === 'string' ? t : (t.name || t.tagName || '')).filter(Boolean).join('、'),
      评价内容: clean(f.content)
    };
  }
  const url = '/emis/gw/rpc/TFeedBackDownloadPCService/getFeedbackListV2?_tm=' + Date.now()
            + '&yodaReady=h5&csecplatform=4&csecversion=4.3.0';
  const text = await new Promise((resolve) => {
    const x = new XMLHttpRequest();
    x.open('POST', url);
    x.setRequestHeader('Content-Type', 'application/json');
    x.timeout = 30000;
    x.onload = () => resolve(x.responseText || '');
    x.onerror = () => resolve('__NETWORK_ERROR__');
    x.ontimeout = () => resolve('__TIMEOUT__');
    x.send(JSON.stringify(body));
  });
  try {
    const r = JSON.parse(text);
    const d = r && r.data && r.data.data;
    if (d && Array.isArray(d.feedbacks)) return { ok: true, total: d.total, list: d.feedbacks.map(slim) };
  } catch (e) {}
  return { ok: false, msg: String(text).slice(0, 300) };
}
"""


def is_login_url(url):
    return bool(re.search(r'epassport|bizaccount/login|/login', url))


# ---------------- 登录 ----------------
async def login_frame(page):
    for f in page.frames:
        if 'epassport' in f.url:
            return f
    return page.main_frame


async def show_qr(page):
    """打开扫码登录页，切换到二维码，返回 PNG 字节。"""
    await page.goto(LOGIN_URL, wait_until='domcontentloaded', timeout=60000)
    await page.wait_for_timeout(3000)
    if not is_login_url(page.url):
        return None  # 已经登录了
    frame = await login_frame(page)
    for _ in range(3):
        canvas = frame.locator('canvas')
        if await canvas.count() and await canvas.first.is_visible():
            break
        # 二维码切换按钮在登录卡片右上角
        wrap = frame.locator('.loginWrapper').first
        box = await wrap.bounding_box() if await wrap.count() else None
        if box:
            await page.mouse.click(box['x'] + box['width'] - 18, box['y'] + 18)
        else:
            vw = page.viewport_size['width']
            await page.mouse.click(vw - 30, 30)
        await page.wait_for_timeout(2000)
    for _ in range(10):
        data_url = await frame.evaluate(
            "() => { const c = document.querySelector('canvas'); return c ? c.toDataURL('image/png') : '' }")
        if data_url and len(data_url) > 5000:
            return base64.b64decode(data_url.split(',', 1)[1])
        await page.wait_for_timeout(1000)
    raise RuntimeError('没有找到登录二维码，可能是登录页改版了')


async def handle_biz_choice(page):
    """扫码后可能出现“请选择登录的业务”，选餐饮商家。"""
    if 'biz-choice' not in page.url:
        return
    try:
        await page.get_by_text('我是餐饮商家').first.click(timeout=5000)
        await page.wait_for_timeout(500)
        await page.get_by_text('确定', exact=True).first.click(timeout=5000)
        await page.wait_for_timeout(3000)
    except Exception:
        pass


async def is_logged_in(page):
    await page.goto(EVAL_URL, wait_until='domcontentloaded', timeout=60000)
    await page.wait_for_timeout(4000)
    return not is_login_url(page.url)


async def ensure_login(page):
    if await is_logged_in(page):
        log('登录状态有效')
        return True

    log('登录已过期，开始扫码登录流程')
    if not DT.ready:
        raise RuntimeError('登录已过期，但 .env 里钉钉没有配置完整，无法发送登录二维码')
    # 登录二维码发给谁：DINGTALK_LOGIN_MOBILES（可填多人），没填就发给 DINGTALK_NOTIFY_MOBILES
    qr_to = [m.strip() for m in ENV.get('DINGTALK_LOGIN_MOBILES', '').split(',') if m.strip()] or None
    for rnd in range(1, QR_MAX_ROUNDS + 1):
        png = await show_qr(page)
        if png is None:
            break
        left = QR_MAX_ROUNDS - rnd
        DT.markdown('经营宝需要扫码登录',
                    '### 经营宝登录已过期，请扫码  \n\n'
                    '打开 **经营宝 App → 我的 → 右上角扫一扫**，扫下一条消息里的二维码  \n\n'
                    f'二维码约 {QR_REFRESH_SEC // 60} 分钟有效'
                    + (f'，过期会自动重发（还剩 {left} 次）' if left else '，这是最后一次') +
                    '  \n\n> 任意一人扫码即可，扫码后服务器会自动继续下载评价',
                    mobiles=qr_to, cc=False)          # 登录二维码不抄送
        DT.image(png, mobiles=qr_to, cc=False)
        log(f'已发送第 {rnd} 次登录二维码，等待扫码…')

        deadline = time.time() + QR_REFRESH_SEC
        while time.time() < deadline:
            await page.wait_for_timeout(3000)
            if not is_login_url(page.url):
                await handle_biz_choice(page)
                if await is_logged_in(page):
                    log('扫码登录成功')
                    try:
                        DT.markdown('经营宝登录成功', '✅ 经营宝已登录，其他人不用再扫码', mobiles=qr_to, cc=False)
                    except Exception as e:
                        log('登录成功通知发送失败：', e)
                    return True
    if await is_logged_in(page):
        return True
    raise RuntimeError(f'约 {QR_REFRESH_SEC * QR_MAX_ROUNDS // 60} 分钟内没有扫码，本次未下载。可在服务器执行 ./run.sh 重新触发。')


# ---------------- 下载 ----------------
async def download(page, days, platform):
    await page.goto(EVAL_URL, wait_until='load', timeout=60000)
    await page.wait_for_timeout(4000)  # 等页面安全组件初始化
    if is_login_url(page.url):
        raise RuntimeError('打开评价页时发现未登录')

    base = {'pageSize': PAGE_SIZE, 'platform': platform,
            'stars': ['0.5', '1', '1.5', '2', '2.5', '3', '3.5', '4', '4.5', '5'],
            'referTag': [3, 1], 'poiIds': ['-1'], 'sources': [], 'timeType': 'custom', 'dealIds': []}
    seen, total = {}, 0
    for day in days:
        ds = day.isoformat()
        before, day_total = len(seen), None
        for page_no in range(1, 201):
            body = {**base, 'startDate': ds, 'endDate': ds, 'pageNo': page_no}
            res = await page.evaluate(FETCH_JS, body)
            if not res.get('ok'):
                log(f'{ds} 第 {page_no} 页读取失败（{res.get("msg", "")[:80]}），5 秒后重试')
                await asyncio.sleep(5)
                res = await page.evaluate(FETCH_JS, body)
                if not res.get('ok'):
                    raise RuntimeError(f'{ds} 第 {page_no} 页读取失败：{res.get("msg", "")[:150]}')
            if day_total is None:
                day_total = res.get('total') or 0
            for r in res['list']:
                seen[r['评价ID']] = r
            if not res['list'] or len(seen) - before >= day_total:
                break
            await asyncio.sleep(PAGE_GAP)
        total += day_total or 0
        got = len(seen) - before
        log(f'{ds}：{got} 条' + (f'（⚠ 平台显示 {day_total} 条）' if got < (day_total or 0) else ''))
        await asyncio.sleep(PAGE_GAP)
    rows = sorted(seen.values(), key=lambda r: r.get('时间戳') or 0)
    return rows, total


def save(rows, total, label, plat_name):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    stem = DATA_DIR / f'{plat_name}评价_{label}'
    tmp = stem.with_suffix('.csv.part')
    with open(tmp, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(CSV_COLS)
        for r in rows:
            w.writerow(['是' if r.get(c) is True else '否' if r.get(c) is False else r.get(c, '') for c in CSV_COLS])
    tmp.replace(stem.with_suffix('.csv'))
    tmp = stem.with_suffix('.json.part')
    tmp.write_text(json.dumps({'下载时间': dt.datetime.now(TZ).isoformat(timespec='seconds'), '范围': label,
                               '平台': plat_name, '平台显示总数': total, '实际条数': len(rows), '评价': rows},
                              ensure_ascii=False, indent=2), encoding='utf-8')
    tmp.replace(stem.with_suffix('.json'))
    return stem.with_suffix('.csv')


# ---------------- 主流程 ----------------
async def main():
    ap = argparse.ArgumentParser(description='美团经营宝 点评+美团评价 下载（服务器版）')
    ap.add_argument('--date', '-d', default='')
    ap.add_argument('--platform', '-p', default='all', choices=['all', 'dp', 'mt'])
    ap.add_argument('--login', action='store_true', help='只检查/完成登录')
    ap.add_argument('--no-notify', action='store_true')
    ap.add_argument('--test-notify', action='store_true', help='只发一条钉钉测试消息')
    opt = ap.parse_args()
    if opt.test_notify:
        if not DT.ready:
            raise RuntimeError('.env 里钉钉配置不完整：需要 DINGTALK_APP_KEY、DINGTALK_APP_SECRET、DINGTALK_NOTIFY_MOBILES')
        DT.markdown('测试消息', '✅ 钉钉配置正确，评价助手可以给你发消息了')
        log('✓ 测试消息已发送，请在钉钉查看')
        return

    days, label = resolve_range(opt.date)
    platform = {'all': [0, 1], 'dp': [1], 'mt': [0]}[opt.platform]
    plat_name = {'all': '点评美团', 'dp': '点评', 'mt': '美团'}[opt.platform]
    if not opt.login:
        log(f'下载范围：{days[0]} ~ {days[-1]}　平台：{plat_name}　门店：全部')

    PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    t0 = time.time()
    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            str(PROFILE_DIR), headless=False, locale='zh-CN', timezone_id='Asia/Shanghai',
            viewport={'width': 1366, 'height': 860},
            args=['--disable-blink-features=AutomationControlled', '--no-first-run', '--disable-dev-shm-usage'])
        try:
            page = ctx.pages[0] if ctx.pages else await ctx.new_page()
            await ensure_login(page)
            if opt.login:
                log('✓ 登录状态正常')
                return
            rows, total = await download(page, days, platform)
        finally:
            await ctx.close()

    csv_path = save(rows, total, label, plat_name)
    dp = sum(1 for r in rows if r['平台'] == '点评')
    mt = sum(1 for r in rows if r['平台'] == '美团')
    low = sum(1 for r in rows if float(r.get('星级') or 0) <= 3)
    unreplied = sum(1 for r in rows if not r.get('已回复'))
    stores = len({r['门店'] for r in rows})
    warn = '' if len(rows) >= total else f'\n\n⚠ 实际 {len(rows)} 条，少于平台显示的 {total} 条'
    log(f'✓ 已保存 {csv_path}（{len(rows)} 条，{stores} 家门店；点评 {dp}，美团 {mt}；'
        f'3 星及以下 {low}，未回复 {unreplied}）耗时 {time.time() - t0:.0f} 秒')
    if not opt.no_notify:
        ding('评价下载完成',
             f'### 评价下载完成 {label}\n\n'
             f'- 共 **{len(rows)}** 条（点评 {dp}，美团 {mt}），{stores} 家门店\n'
             f'- 3 星及以下 **{low}** 条，未回复 **{unreplied}** 条{warn}')


def run():
    (BASE / 'logs').mkdir(exist_ok=True)
    lock = open(BASE / '.run.lock', 'w')
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        log('已有一个任务在运行（可能在等扫码），本次跳过')
        sys.exit(0)
    try:
        asyncio.run(main())
    except Exception as e:
        log('✗', e)
        if '--no-notify' not in sys.argv and '--test-notify' not in sys.argv:
            ding('评价下载失败', f'### ❌ 评价下载失败\n\n{e}\n\n可在服务器执行 `./run.sh` 重试')
        sys.exit(1)


if __name__ == '__main__':
    run()
