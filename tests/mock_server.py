"""模拟 经营宝(评价页+接口) / epassport 扫码登录 / 钉钉机器人 / Nginx 二维码静态目录"""
import base64, hashlib, hmac, json, os, re, sys, threading, time, urllib.parse, urllib.request
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler

PORT = int(sys.argv[1]); QR_DIR = sys.argv[2]; SECRET = 'SECtest123'
STATE = {'scanned': False, 'logged': False, 'msgs': [], 'api_calls': []}
LOG = sys.argv[3]

def fake_reviews(date, platform):
    n = {'2026-11-07': 7, '2026-11-08': 123}.get(date, 3)
    out = []
    for i in range(n):
        plat = 1 if i % 10 else 0
        if plat not in platform: continue
        out.append({'feedbackId': int(date.replace('-', '')) * 1000 + i, 'platform': plat, 'poiId': 100 + i % 5,
                    'poiName': f'大树餐厅（测试{i % 5}店）', 'city': '北京市', 'feedbackTime': f'{date.replace("-", "/")} 12:{i % 60:02d}',
                    'addTime': 1794100000000 + i, 'accurateScore': [0.5, 2, 3, 4.5, 5][i % 5],
                    'subScoreList': [{'name': '口味', 'score': '3.0'}, {'name': '服务', 'score': '4.0'}] + ([{'name': '性价比', 'score': '2.0'}] if plat == 0 else []),
                    'feedbackSource': '点评-普通评价' if plat else '美团-普通评价', 'merchantReplyList': [{'content': '谢谢<img src="x">'}] if i % 3 == 0 else [],
                    'pictures': [{}] * (i % 2), 'videos': [], 'badTags': ['上菜慢'] if i % 7 == 0 else [],
                    'content': f'<img src="e.png" style="w"/>第{i}条，炒饭偏"咸",\n餐具不干净&amp;服务慢'})
    return out

LOGIN_HTML = """<!doctype html><html><body style="margin:0">
<div class="app"><div class="appContent"><div class="loginWrapper" style="position:relative;width:560px;height:500px;margin:80px auto;border:1px solid #ccc">
<div id="acct">账号登录 验证码登录</div>
<div id="corner" style="position:absolute;right:0;top:0;width:50px;height:50px;background:#999"></div>
</div></div></div>
<script>
document.getElementById('corner').onclick=()=>{
  const c=document.createElement('canvas');c.width=480;c.height=480;
  const g=c.getContext('2d');for(let i=0;i<4000;i++){g.fillStyle=Math.random()>.5?'#000':'#fff';g.fillRect(Math.random()*480|0,Math.random()*480|0,8,8);}
  document.getElementById('acct').remove(); document.querySelector('.loginWrapper').appendChild(c);
};
setInterval(async()=>{const r=await fetch('/status').then(r=>r.json());if(r.scanned){location.href='/bizaccount/biz-choice.html';}},1000);
</script></body></html>"""

BIZ_HTML = """<!doctype html><html><body><div onclick="this.dataset.sel=1;window.sel=1">我是餐饮商家</div><div>我是非餐饮商家</div>
<button onclick="if(window.sel){fetch('/do_login').then(()=>location.href='/meishi')}">确定</button></body></html>"""

class H(BaseHTTPRequestHandler):
    def log_message(self, *a): pass
    def send(self, code, body, ctype='text/html; charset=utf-8', headers=None):
        b = body if isinstance(body, bytes) else body.encode()
        self.send_response(code); self.send_header('Content-Type', ctype); self.send_header('Content-Length', str(len(b)))
        for k, v in (headers or {}).items(): self.send_header(k, v)
        self.end_headers(); self.wfile.write(b)
    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        if u.path == '/emis/evaluation/poi':
            if STATE['logged']: return self.send(200, '<html><body>评价管理</body></html>')
            return self.send(302, '', headers={'Location': '/epassport/portal/login?x=1'})
        if u.path == '/epassport/portal/login':
            if STATE['logged']: return self.send(302, '', headers={'Location': '/meishi'})
            return self.send(200, LOGIN_HTML)
        if u.path == '/bizaccount/biz-choice.html': return self.send(200, BIZ_HTML)
        if u.path == '/meishi': return self.send(200, '<html>首页</html>')
        if u.path == '/status': return self.send(200, json.dumps({'scanned': STATE['scanned']}), 'application/json')
        if u.path == '/do_login': STATE['logged'] = True; return self.send(200, 'ok')
        if u.path.startswith('/review-qr/'):
            p = os.path.join(QR_DIR, os.path.basename(u.path))
            if os.path.exists(p): return self.send(200, open(p, 'rb').read(), 'image/png')
            return self.send(404, 'nf')
        if u.path.startswith('/files/'):
            return self.send(200, b'\x89PNG\r\n\x1a\n' + b'0' * 2000, 'image/png')
        if u.path == '/state': return self.send(200, json.dumps(STATE, ensure_ascii=False), 'application/json')
        self.send(404, 'nf')
    def do_PUT(self):
        n = int(self.headers.get('Content-Length') or 0)
        body = self.rfile.read(n).decode()
        if urllib.parse.urlparse(self.path).path == '/v1.0/card/instances':
            assert self.headers.get('x-acs-dingtalk-access-token') == 'TOK123'
            STATE.setdefault('card_updates', []).append(json.loads(body))
            return self.send(200, json.dumps({'success': True}), 'application/json')
        self.send(404, 'nf')

    def do_POST(self):
        u = urllib.parse.urlparse(self.path); q = urllib.parse.parse_qs(u.query)
        raw = self.rfile.read(int(self.headers.get('Content-Length', 0))); self.rfile_body = raw
        body = raw.decode('utf-8', 'ignore')
        if u.path.endswith('getFeedbackListV2'):
            b = json.loads(body); STATE['api_calls'].append({k: b[k] for k in ('startDate', 'endDate', 'pageNo', 'platform')})
            assert b['startDate'] == b['endDate']
            allr = fake_reviews(b['startDate'], b['platform'])
            ps = b['pageSize']; page = allr[(b['pageNo'] - 1) * ps: b['pageNo'] * ps]
            return self.send(200, json.dumps({'data': {'data': {'total': len(allr), 'feedbacks': page}}}), 'application/json')
        if u.path == '/compatible-mode/v1/chat/completions':
            assert self.headers.get('Authorization') == 'Bearer sk-test'
            b = json.loads(body); _c = b['messages'][1]['content']; _i = min([i for i in (_c.find('{'), _c.find('[')) if i >= 0] or [0]); rv = json.JSONDecoder().raw_decode(_c[_i:])[0]
            sysmsg = b['messages'][0]['content']
            if '决策建议' in sysmsg:     # 创始人周报：决策建议
                STATE['advice_calls'] = STATE.get('advice_calls', 0) + 1
                adv = {'建议': [{'现象': '份量问题本周 2 条，涉及 2 家店', '判断': '产品层面', '建议': '复核招牌菜份量',
                                 '由谁决定': '行政总厨'}]}
                return self.send(200, json.dumps({'choices': [{'message': {'content': json.dumps(adv, ensure_ascii=False)}}]}), 'application/json')
            if '表扬' in sysmsg and isinstance(rv, list):   # AI 拆分：问题点 + 表扬（知识库编码）
                STATE['extract_calls'] = STATE.get('extract_calls', 0) + 1
                kw = [('虫', 'A1'), ('头发', 'A1'), ('拉肚子', 'A2'), ('咸', 'B1'), ('甜', 'B2'), ('份量', 'B10'),
                      ('量少', 'B10'), ('凉', 'B11'), ('慢', 'C1'), ('排队', 'C4'), ('态度', 'D1'), ('没人理', 'D2'),
                      ('脏', 'E2'), ('餐具', 'E1'), ('热', 'F2'), ('贵', 'G1'), ('团购', 'G2'), ('没去过', 'H1')]
                res = []
                for x in rv:
                    t = x['评价']
                    probs = [{'编码': c, '菜品': '叉烧' if '叉烧' in t else ('炒饭' if '炒饭' in t else ''), '描述': t[:12]}
                             for k, c in kw if k in t]
                    if not probs and float(x['星级'] or 0) <= 3.5:
                        probs = [{'编码': 'H2', '菜品': '', '描述': ''}]
                    pr = [{'对象': '员工', '名称': '小王', '描述': '很热情'}] if '小王' in t else (
                         [{'对象': '菜品', '名称': '咖喱面包鸡', '描述': '好吃'}] if '好吃' in t else [])
                    res.append({'id': x['id'], '问题': probs + [{'编码': 'ZZ'}], '表扬': pr})
                return self.send(200, json.dumps({'choices': [{'message': {'content': json.dumps({'结果': res}, ensure_ascii=False)}}]}), 'application/json')
            if isinstance(rv, list):   # 历史批量分类
                kw = [('咸','B1'),('甜','B2'),('油','B3'),('份量','B9'),('量少','B9'),('凉','B10'),('慢','C1'),('态度','D1'),('贵','G1'),('头发','A1'),('脏','E2')]
                res = []
                for i, x in enumerate(rv):
                    if i == 0 and len(rv) > 1: continue   # 故意漏一条，测单条重试
                    codes = [c for k, c in kw if k in x['评价']] or ['H2']
                    res.append({'id': x['id'], '问题': codes + ['ZZ'], '菜品': ['蜜汁叉烧'] if '叉烧' in x['评价'] else [], '摘要': x['评价'][:15]})
                return self.send(200, json.dumps({'choices':[{'message':{'content': json.dumps({'结果': res}, ensure_ascii=False)}}]}), 'application/json')
            STATE.setdefault('ai_calls', 0); STATE['ai_calls'] += 1
            c = rv.get('评价内容') or ''; star = float(rv.get('星级') or 0)
            if '虫' in c: out = {"类型":"食品安全","所有类型":["食品安全","服务"],"严重程度":"高","问题摘要":"菜里吃出小虫","整改方法":["今天午市前厨师长检查蔬菜清洗流程","店长致电顾客致歉"],"回复话术":"非常抱歉……","需要申诉":False,"申诉理由":"","需上报":True}
            elif '没去过' in c: out = {"类型":"疑似恶意或违规","所有类型":["疑似恶意或违规"],"严重程度":"中","问题摘要":"自称没到店却差评","整改方法":["店长今天在点评后台提交申诉"],"回复话术":"感谢关注……","需要申诉":True,"申诉理由":"未消费的不实评价","需上报":False}
            elif '偏咸' in c: out = {"类型":"出品","所有类型":["出品"],"严重程度":"低","问题摘要":"炒饭偏咸","整改方法":["厨师长复核炒饭盐量"],"回复话术":"谢谢反馈……","需要申诉":False,"申诉理由":"","需上报":False}
            elif star >= 4: out = {"类型":"无需处理","所有类型":[],"严重程度":"低","问题摘要":"","整改方法":[],"回复话术":"","需要申诉":False,"申诉理由":"","需上报":False}
            elif '餐具' in c: out = {"类型":"卫生与环境","所有类型":["卫生与环境","服务","上菜与排队"],"严重程度":"中","问题摘要":"餐具脏、服务慢","整改方法":["晚市前抽查20套餐具","班前会强调1分钟响应"],"回复话术":"抱歉……","需要申诉":False,"申诉理由":"","需上报":False}
            else: out = {"类型":"无需处理","所有类型":[],"严重程度":"中","问题摘要":"只打了低分","整改方法":["店长当天回复顾客","自查当天出品"],"回复话术":"您好……","需要申诉":False,"申诉理由":"","需上报":False}
            if '企业标准' in b['messages'][1]['content'] and out.get('整改方法'):   # 带知识库：引用条目编号
                import re as _re; ids = _re.findall(r'\[(K\d{3})\]', b['messages'][1]['content'])
                acts = list(out['整改方法'])
                acts[0] = acts[0] + f'［{ids[0]}］'
                if len(acts) > 1: acts[1] = acts[1] + '［待补充标准］'
                out = {**out, '整改方法': acts}
                STATE['kb_prompts'] = STATE.get('kb_prompts', 0) + 1
            text = ('好的，结果如下：' if '餐具' in c else '') + json.dumps(out, ensure_ascii=False)
            return self.send(200, json.dumps({'choices':[{'message':{'content': text}}]}), 'application/json')
        if u.path == '/v1.0/oauth2/accessToken':
            b = json.loads(body)
            if b.get('appKey') == 'dingkey' and b.get('appSecret') == 'dingsecret':
                return self.send(200, json.dumps({'accessToken': 'TOK123', 'expireIn': 7200}), 'application/json')
            return self.send(400, json.dumps({'code': 'invalidClientIdOrSecret'}), 'application/json')
        if u.path == '/topapi/v2/user/getbymobile':
            assert q['access_token'][0] == 'TOK123'
            m = json.loads(body)['mobile']
            if m in ('13800000000','13811112222'): return self.send(200, json.dumps({'errcode': 0, 'result': {'userid': 'U_'+m[-4:]}}), 'application/json')
            return self.send(200, json.dumps({'errcode': 60121, 'errmsg': '找不到该用户'}), 'application/json')
        if u.path == '/media/upload':
            assert q['access_token'][0] == 'TOK123' and q['type'][0] in ('image', 'file')
            STATE['upload_type'] = q['type'][0]
            raw = self.rfile_body if hasattr(self, 'rfile_body') else body.encode('latin-1', 'ignore')
            STATE['upload_png'] = b'\x89PNG' in raw; STATE['upload_bytes'] = len(raw)
            STATE['upload_ctype'] = self.headers.get('Content-Type', '')[:30]
            return self.send(200, json.dumps({'errcode': 0, 'media_id': '@lADP_media_1'}), 'application/json')
        if u.path == '/v1.0/robot/groupMessages/send':
            assert self.headers.get('x-acs-dingtalk-access-token') == 'TOK123'
            b = json.loads(body); p = json.loads(b['msgParam'])
            STATE.setdefault('group_msgs', []).append({'conv': b['openConversationId'], 'key': b['msgKey'],
                                                       'title': p.get('title'), 'text': p.get('text'), 'photo': p.get('photoURL')})
            open(LOG, 'a').write(json.dumps({'group_app': b}, ensure_ascii=False) + '\n')
            return self.send(200, json.dumps({'processQueryKey': 'pqk-g'}), 'application/json')
        if u.path == '/v1.0/card/instances/createAndDeliver':
            assert self.headers.get('x-acs-dingtalk-access-token') == 'TOK123'
            b = json.loads(body)
            if b['cardTemplateId'] == 'bad.schema':
                return self.send(400, json.dumps({'code': 'param.error', 'message': '模板不存在'}), 'application/json')
            STATE.setdefault('cards', []).append(b)
            return self.send(200, json.dumps({'success': True, 'result': {'outTrackId': b['outTrackId'],
                             'deliverResults': [{'spaceId': b['openSpaceId'], 'success': True}]}}), 'application/json')
        if u.path == '/v1.0/robot/messageFiles/download':
            b = json.loads(body)
            return self.send(200, json.dumps({'downloadUrl': f'http://127.0.0.1:{PORT}/files/{b["downloadCode"]}.png'}), 'application/json')
        if u.path == '/v1.0/robot/oToMessages/batchSend':
            assert self.headers.get('x-acs-dingtalk-access-token') == 'TOK123'
            b = json.loads(body); p = json.loads(b['msgParam'])
            STATE['msgs'].append({'robot': b['robotCode'], 'to': b['userIds'], 'key': b['msgKey'], 'title': p.get('title'), 'text': p.get('text'), 'photo': p.get('photoURL'), 'file': p.get('fileName')})
            open(LOG, 'a').write(json.dumps(b, ensure_ascii=False) + '\n')
            if b['msgKey'] == 'sampleImageMsg':
                def scan():
                    time.sleep(2); STATE['scanned'] = True
                threading.Thread(target=scan, daemon=True).start()
            return self.send(200, json.dumps({'processQueryKey': 'pqk1', 'invalidStaffIdList': [], 'flowControlledStaffIdList': []}), 'application/json')
        if u.path == '/robot/send':
            ts = q['timestamp'][0]; sign = q['sign'][0]
            exp = base64.b64encode(hmac.new(SECRET.encode(), f'{ts}\n{SECRET}'.encode(), hashlib.sha256).digest()).decode()
            ok = (sign == exp)
            msg = json.loads(body); STATE['msgs'].append({'sign_ok': ok, 'title': msg['markdown']['title'], 'at': msg['at']})
            open(LOG, 'a').write(json.dumps({'sign_ok': ok, 'msg': msg}, ensure_ascii=False) + '\n')
            # 收到二维码消息：像手机一样打开图片，然后“扫码”
            if '扫码' in msg['markdown']['title']:
                import re
                url = re.search(r'!\[[^\]]*\]\(([^)]+)\)', msg['markdown']['text']).group(1)
                def scan():
                    time.sleep(2)
                    data = urllib.request.urlopen(url).read()
                    STATE['qr_bytes'] = len(data); STATE['qr_png'] = data[:8] == b'\x89PNG\r\n\x1a\n'
                    STATE['scanned'] = True
                threading.Thread(target=scan, daemon=True).start()
            return self.send(200, json.dumps({'errcode': 0 if ok else 310000, 'errmsg': 'ok' if ok else 'sign not match'}), 'application/json')
        self.send(404, 'nf')

ThreadingHTTPServer(('127.0.0.1', PORT), H).serve_forever()
