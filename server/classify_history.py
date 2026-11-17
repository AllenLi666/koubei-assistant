#!/usr/bin/env python3
"""
历史评价批量分类：把一段时间的中差评按统一的“问题清单”分类，统计各问题出现频次（由高到低），
给品牌部按问题类型制定操作方法用。

用法（在服务器 ~/review-bot 下）：
    ./classify.sh 评价导出.xlsx                 # 默认只分 3.5 星及以下
    ./classify.sh 评价导出.xlsx --include-mid   # 连 4–4.5 星一起（量大很多，先跑默认的）
    ./classify.sh 评价导出.xlsx --limit 40      # 先试 40 条看效果

中途断了直接重跑，已分过的不会重复调用 AI（结果缓存在 data/history_cache.jsonl）。
输出：data/问题分类统计_<文件名>.xlsx
"""
import argparse
import concurrent.futures as cf
import json
import re
import sys
import threading
import time
import urllib.request
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import phase1 as p1  # noqa: E402

log = p1.log

# 统一问题清单：(编码, 大类, 细类)。AI 只能从这里选，频次才能合计。
PROBLEMS = [
    ('A1', '食品安全', '异物（头发、虫、塑料等）'),
    ('A2', '食品安全', '吃后不适、拉肚子'),
    ('A3', '食品安全', '食材变质、不新鲜、有异味'),
    ('B1', '出品-口味', '偏咸'),
    ('B2', '出品-口味', '偏甜'),
    ('B3', '出品-口味', '油腻'),
    ('B4', '出品-口味', '味道淡、没味道'),
    ('B5', '出品-口味', '味道一般、不好吃'),
    ('B6', '出品-口味', '不正宗、和粤菜/预期不符'),
    ('B7', '出品-口感', '肉老、柴、硬'),
    ('B8', '出品-口感', '口感差（不脆、太软、夹生、过火）'),
    ('B9', '出品-份量', '份量少、肉少'),
    ('B10', '出品-温度', '菜凉了、不够热'),
    ('B11', '出品-卖相', '卖相差、与图片或描述不符'),
    ('B12', '出品-稳定性', '品质下降、和以前不一样'),
    ('C1', '上菜与排队', '上菜慢、等菜久'),
    ('C2', '上菜与排队', '上错菜、漏菜、顺序乱'),
    ('C3', '上菜与排队', '售罄未提前告知'),
    ('C4', '上菜与排队', '等位久、排队混乱'),
    ('D1', '服务', '态度差、不耐烦'),
    ('D2', '服务', '叫人没人理、响应慢'),
    ('D3', '服务', '服务失误（下错单、弄洒、忘记需求）'),
    ('D4', '服务', '推销、催促、赶人翻台'),
    ('D5', '服务', '投诉或纠纷处理不当'),
    ('E1', '卫生', '餐具、杯子不干净'),
    ('E2', '卫生', '桌面、地面、座位不干净'),
    ('E3', '卫生', '洗手间问题'),
    ('E4', '卫生', '有虫鼠、苍蝇（环境里）'),
    ('F1', '环境设施', '嘈杂、吵'),
    ('F2', '环境设施', '太热、太冷、通风差、油烟味'),
    ('F3', '环境设施', '座位拥挤、不舒适、桌子小'),
    ('F4', '环境设施', '设施损坏、灯光等硬件问题'),
    ('G1', '价格与团购', '贵、不值、性价比低'),
    ('G2', '价格与团购', '团购券或优惠不能用、核销问题'),
    ('G3', '价格与团购', '收费不透明、多收费、结账问题'),
    ('H1', '其他', '疑似恶意、与本店无关'),
    ('H2', '其他', '只有情绪、没有具体问题'),
    ('H9', '其他', '其他（不属于以上任何一项）'),
]
P = {c: (big, small) for c, big, small in PROBLEMS}

PROMPT = """你是连锁粤菜品牌“大树餐厅”的顾客评价分析员。下面是一批大众点评/美团评价，请逐条找出顾客**抱怨的问题**，从问题清单里选编码。

问题清单（编码 大类/细类）：
{plist}

规则：
1. 一条评价可以有多个问题，全部列出；只列顾客明确抱怨的，夸奖的不算。
2. 份量少归 B9，不归价格；菜里吃出虫或头发归 A1，环境里看到虫归 E4。
3. 说“贵/不值”同时又说“份量少”，B9 和 G1 都选。
4. 只有低分或情绪、看不出具体问题，选 H2；找不到对应项才选 H9。
5. “菜品”写顾客点名有问题的菜名（原话里的菜名，最多 3 个），没有就空数组。
6. “摘要”用不超过 20 个字概括问题，只写评价里有的内容，不要编造。

只输出 JSON：{{"结果":[{{"id":"评价ID","问题":["B1","C1"],"菜品":["蜜汁叉烧"],"摘要":"叉烧偏咸，上菜慢"}}]}}，每条评价一项，id 原样返回。"""


def ai_batch(items):
    plist = '\n'.join(f'{c} {big}/{small}' for c, big, small in PROBLEMS)
    user = json.dumps([{'id': str(i['id']), '星级': i['star'], '评价': i['text'][:600]} for i in items],
                      ensure_ascii=False)
    body = {'model': p1.AI_MODEL, 'temperature': 0.1, 'response_format': {'type': 'json_object'},
            'messages': [{'role': 'system', 'content': PROMPT.format(plist=plist)},
                         {'role': 'user', 'content': user}]}
    last = None
    for attempt in range(4):
        try:
            req = urllib.request.Request(f'{p1.AI_BASE}/chat/completions', data=json.dumps(body).encode(),
                                         headers={'Content-Type': 'application/json',
                                                  'Authorization': f'Bearer {p1.AI_KEY}'})
            with urllib.request.urlopen(req, timeout=120) as r:
                txt = json.loads(r.read().decode())['choices'][0]['message']['content']
            m = re.search(r'\{.*\}', txt, re.S)
            res = json.loads(m.group(0))['结果']
            out = {}
            for x in res:
                codes = [c for c in (x.get('问题') or []) if c in P]
                out[str(x.get('id'))] = {'codes': list(dict.fromkeys(codes)) or ['H9'],
                                         'dishes': [str(d)[:20] for d in (x.get('菜品') or [])][:3],
                                         'summary': str(x.get('摘要') or '')[:40]}
            return out
        except Exception as e:
            last = e
            time.sleep(3 * (attempt + 1))
    raise RuntimeError(f'AI 调用失败：{last}')


def load_rows(path, include_mid):
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h or '').strip() for h in next(it)]
    ix = {h: i for i, h in enumerate(head)}
    need = ['评价ID', '评价门店', '星级分', '评价详情']
    miss = [n for n in need if n not in ix]
    if miss:
        raise SystemExit(f'表头缺少：{"、".join(miss)}（需要经营宝导出的评价表）')
    top = 4.5 if include_mid else 3.5
    rows = []
    for r in it:
        try:
            star = float(r[ix['星级分']])
        except (TypeError, ValueError):
            continue
        text = str(r[ix['评价详情']] or '').strip()
        if star > top or not text:
            continue
        get = lambda k: r[ix[k]] if k in ix else ''
        rows.append({'id': str(r[ix['评价ID']]), 'store': str(r[ix['评价门店']] or ''), 'star': star, 'text': text,
                     'time': str(get('评价时间') or '')[:19], 'city': str(get('城市') or ''),
                     'platform': str(get('平台') or '')})
    return rows


def write_xlsx(path, rows, res, src_name, include_mid):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    F = 'Arial'
    hf, hfill = Font(name=F, bold=True, color='FFFFFF'), PatternFill('solid', fgColor='2F5D50')
    inp = PatternFill('solid', fgColor='FFF2CC')
    wb = Workbook()

    def sheet(ws, head, widths):
        ws.append(head)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for c in ws[1]:
            c.font, c.fill = hf, hfill
            c.alignment = Alignment(vertical='center', wrap_text=True)
        ws.freeze_panes = 'A2'

    n = len(rows)
    by_code, stores, dishes, examples = Counter(), defaultdict(set), defaultdict(Counter), defaultdict(list)
    big_cnt = Counter()
    for r in rows:
        x = res[r['id']]
        bigs = set()
        for c in x['codes']:
            by_code[c] += 1
            stores[c].add(p1.norm(r['store']))
            bigs.add(P[c][0].split('-')[0])
            for d in x['dishes']:
                dishes[c][d] += 1
            if len(examples[c]) < 3 and x['summary']:
                examples[c].append(f"{r['store'].replace('大树餐厅', '')}：{x['summary']}")
        for b in bigs:
            big_cnt[b] += 1
    plats = '、'.join(sorted({r['platform'] for r in rows if r['platform']})) or '未注明'
    scope = '4.5 星及以下' if include_mid else '3.5 星及以下'

    # 1. 问题频次（细类）
    ws = wb.active
    ws.title = '问题频次'
    ws.append([f'数据：{src_name}；平台：{plats}；范围：{scope}、有文字的评价共 {n} 条；'
               f'一条评价可能有多个问题，所以频次合计大于条数。黄色列由品牌部填写。'])
    ws['A1'].font = Font(name=F, italic=True, color='666666')
    ws.append([])
    head = ['排名', '大类', '问题', '出现次数', '占评价条数', '涉及门店数', '问题最多的菜', '典型评价（AI 摘要）',
            '品牌部操作方法（请填写）', '负责岗位（请填写）']
    ws.append(head)
    for c in ws[3]:
        c.font, c.fill = hf, hfill
        c.alignment = Alignment(vertical='center', wrap_text=True)
    for i, w in enumerate([6, 12, 30, 10, 11, 10, 28, 46, 40, 14], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A4'
    for k, (c, cnt) in enumerate(by_code.most_common(), 1):
        row = 3 + k
        ws.append([k, P[c][0], P[c][1], cnt, f'=D{row}/{n}', len(stores[c]),
                   '、'.join(f'{d}({m})' for d, m in dishes[c].most_common(3)),
                   '\n'.join(examples[c]), '', ''])
        ws.cell(row, 5).number_format = '0.0%'
        for col in (9, 10):
            ws.cell(row, col).fill = inp
        for cell in ws[row]:
            cell.font = Font(name=F)
            cell.alignment = Alignment(vertical='top', wrap_text=True)

    # 2. 大类
    ws = wb.create_sheet('大类汇总')
    sheet(ws, ['大类', '涉及评价条数', '占评价条数'], [14, 14, 12])
    for k, (b, cnt) in enumerate(big_cnt.most_common(), 2):
        ws.append([b, cnt, f'=B{k}/{n}'])
        ws.cell(k, 3).number_format = '0.0%'
    ws.append([])
    ws.append([f'一条评价若同时有出品和服务问题，两个大类各算 1 条；分母 = {n} 条评价。'])

    # 3. 菜品
    ws = wb.create_sheet('菜品问题')
    sheet(ws, ['菜品', '被抱怨次数', '主要问题'], [26, 12, 60])
    dish_total, dish_prob = Counter(), defaultdict(Counter)
    for r in rows:
        x = res[r['id']]
        for d in x['dishes']:
            dish_total[d] += 1
            for c in x['codes']:
                if c[0] in 'AB':
                    dish_prob[d][P[c][1]] += 1
    for d, cnt in dish_total.most_common(80):
        ws.append([d, cnt, '、'.join(f'{p}({m})' for p, m in dish_prob[d].most_common(4))])
    ws.append([])
    ws.append(['菜名按顾客原话统计，同一道菜的不同叫法可能分开计数。'])

    # 4. 门店 × 大类
    ws = wb.create_sheet('门店×大类')
    bigs = [b for b, _ in big_cnt.most_common()]
    sheet(ws, ['门店', '中差评条数'] + bigs, [26, 12] + [11] * len(bigs))
    st_rows, st_big = Counter(), defaultdict(Counter)
    for r in rows:
        s = r['store']
        st_rows[s] += 1
        for b in {P[c][0].split('-')[0] for c in res[r['id']]['codes']}:
            st_big[s][b] += 1
    for s, cnt in st_rows.most_common():
        ws.append([s, cnt] + [st_big[s][b] for b in bigs])

    # 5. 明细
    ws = wb.create_sheet('明细')
    sheet(ws, ['评价ID', '评价时间', '城市', '门店', '星级', '问题编码', '大类', '问题', '菜品', 'AI 摘要', '评价原文'],
          [13, 18, 8, 22, 6, 12, 16, 36, 20, 26, 80])
    for r in rows:
        x = res[r['id']]
        ws.append([r['id'], r['time'], r['city'], r['store'], r['star'], ','.join(x['codes']),
                   '、'.join(dict.fromkeys(P[c][0] for c in x['codes'])), '、'.join(P[c][1] for c in x['codes']),
                   '、'.join(x['dishes']), x['summary'], r['text']])
    ws.auto_filter.ref = ws.dimensions

    # 6. 问题清单
    ws = wb.create_sheet('问题清单')
    sheet(ws, ['编码', '大类', '问题'], [8, 14, 36])
    for row in PROBLEMS:
        ws.append(list(row))
    wb.save(path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsx')
    ap.add_argument('--include-mid', action='store_true', help='连 4–4.5 星一起分类')
    ap.add_argument('--limit', type=int, default=0, help='只分前 N 条（试跑）')
    ap.add_argument('--batch', type=int, default=20)
    ap.add_argument('--workers', type=int, default=4)
    opt = ap.parse_args()
    if not p1.AI_KEY:
        raise SystemExit('.env 里没有配置 DASHSCOPE_API_KEY')
    src = Path(opt.xlsx)
    rows = load_rows(src, opt.include_mid)
    if opt.limit:
        rows = rows[:opt.limit]
    log(f'读取 {src.name}：需要分类 {len(rows)} 条')
    cache_path = p1.DATA_DIR / 'history_cache.jsonl'
    p1.DATA_DIR.mkdir(parents=True, exist_ok=True)
    res = {}
    if cache_path.exists():
        for line in cache_path.read_text(encoding='utf-8').splitlines():
            try:
                d = json.loads(line)
                res[d['id']] = d['r']
            except Exception:
                pass
    todo = [r for r in rows if r['id'] not in res]
    log(f'已有缓存 {len(rows) - len(todo)} 条，本次调用 AI {len(todo)} 条')
    lock = threading.Lock()
    batches = [todo[i:i + opt.batch] for i in range(0, len(todo), opt.batch)]
    done, failed = 0, 0

    def run(b):
        out = ai_batch(b)
        miss = [x for x in b if x['id'] not in out]
        if miss and len(b) > 1:          # 漏了的单条重试
            for x in miss:
                out.update(ai_batch([x]))
        return b, out

    with cf.ThreadPoolExecutor(opt.workers) as ex, open(cache_path, 'a', encoding='utf-8') as fc:
        for fut in cf.as_completed([ex.submit(run, b) for b in batches]):
            try:
                b, out = fut.result()
            except Exception as e:
                failed += 1
                log('  ✗ 一批失败（重跑可补上）：', e)
                continue
            with lock:
                for x in b:
                    if x['id'] in out:
                        res[x['id']] = out[x['id']]
                        fc.write(json.dumps({'id': x['id'], 'r': out[x['id']]}, ensure_ascii=False) + '\n')
                fc.flush()
                done += len(b)
                if done % 200 < opt.batch or done == len(todo):
                    log(f'  进度 {done}/{len(todo)}')
    rows_ok = [r for r in rows if r['id'] in res]
    if len(rows_ok) < len(rows):
        log(f'⚠ 有 {len(rows) - len(rows_ok)} 条没分类成功，再运行一次同样的命令即可补上')
    out = p1.DATA_DIR / f'问题分类统计_{src.stem}.xlsx'
    write_xlsx(out, rows_ok, res, src.name, opt.include_mid)
    log(f'✓ 完成：已分类 {len(rows_ok)} 条，结果 {out}')


if __name__ == '__main__':
    main()
