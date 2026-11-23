#!/usr/bin/env python3
"""
知识库效果对比：同一批差评，分别“不用知识库”和“用知识库”让 AI 给整改方法，生成对比表给营运评判。
不发钉钉、不写数据库。

用法（在 ~/review-bot 下）：
  ./kb_compare.sh --xlsx ~/评价1-10月.xlsx --sample 30     # 从经营宝导出表随机抽 30 条 3.5 星及以下
  ./kb_compare.sh --date 11-10                             # 用某天已下载的评价（4.5 星及以下）
  ./kb_compare.sh --date 近14天 --star 3.5 --sample 20     # 只看 3.5 星及以下
输出：data/知识库对比_<时间>.xlsx
"""
import argparse
import datetime as dt
import json
import random
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import phase1 as p1  # noqa: E402
import review_bot as rb  # noqa: E402


def from_xlsx(path, n, seed):
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = [str(h or '').strip() for h in next(it)]
    ix = {h: i for i, h in enumerate(head)}
    rows = []
    for r in it:
        try:
            star = float(r[ix['星级分']])
        except (TypeError, ValueError):
            continue
        text = str(r[ix['评价详情']] or '').strip()
        if star <= 3.5 and len(text) >= 15:
            g = lambda k: r[ix[k]] if k in ix else ''
            rows.append({'评价ID': g('评价ID'), '平台': g('平台') or '点评', '门店': g('评价门店'), '城市': g('城市'),
                         '星级': star, '口味': g('口味分'), '环境': g('环境分'), '服务': g('服务分'),
                         '评价时间': str(g('评价时间'))[:16], '评价内容': text, '已回复': False})
    random.Random(seed).shuffle(rows)
    return rows[:n]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx')
    ap.add_argument('--date')
    ap.add_argument('--sample', type=int, default=20)
    ap.add_argument('--seed', type=int, default=7)
    ap.add_argument('--star', type=float, help='只取这个星级及以下（如 3.5 = 只看中差评），默认 4.5')
    o = ap.parse_args()
    kb = p1.get_kb()
    if not kb:
        raise SystemExit(f'没有找到知识库：{p1.KB_PATH}（或 .env 里 KB_ENABLED=0）')
    if o.xlsx:
        rows = from_xlsx(o.xlsx, o.sample, o.seed)
    else:
        days, _ = rb.resolve_range(o.date or '')
        rows = []
        for d in days:
            rows += [r for r in (p1.load_day(d.isoformat()) or []) if float(r.get('星级') or 0) <= (o.star or p1.STAR_CHECK)
                     and str(r.get('评价内容') or '').strip()]
        rows = rows[:o.sample]
    p1.log(f'对比 {len(rows)} 条差评，每条调用 AI 两次')
    out = []
    for i, r in enumerate(rows, 1):
        try:
            a, _ = p1.ai_classify(r, use_kb=False)
            b, _ = p1.ai_classify(r, use_kb=True)
        except Exception as e:
            p1.log(f'  ✗ 第 {i} 条失败：{e}')
            continue
        picked, codes, dishes = kb.retrieve(str(r.get('评价内容') or ''))
        out.append((r, a, b, picked, dishes))
        p1.log(f'  {i}/{len(rows)} {r["门店"]} {r["星级"]}星：引用 {len(b["kb_refs"])} 条标准')

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = '对比'
    head = ['序号', '门店', '星级', '评价原文', '问题类型', '不用知识库：整改方法', '用知识库：整改方法', '依据的企业标准',
            '不用知识库：回复话术', '用知识库：回复话术', '用知识库：需回传', '检索到的标准（供参考）',
            '哪个更好（填 A/B/差不多）', '意见']
    ws.append(head)
    for i, w in enumerate([5, 18, 6, 50, 12, 45, 45, 36, 40, 40, 30, 36, 12, 24], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for n, (r, a, b, picked, dishes) in enumerate(out, 1):
        num = lambda acts: '\n'.join(f'{k}. {x}' for k, x in enumerate(acts, 1))
        ws.append([n, r['门店'], r['星级'], r['评价内容'][:400], b['category'], num(a['actions']), num(b['actions']),
                   '\n'.join(f'{k} {kb.label(k)}' for k in b['kb_refs']) or '（无）',
                   a['reply'], f"{b['reply']}\n（{len(b['reply'])}字）" if b['reply'] else '',
                   kb.evidence(b['kb_refs'], b['categories']) or p1.evidence_for(b['categories']),
                   '\n'.join(f"{e['id']} {e['source']}·{e['title']}" for e in picked)
                   + ('\n菜品：' + '、'.join(d['name'] for d in dishes) if dishes else ''), '', ''])
    yf = PatternFill('solid', fgColor='FFF2CC')
    for row in ws.iter_rows():
        for c in row:
            c.font = Font(name='Arial', bold=c.row == 1)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if c.row > 1 and c.column in (13, 14):
                c.fill = yf
    ws.freeze_panes = 'E2'
    ws2 = wb.create_sheet('说明')
    for t in ['A = 不用知识库（原来的做法），B = 用知识库（按大树自己的标准和品牌部要求）。整改方法、回复话术都分 A、B 两列。',
              '请营运或品牌部看“哪个更好”：填 A、B 或 差不多，并在“意见”写原因（比如标准引用错了、太长、店长看不懂）。',
              '“依据的企业标准”是 AI 实际引用的条目；“检索到的标准”是系统找给 AI 的候选条目。',
              '整改方法后面写“（暂无企业标准）”的，说明知识库里还没有这类问题的标准，需要品牌部补充。']:
        ws2.append([t])
    ws2.column_dimensions['A'].width = 100
    path = p1.DATA_DIR / f'知识库对比_{dt.datetime.now(p1.TZ):%m%d_%H%M}.xlsx'
    wb.save(path)
    p1.log(f'✓ 完成：{path}')


if __name__ == '__main__':
    main()
