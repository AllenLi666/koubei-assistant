#!/usr/bin/env python3
"""从经营宝评价导出表生成《差评问题类型与解决办法》填写表（按平台标签 + 关键词统计频次）。
用法：python3 tools/make_problem_template.py 评价导出.xlsx 输出.xlsx"""
import re
import sys
from collections import Counter, defaultdict

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# 编码、大类、问题类型、对应的点评标签、补充关键词（正则，用于平台没有标签的问题）
TYPES = [
    ('A1', '食品安全', '菜品不干净、有异物（头发、虫等）', ['有异物', '不干净'], r'头发|吃出.{0,4}虫|菜里.{0,6}虫|异物|钢丝|塑料'),
    ('A2', '食品安全', '吃后不适、拉肚子', ['拉肚子', '餐后身体不适'], r'拉肚子|腹泻|肚子疼|吃坏'),
    ('A3', '食品安全', '食材不新鲜、变质、有怪味', ['不新鲜', '刺鼻'], r'变质|馊|发臭|不新鲜'),
    ('B1', '出品-口味', '偏咸', ['太咸'], ''),
    ('B2', '出品-口味', '偏甜', ['太甜'], ''),
    ('B3', '出品-口味', '油腻', ['油腻'], ''),
    ('B4', '出品-口味', '味道淡、平淡', ['平淡'], ''),
    ('B5', '出品-口味', '味道差、不好吃', ['味道差'], ''),
    ('B6', '出品-口味', '不正宗', ['不正宗'], ''),
    ('B7', '出品-口味', '太辣、太酸、太苦、味道单一等', ['太辣', '太酸', '太苦了', '酸味不够', '味道单一', '茶香不足', '稀薄'], ''),
    ('B8', '出品-口感', '肉老、太硬', ['太老了', '太硬了'], ''),
    ('B9', '出品-口感', '口感差（太软、不劲道等）', ['口感差', '太软了', '不劲道'], ''),
    ('B10', '出品-份量', '份量少', ['份量太小'], ''),
    ('B11', '出品-温度', '菜凉了', ['凉了'], ''),
    ('B12', '出品-卖相', '卖相差', ['卖相差'], ''),
    ('B13', '出品-品质', '品质差、用料差', ['品质差', '劣质料'], ''),
    ('C1', '上菜与排队', '出餐慢、等菜久', ['出餐慢'], ''),
    ('C2', '上菜与排队', '上错菜、上菜顺序乱', ['出错餐', '不按顺序出餐'], ''),
    ('C3', '上菜与排队', '售罄未提前告知', ['售罄未告知'], ''),
    ('C4', '上菜与排队', '排队时间长、排队混乱', ['排队时间长', '排队混乱'], ''),
    ('D1', '服务', '态度差、仪态随意', ['态度差', '仪态随意'], ''),
    ('D2', '服务', '响应慢、没人接待、答非所问', ['响应慢', '无人接待', '答非所问', '冷落收尾'], ''),
    ('D3', '服务', '服务粗心（下错单、洒漏、记错桌、流程乱）', ['服务粗心', '下错单', '滴洒漏', '记错桌台', '流程混乱', '预订服务差'], ''),
    ('D4', '服务', '打扰就餐、催促离场', ['干扰顾客就餐', '催促离场'], ''),
    ('D5', '服务', '纠纷处理不当、推诿', ['纠纷处理不当', '推诿责任', '激化矛盾'], ''),
    ('E1', '卫生', '餐具、杯子不干净', [], r'(餐具|杯子|碗|筷子|盘子|勺子).{0,8}(脏|不干净|污渍|口红印|没洗|油腻腻)'),
    ('E2', '卫生', '环境脏乱（桌面、地面、座位）', ['脏乱差', '环境差'], ''),
    ('E3', '卫生', '洗手间问题', [], r'(洗手间|厕所|卫生间).{0,10}(脏|臭|味|没纸|排队|坏)'),
    ('E4', '卫生', '店内有苍蝇、蟑螂、老鼠', [], r'苍蝇|蟑螂|老鼠|飞虫'),
    ('F1', '环境设施', '嘈杂、音乐吵', ['嘈杂', '音乐聒噪'], ''),
    ('F2', '环境设施', '太热、太冷、有异味、油烟、通风差', ['太热', '太冷', '有异味', '油烟味重', '通风差', '空气味道重'], ''),
    ('F3', '环境设施', '座位不舒适、拥挤、区域不合理', ['就座不适', '通道拥挤', '区域划分不合理'], ''),
    ('F4', '环境设施', '装修布局杂乱', ['杂乱突兀'], ''),
    ('G1', '价格与团购', '不实惠、性价比低', ['不实惠'], ''),
    ('G2', '价格与团购', '优惠或团购券不能用', ['优惠不可用'], ''),
    ('G3', '价格与团购', '结账算错、发票问题', ['算错金额', '发票问题'], ''),
]

# 建议操作方法（通用建议，供品牌部参考修改）
SUGGEST = {
    'A1': '店长当场致歉、免单或重做，留存异物照片；厨师长当天排查该菜的洗切和出品流程；出现头发的，当天检查厨房帽子和发网佩戴',
    'A2': '店长当天联系顾客了解症状、表示关心，必要时协助就医；当天封存同批食材并留样，报区域经理和品牌部',
    'A3': '厨师长当天检查该食材的到货日期、储存温度和先进先出；不新鲜的整批停用，向供应商反馈并记录',
    'B1': '厨师长当天按标准配方复核下盐量和酱料用量，午市前试菜；同一道菜一周内再被说咸，报品牌部复核配方',
    'B2': '厨师长当天按标准配方复核糖和酱汁用量，午市前试菜；同一道菜反复被说甜，报品牌部评估是否调整配方',
    'B3': '厨师长当天检查过油、沥油时间和用油量，出品前确认无明显浮油；连续被说油腻的菜报品牌部',
    'B4': '厨师长当天按配方复核调味品用量和腌制时间，午市前试菜确认味道达标',
    'B5': '厨师长当天对点名的菜按标准卡试菜，找出偏差（配方、火候、食材）；同一道菜一周内被说 3 次以上，报品牌部',
    'B6': '厨师长对照出品标准卡复核做法和关键调料；前厅介绍菜品时说明是融合做法，避免顾客预期不符',
    'B7': '厨师长当天按配方复核辣度、酸度等调料用量并试菜；点餐时服务员提醒口味特点，可按顾客要求调整',
    'B8': '厨师长当天检查肉类的腌制、火候和出品时间，按标准卡试做；不合格的立即调整操作',
    'B9': '厨师长当天检查烹饪时间和食材状态，按标准卡试做，确认口感达标',
    'B10': '厨师长当天按标准卡称重复核该菜份量，每个班次抽查 3 份装盘；份量标准有争议的报品牌部',
    'B11': '传菜员出菜前确认温度，热菜在出菜口停留不超过 2 分钟；需保温的菜检查餐具预热',
    'B12': '厨师长当天对照标准卡图片检查装盘，出菜口由专人把关卖相，不合格不出',
    'B13': '厨师长当天检查该菜的食材规格和来源，与标准不符的报采购和品牌部',
    'C1': '店长当天查看出餐时间记录，找出慢的环节（备料、炉灶、传菜）；高峰前备好半成品，超时的菜主动告知顾客',
    'C2': '前厅主管当天检查下单和传菜核对流程，上菜时报菜名并与点菜单核对；上错的立即更换并致歉',
    'C3': '每个班次开餐前由厨房告知前厅当日估清菜品，服务员点餐时主动说明',
    'C4': '店长检查排队叫号流程，高峰时安排专人管理等位，告知预计等候时间，提供茶水或小食',
    'D1': '店长当天找当事员工了解情况并面谈，班前会通报案例；同一员工再次被投诉，报区域经理',
    'D2': '前厅主管当天检查区域分工，确保每个区域有人看台；顾客招手 1 分钟内响应，班前会强调',
    'D3': '前厅主管当天检查点单复述、上菜核对流程；当事员工当天复训并记录',
    'D4': '店长当天在班前会明确：不催促顾客、不在顾客用餐中频繁打扰，撤盘前先询问',
    'D5': '店长当天联系顾客重新沟通并致歉，必要时补偿；复盘处理过程，问题报区域经理',
    'E1': '店长当天抽查 20 套餐具，检查洗碗机温度和洗消流程；不合格的全部重洗，记录检查结果',
    'E2': '前厅主管当天检查翻台清洁标准，桌面、座椅、地面每次翻台清洁到位，班中每小时巡查',
    'E3': '店长当天检查洗手间清洁记录，安排每小时巡查，补齐纸巾和洗手液',
    'E4': '店长当天检查门窗、灭蝇灯和杀虫记录，联系除虫公司上门处理并留存记录',
    'F1': '店长检查背景音乐音量，高峰时调低；大桌包间安排在不影响其他顾客的区域',
    'F2': '店长当天检查空调温度设置（建议 24–26°C）和排风设备，有异味的找出来源处理',
    'F3': '店长检查座位布局，通道保持畅通；有不舒适的座椅及时报修或更换',
    'F4': '店长拍照记录现场情况，报品牌部评估是否需要调整',
    'G1': '店长当天回复顾客说明菜品用料和份量；连续被说不值的菜，报品牌部评估定价或套餐组合',
    'G2': '店长当天核实团购券或优惠规则是否在店内正确执行，培训收银员；规则说明不清的报品牌部',
    'G3': '收银员结账时与顾客核对账单明细；算错的当场更正并致歉，发票问题当天处理完毕',
}


def main(src, out):
    d = pd.read_excel(src)
    total = len(d)
    d['tags'] = (d['菜品标签'].fillna('') + ',' + d['服务标签'].fillna('') + ',' + d['环境标签'].fillna('')).str.split(',')
    d['text'] = d['评价详情'].fillna('').astype(str)
    cnt, cnt_low, stores, ex = Counter(), Counter(), defaultdict(set), defaultdict(list)
    for code, _, _, tags, kw in TYPES:
        tset, rx = set(tags), re.compile(kw) if kw else None
        hit = d['tags'].apply(lambda t: bool(tset & set(t)))
        if rx is not None:
            hit = hit | d['text'].str.contains(rx)
        h = d[hit]
        cnt[code] = len(h)
        cnt_low[code] = int((h['星级分'] <= 3.5).sum())
        stores[code] = set(h['评价门店'])
        for t in h[h['星级分'] <= 3.5].sort_values('评价时间', ascending=False)['text']:
            t = re.sub(r'\s+', ' ', t)
            if 25 <= len(t) <= 120 and len(ex[code]) < 2:
                ex[code].append(t)
    order = sorted(TYPES, key=lambda x: -cnt[x[0]])
    plats = '、'.join(d['平台'].dropna().unique())
    t0, t1 = str(d['评价时间'].min())[:10], str(d['评价时间'].max())[:10]

    F = 'Arial'
    thin = Side(style='thin', color='D0D0D0')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    hfill = PatternFill('solid', fgColor='2F5D50')
    fill_in = PatternFill('solid', fgColor='FFF2CC')
    wb = Workbook()

    # 填写说明
    ws = wb.active
    ws.title = '填写说明'
    lines = [
        ('差评问题类型与解决办法（品牌部填写）', True),
        (f'数据：{t0} 至 {t1}，{plats}评价共 {total} 条，{d["评价门店"].nunique()} 家门店。', False),
        ('怎么填：在“问题类型”表里，每个问题类型只填黄色的 4 列；按出现次数从高到低排好了，建议从上往下填。', False),
        ('建议操作方法（绿色列）是通用建议，可直接采用、修改后填进黄色列，或写你们自己的做法。', False),
        ('操作方法：门店发现这类差评后当天要做什么，写清楚谁做、查什么或改什么，不写“加强管理”这类空话。', False),
        ('负责岗位：可下拉选择，也可以直接输入。需回传证据：店长做完要拍什么照片或提供什么记录。', False),
        ('回复顾客参考：给店长回复顾客用的参考话术，一两句即可。', False),
        ('统计口径：出现次数 = 带有对应点评问题标签、或评价原文含相关关键词的评价条数（全部星级），同一条评价可算入多个问题。', False),
        ('这是暂行统计，AI 逐条分类完成后会更新次数，品牌部填写的内容保留不变。', False),
        ('', False),
        ('填写示例（以“偏咸”为例）：', True),
    ]
    for t, b in lines:
        ws.append([t])
        ws.cell(ws.max_row, 1).font = Font(name=F, bold=b, size=14 if ws.max_row == 1 else 11)
    ex_head = ['问题类型', '操作方法', '负责岗位', '需回传证据', '回复顾客参考']
    ex_row = ['偏咸', '厨师长当天复核该菜的调味配方和下盐量，午市前试菜一次；三天内同一道菜再被说咸，报品牌部',
              '厨师长', '试菜照片 + 配方复核记录', '感谢您的反馈，这道菜的咸度我们已当天复核调整，欢迎再来品尝。']
    ws.append(ex_head)
    ws.append(ex_row)
    for r in (ws.max_row - 1, ws.max_row):
        for c in ws[r]:
            c.font = Font(name=F, bold=(r == ws.max_row - 1), color='808080' if r == ws.max_row else '000000')
            c.alignment = Alignment(wrap_text=True, vertical='top')
            c.border = bd
    ws.column_dimensions['A'].width = 16
    for col, w in zip('BCDE', (48, 12, 24, 40)):
        ws.column_dimensions[col].width = w

    # 问题类型
    ws = wb.create_sheet('问题类型')
    head = ['排名', '编码', '大类', '问题类型', '出现次数', '其中 3.5 星及以下', '占全部评价', '涉及门店数',
            '典型差评（原文）', '建议操作方法（供参考，可直接采用或修改）', '操作方法（请填写）', '负责岗位（请填写）', '需回传证据（请填写）', '回复顾客参考（请填写）']
    ws.append(head)
    widths = [6, 7, 12, 30, 10, 12, 10, 10, 60, 48, 45, 14, 24, 36]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(name=F, bold=True, color='FFFFFF')
        c.fill = hfill
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        c.border = bd
    ws.row_dimensions[1].height = 32
    for k, (code, big, name, tags, kw) in enumerate(order, 1):
        r = k + 1
        ws.append([k, code, big, name, cnt[code], cnt_low[code], f'=E{r}/{total}', len(stores[code]),
                   '\n'.join(f'{i}. {t}' for i, t in enumerate(ex[code], 1)), SUGGEST[code], '', '', '', ''])
        ws.cell(r, 7).number_format = '0.0%'
        src_note = ('点评标签：' + '、'.join(tags) if tags else '') + (('；' if tags else '') + '原文关键词' if kw else '')
        ws.cell(r, 4).comment = Comment('统计来源 — ' + src_note, '统计')
        for c in ws[r]:
            c.font = Font(name=F)
            c.alignment = Alignment(wrap_text=True, vertical='top')
            c.border = bd
        ws.cell(r, 10).fill = PatternFill('solid', fgColor='E8F1EC')
        for col in range(11, 15):
            ws.cell(r, col).fill = fill_in
    last = len(order) + 1
    dv = DataValidation(type='list', formula1='"店长,厨师长,前厅主管,服务员,品牌部,采购,区域经理"',
                        allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv)
    dv.add(f'L2:L{last}')
    ws.freeze_panes = 'E2'
    ws.auto_filter.ref = f'A1:N{last}'
    ws.append([])
    ws.append([f'合计评价条数：{total}；一条评价可能同时有多个问题，所以出现次数相加会大于条数。鼠标停在“问题类型”单元格上可看统计来源。'])
    ws.cell(ws.max_row, 1).font = Font(name=F, italic=True, color='666666')

    # 大类汇总
    ws2 = wb.create_sheet('大类汇总')
    ws2.append(['大类', '各问题出现次数合计', '其中 3.5 星及以下'])
    bigs = list(dict.fromkeys(t[1].split('-')[0] for t in order))
    for i, b in enumerate(bigs, 2):
        ws2.append([b, f'=SUMIF(问题类型!$C$2:$C${last},"{b}*",问题类型!$E$2:$E${last})',
                    f'=SUMIF(问题类型!$C$2:$C${last},"{b}*",问题类型!$F$2:$F${last})'])
    for c in ws2[1]:
        c.font = Font(name=F, bold=True, color='FFFFFF')
        c.fill = hfill
    for row in ws2.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name=F)
    for col, w in zip('ABC', (14, 20, 18)):
        ws2.column_dimensions[col].width = w
    wb.active = 1
    wb.save(out)
    print('\n'.join(f'{cnt[c]:>6} {cnt_low[c]:>5}  {big} / {n}' for c, big, n, _, _ in order))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
