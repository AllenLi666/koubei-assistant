from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

F = '微软雅黑'
thin = Side(style='thin', color='BFBFBF')
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
H_REQ = PatternFill('solid', fgColor='2F7A4D')
H_OPT = PatternFill('solid', fgColor='6B9E7E')
H_SYS = PatternFill('solid', fgColor='9AA3A0')
DESC = PatternFill('solid', fgColor='F2F4F1')
EX = PatternFill('solid', fgColor='EDEDED')
IN = PatternFill('solid', fgColor='FFF9DB')
SYS = PatternFill('solid', fgColor='E6E8E7')
N_ROWS = 200

OPTIONS = {
    '问题类型': ['食品安全', '疑似恶意或违规', '卫生与环境', '出品', '服务', '情绪发泄或无具体内容', '价格与团购', '设施', '上菜与排队'],
    '严重程度': ['高', '中', '低'],
    '岗位': ['店长', '副店长', '厨师长', '厨师', '前厅主管', '服务员', '收银', '保洁', '区域经理', '品牌部'],
    '状态': ['草稿', '待审核', '已生效', '停用'],
    '出品检查项': ['原料与配比', '份量', '温度', '口味', '制作工艺', '出餐时限', '摆盘与器皿', '食品安全', '储存与保质'],
    '服务场景': ['等位取号', '迎宾带位', '点餐', '上菜', '巡台加水', '结账', '投诉处理', '餐具清洗消毒', '桌面与地面清洁',
             '洗手间', '后厨卫生', '团购核销', '外卖打包'],
    '是否': ['是', '否'],
    '取号方式': ['线下取号', '线上取号', '线上线下都有', '不需排队'],
    '门店类型': ['商场店', '街边店', '交通枢纽店', '其他'],
    '凭证类型': ['照片', '书面说明', '照片+说明', '截图', '记录表', '视频'],
}

# (列名, 宽度, 类型: req/opt/sys, 字段说明, 示例, 下拉选项)
SHEETS = [
 ('菜品清单', '研发 / 品牌部', '让 AI 认出差评说的是哪道菜，并知道这道菜本来该是什么样', [
  ('菜品编号', 12, 'req', '唯一编号，其他表引用它', 'CP-001', None),
  ('标准菜名', 18, 'req', '菜单上的正式名称', '咖喱面包鸡（示例）', None),
  ('顾客常用叫法', 26, 'req', '顾客在评价里可能写的名字，多个用“、”隔开；越全越好', '面包鸡、咖喱鸡、咖喱面包', None),
  ('菜品分类', 12, 'opt', '如招牌菜、小吃、主食、甜品、饮品', '招牌菜', None),
  ('是否招牌', 10, 'opt', '招牌菜的问题优先级更高', '是', '是否'),
  ('主要原料', 22, 'opt', '主要食材', '鸡腿肉、面包、咖喱酱', None),
  ('设计口味与特点', 30, 'req', '这道菜“本来就该”是什么样。AI 用它区分“缺陷”和“个人口味”，例如设计就是偏甜', '日式咖喱，口味偏甜不辣；面包上桌时外脆，蘸汁食用', None),
  ('常见合理差评', 26, 'opt', '属于口味偏好、不需要整改的说法', '“不够辣”（设计不辣）', None),
  ('适用门店', 14, 'req', '“全部”，或列出门店名', '全部', None),
  ('是否在售', 10, 'req', '停售的菜不会被匹配', '是', '是否'),
  ('维护人', 10, 'req', '', '研发-张三', None),
  ('更新日期', 12, 'req', '格式 2026-11-16', '2026-11-16', None),
  ('状态', 10, 'req', '只有“已生效”会被 AI 使用', '已生效', '状态'),
 ]),
 ('出品标准', '研发 / 厨务', '让 AI 在出品类差评里引用具体条款，说清楚查什么、标准是多少', [
  ('标准编号', 12, 'req', '唯一编号；一个检查点一行', 'CB-001', None),
  ('菜品编号', 12, 'req', '对应《菜品清单》', 'CP-001', None),
  ('标准菜名', 16, 'req', '与《菜品清单》一致', '咖喱面包鸡（示例）', None),
  ('标准文件名称', 22, 'req', '企业现有文件名，AI 会原样引用', '咖喱面包鸡出品标准卡 v2', None),
  ('条款号', 8, 'opt', '文件里的第几条', '第3条', None),
  ('检查项', 12, 'req', '这一条管的是哪方面', '原料与配比', '出品检查项'),
  ('标准要求', 30, 'req', '具体、可检查的要求，有数值写数值。AI 只能使用这里写的数字', '咖喱酱与高汤按 1:1 调配，每份酱汁 ××g', None),
  ('允许偏差', 12, 'opt', '', '±10g', None),
  ('检查方法', 24, 'req', '怎么验证做到了', '电子秤称量一份，与标准对照', None),
  ('负责岗位', 10, 'req', '', '厨师长', '岗位'),
  ('顾客常见说法', 26, 'req', '违反这一条时，顾客会怎么写；多个用“、”隔开', '太甜、太腻、咖喱太少', None),
  ('常见原因', 26, 'req', '多个用“；”隔开', '未按比例调配；酱汁熬制过久', None),
  ('纠正动作', 30, 'req', '发现问题后具体怎么做', '厨师长复核配比并试做一份，不合格的批次停用', None),
  ('凭证要求', 12, 'req', '店长需回传什么', '照片+说明', '凭证类型'),
  ('适用门店', 12, 'req', '“全部”或门店名', '全部', None),
  ('生效日期', 12, 'req', '', '2026-11-16', None),
  ('版本', 8, 'req', '', 'v2', None),
  ('维护人', 10, 'req', '', '厨务-李四', None),
  ('状态', 10, 'req', '只有“已生效”会被 AI 使用', '已生效', '状态'),
 ]),
 ('服务与卫生SOP', '运营 / 品牌部', '让 AI 在服务、卫生、排队类差评里引用具体流程步骤', [
  ('SOP编号', 12, 'req', '唯一编号；一个步骤一行', 'SOP-QH-01', None),
  ('SOP名称', 18, 'req', '企业现有文件名，AI 会原样引用', '等位取号服务流程 v1', None),
  ('业务场景', 14, 'req', '', '等位取号', '服务场景'),
  ('对应问题类型', 14, 'req', '', '上菜与排队', '问题类型'),
  ('步骤序号', 8, 'opt', '', '3', None),
  ('步骤内容', 30, 'req', '这一步做什么', '顾客取号后告知预计等位时间', None),
  ('标准要求', 26, 'req', '具体要求，有时限写时限。AI 只能使用这里写的数字', '取号后立即告知；每 ×× 分钟主动更新一次', None),
  ('负责岗位', 10, 'req', '', '前厅主管', '岗位'),
  ('检查方法', 22, 'req', '怎么验证做到了', '高峰时段抽查 3 桌等位顾客', None),
  ('检查频次', 12, 'opt', '', '每天午晚市高峰', None),
  ('顾客常见说法', 26, 'req', '违反这一步时，顾客会怎么写', '等了很久没人管、不知道还要等多久', None),
  ('纠正动作', 30, 'req', '', '班前会重申流程；前厅主管高峰期专人负责等位区', None),
  ('凭证要求', 12, 'req', '', '书面说明', '凭证类型'),
  ('适用门店', 12, 'req', '“全部”或门店名', '全部', None),
  ('生效日期', 12, 'req', '', '2026-11-16', None),
  ('版本', 8, 'req', '', 'v1', None),
  ('维护人', 10, 'req', '', '运营-王五', None),
  ('状态', 10, 'req', '只有“已生效”会被 AI 使用', '已生效', '状态'),
 ]),
 ('问题对策库', '品牌部', 'AI 生成整改方法的主要依据：一个常见问题一行，写清原因、判断方法和标准动作', [
  ('对策编号', 12, 'req', '唯一编号，AI 引用它', 'DC-001', None),
  ('问题类型', 14, 'req', '', '出品', '问题类型'),
  ('问题名称', 20, 'req', '一句话概括', '招牌菜口味偏甜偏腻', None),
  ('适用菜品编号', 12, 'opt', '通用问题留空', 'CP-001', None),
  ('顾客常见说法', 28, 'req', '用来和差评原文匹配；多个用“、”隔开，越全越好', '太甜、齁、腻、吃两口就腻', None),
  ('建议严重程度', 10, 'req', '', '中', '严重程度'),
  ('常见原因', 28, 'req', '多个用“；”隔开', '配比不对；酱汁熬制过久；个人口味偏好', None),
  ('如何判断原因', 28, 'opt', '店长怎么确认是哪个原因', '先按标准卡称量一份；若符合标准，按口味偏好处理并做好解释', None),
  ('整改动作', 34, 'req', '每行一条，格式“岗位：动作（时限）”，最多 3 条', '厨师长：午市前按标准卡复核配比并试做一份（当天）\n店长：班前会通报该差评（当天）', None),
  ('完成时限', 10, 'req', '如 4小时、当天、24小时、48小时', '24小时', None),
  ('凭证要求', 12, 'req', '', '照片+说明', '凭证类型'),
  ('引用标准编号', 16, 'opt', '对应《出品标准》或《服务与卫生SOP》的编号，多个用“、”隔开', 'CB-001', None),
  ('复发时的升级动作', 28, 'opt', '30 天内同类问题再次出现时怎么查根因', '区域经理到店检查出品流程，抽查 3 份', None),
  ('回复顾客要点', 28, 'opt', '回复话术要包含的点；不写赠送、折扣、补偿', '感谢反馈；说明已复核配比；欢迎再来', None),
  ('是否可能需要申诉', 10, 'opt', '', '否', '是否'),
  ('适用门店', 12, 'req', '“全部”或门店名', '全部', None),
  ('来源', 12, 'opt', '品牌部 / 系统建议 / 案例提炼', '品牌部', None),
  ('版本', 8, 'req', '', 'v1', None),
  ('维护人', 10, 'req', '', '品牌部-赵六', None),
  ('更新日期', 12, 'req', '', '2026-11-16', None),
  ('状态', 10, 'req', '只有“已生效”会被 AI 使用', '已生效', '状态'),
  ('使用次数', 10, 'sys', '系统自动统计，不用填', '', None),
  ('验收通过率', 10, 'sys', '系统自动统计，不用填', '', None),
  ('30天复发率', 10, 'sys', '系统自动统计，不用填', '', None),
 ]),
 ('门店档案', '区域经理', '让 AI 的整改动作贴合这家店的实际情况，比如只能线下取号，就不让店长查线上取号', [
  ('门店名称', 24, 'req', '必须与经营宝、大众点评上的名称完全一致', '大树餐厅（示例门店）', None),
  ('城市', 8, 'req', '', '南京', None),
  ('区域', 8, 'req', '', '华东', None),
  ('门店类型', 10, 'req', '', '商场店', '门店类型'),
  ('开业日期', 12, 'opt', '新店的问题处理方式不同', '2026-09-01', None),
  ('营业时间', 14, 'req', '', '10:00-22:00', None),
  ('午市高峰', 12, 'req', '', '11:30-13:00', None),
  ('晚市高峰', 12, 'req', '', '17:30-19:30', None),
  ('取号方式', 12, 'req', '', '线上线下都有', '取号方式'),
  ('是否接受预订', 10, 'opt', '', '否', '是否'),
  ('座位数', 8, 'req', '', '120', None),
  ('桌型配置', 22, 'req', '各桌型数量', '2人桌10、4人桌15、6人桌4', None),
  ('是否有包间', 10, 'opt', '', '否', '是否'),
  ('厨房与出品特点', 24, 'opt', '如明档、厨房面积小、中央厨房配送', '中央厨房配送酱料', None),
  ('前厅人员配置', 18, 'opt', '高峰期在岗人数', '高峰服务员 6 人', None),
  ('门店缺售或特供菜品', 22, 'opt', '与菜单不同的地方', '无', None),
  ('当前特殊情况', 24, 'opt', '装修、缺人、设备维修、新店磨合等', '部分区域装修中', None),
  ('特殊情况截止日期', 12, 'opt', '到期后 AI 不再考虑', '2026-12-31', None),
  ('近期已知问题', 24, 'opt', '区域经理已经知道、正在处理的问题', '空调制冷不足，已报修', None),
  ('维护人', 10, 'req', '', '区域经理-孙七', None),
  ('更新日期', 12, 'req', '', '2026-11-16', None),
 ]),
 ('历史案例', '系统自动生成，品牌部确认', '系统从“验收通过且 30 天未复发”的整改中自动生成，品牌部每周确认后入库。本表只用于了解字段，不需要填写', [
  ('案例编号', 12, 'sys', '系统生成', 'AL-001', None),
  ('来源差评编号', 12, 'sys', '对应执行台账编号', '#128', None),
  ('门店名称', 22, 'sys', '', '大树餐厅（示例门店）', None),
  ('菜品编号', 10, 'sys', '', 'CP-001', None),
  ('问题类型', 12, 'sys', '', '出品', None),
  ('差评摘要', 26, 'sys', '', '咖喱面包鸡太甜、面包泡软', None),
  ('确认的根因', 26, 'sys', '店长回传说明中提取', '新员工未按比例调配', None),
  ('实际整改动作', 30, 'sys', '', '厨师长重新培训并复核，连续 3 天抽查', None),
  ('凭证', 12, 'sys', '照片或说明的存档位置', '台账附件', None),
  ('验收结果', 10, 'sys', '', '通过', None),
  ('30天内是否复发', 10, 'sys', '', '否', None),
  ('引用的对策编号', 12, 'sys', '', 'DC-001', None),
  ('品牌部是否确认入库', 12, 'req', '品牌部每周确认，选“是”后 AI 才会引用', '是', '是否'),
  ('确认人', 10, 'req', '', '品牌部-赵六', None),
 ]),
]


def build(path):
    wb = Workbook()
    guide = wb.active
    guide.title = '填写说明'

    # 选项表
    opt = wb.create_sheet('选项')
    refs = {}
    for c, (k, vals) in enumerate(OPTIONS.items(), 1):
        col = get_column_letter(c)
        h = opt.cell(1, c, k)
        h.font = Font(name=F, bold=True, color='FFFFFF')
        h.fill = H_REQ
        for r, v in enumerate(vals, 2):
            opt.cell(r, c, v).font = Font(name=F)
        opt.column_dimensions[col].width = 16
        refs[k] = f"选项!${col}$2:${col}${len(vals) + 1}"

    for name, dept, purpose, cols in SHEETS:
        ws = wb.create_sheet(name, index=len(wb.sheetnames) - 1)
        for i, (cn, w, kind, note, ex, dv_key) in enumerate(cols, 1):
            col = get_column_letter(i)
            ws.column_dimensions[col].width = w
            h = ws.cell(1, i, ('* ' if kind == 'req' else '') + cn)
            h.font = Font(name=F, bold=True, color='FFFFFF', size=10)
            h.fill = {'req': H_REQ, 'opt': H_OPT, 'sys': H_SYS}[kind]
            h.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            h.border = BD
            d = ws.cell(2, i, note)
            d.font = Font(name=F, size=9, color='5B675F')
            d.fill = DESC
            d.alignment = Alignment(wrap_text=True, vertical='top')
            d.border = BD
            e = ws.cell(3, i, ('示例：' + ex) if i == 1 and ex else ex)
            e.font = Font(name=F, size=9, italic=True, color='808080')
            e.fill = EX
            e.alignment = Alignment(wrap_text=True, vertical='top')
            e.border = BD
            for r in range(4, 4 + N_ROWS):
                c = ws.cell(r, i)
                c.fill = SYS if kind == 'sys' else IN
                c.border = BD
                c.font = Font(name=F, size=10)
                c.alignment = Alignment(wrap_text=True, vertical='top')
                if cn in ('菜品编号', '适用菜品编号') or '日期' in cn:
                    c.number_format = '@'
            if dv_key:
                dv = DataValidation(type='list', formula1=refs[dv_key], allow_blank=True)
                ws.add_data_validation(dv)
                dv.add(f'{col}4:{col}{3 + N_ROWS}')
        ws.row_dimensions[1].height = 30
        ws.row_dimensions[2].height = 54
        ws.row_dimensions[3].height = 46
        ws.freeze_panes = 'C4' if name not in ('门店档案',) else 'B4'
        ws.sheet_properties.tabColor = '2F7A4D' if name != '历史案例' else '9AA3A0'

    # 填写说明
    guide.column_dimensions['A'].width = 18
    guide.column_dimensions['B'].width = 22
    guide.column_dimensions['C'].width = 70
    row = 1

    def line(a, b='', c='', bold=False, size=10, color='1D2620', fill=None):
        nonlocal row
        for j, v in enumerate((a, b, c), 1):
            cell = guide.cell(row, j, v)
            cell.font = Font(name=F, bold=bold, size=size, color=color)
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if fill:
                cell.fill = fill
                cell.border = BD
        if a and not b and not c and not fill:
            guide.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
            guide.row_dimensions[row].height = max(18, 16 * (1 + len(str(a)) // 60))
        elif c and len(str(c)) > 70:
            guide.row_dimensions[row].height = 16 * (1 + len(str(c)) // 70)
        row += 1

    line('大树口碑助手 · 企业知识库收集模板', bold=True, size=14, color='2F7A4D')
    line('用途：各部门按本模板整理现有资料，系统每天读取“已生效”的条目，AI 生成差评整改方法时只能引用这里的内容，并注明编号。')
    line('')
    line('表', '谁来填', '用来做什么', bold=True, fill=PatternFill('solid', fgColor='E6F1E9'))
    for name, dept, purpose, _ in SHEETS:
        line(name, dept, purpose, fill=PatternFill('solid', fgColor='FFFFFF'))
    line('选项', '不用填', '各表下拉选项的来源，请勿修改', fill=PatternFill('solid', fgColor='FFFFFF'))
    line('')
    line('怎么填', bold=True, color='2F7A4D')
    for t in [
        '1. 表头深绿色、带 * 的是必填；浅绿色是选填；灰色是系统自动生成，不用填。',
        '2. 第 2 行是字段说明，第 3 行是灰色示例，从第 4 行（浅黄色）开始填，示例行保留不要删。',
        '3. 一个检查点、一个步骤、一个问题各占一行，不要把多条写进一个格子，AI 才能准确引用。',
        '4. 需要具体数字的（配比、份量、时限），写企业的真实标准。AI 只会使用这里写出的数字，不会自己编。',
        '5. “顾客常见说法”尽量多写，用顾客的口语，比如“齁”“腻”“等半天没人理”，这是系统把差评和知识对上的关键。',
        '6. 编号一旦用了就不要改；内容更新时改“版本”和“更新日期”，旧内容不用时把“状态”改成“停用”。',
        '7. 只有“状态 = 已生效”的条目会被 AI 使用；草稿、待审核的不会。',
        '8. 菜名要和《菜品清单》一致，门店名要和经营宝一致，否则对不上。',
        '9. 示例里的菜品、数字都是格式示例，不是公司实际标准。',
    ]:
        line(t)
    line('')
    line('AI 怎么用这些字段', bold=True, color='2F7A4D')
    for a, b in [
        ('识别', '用《菜品清单》的“顾客常用叫法”认出差评说的是哪道菜，用“设计口味与特点”判断是缺陷还是口味偏好'),
        ('检索', '按 菜品 + 问题类型 + “顾客常见说法” 找出相关的出品标准、SOP、对策、门店档案和已确认的案例'),
        ('生成', '整改动作只能来自“标准要求 / 纠正动作 / 整改动作”，负责岗位、凭证、时限照表填写，并注明引用编号'),
        ('结合门店', '参考门店档案调整动作，例如只能线下取号、正在装修的门店'),
        ('找不到依据', '标注“待补充标准”，每周一汇总给品牌部补充'),
        ('越用越准', '系统自动统计每条对策的使用次数、验收通过率、30 天复发率，效果好的优先使用'),
    ]:
        line(a, '', b)
    line('')
    line('整理顺序建议', bold=True, color='2F7A4D')
    for t in ['① 菜品清单（先建，其他表都引用它）', '② 门店档案（区域经理，可与①同时）',
              '③ 出品标准、服务与卫生SOP（把现有文件拆成一行一个检查点）',
              '④ 问题对策库（先写高频问题前 20 个，等系统出《高频问题分析报告》后补充）']:
        line(t)
    line('')
    line('资料涉及员工信息和企业内部标准，只在内部流转，不要发到外部群。', color='B8432C')

    wb.move_sheet('选项', offset=len(wb.sheetnames))
    wb.save(path)


if __name__ == '__main__':
    import sys
    build(sys.argv[1])
