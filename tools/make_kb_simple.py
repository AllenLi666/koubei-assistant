import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

F = '微软雅黑'
thin = Side(style='thin', color='BFBFBF')
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
HEAD = PatternFill('solid', fgColor='2F7A4D')
EX = PatternFill('solid', fgColor='EDEDED')
IN = PatternFill('solid', fgColor='FFF9DB')


def header(ws, cols, widths):
    for i, (c, w) in enumerate(zip(cols, widths), 1):
        cell = ws.cell(1, i, c)
        cell.font = Font(name=F, bold=True, color='FFFFFF')
        cell.fill = HEAD
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BD
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = 'A2'


def rows(ws, data, start=2, fill=None, italic=False):
    for r, row in enumerate(data, start):
        for c, v in enumerate(row, 1):
            cell = ws.cell(r, c, v)
            cell.font = Font(name=F, size=10, italic=italic, color='808080' if italic else '1D2620')
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            cell.border = BD
            if fill:
                cell.fill = fill


wb = Workbook()

# 1 资料清单
ws = wb.active
ws.title = '1 交资料（各部门）'
header(ws, ['部门', '需要交什么（有就交，没有就跳过）', '格式', '交给谁 / 截止', '已交？'], [12, 52, 22, 18, 10])
rows(ws, [
    ['研发 / 厨务', '菜单；各菜品的出品标准卡、配方卡、制作视频或培训资料', 'Word、PDF、Excel、照片、视频都可以', '', ''],
    ['运营 / 品牌部', '服务流程、卫生检查标准、开闭店检查表、培训手册', '同上', '', ''],
    ['品牌部', '以前处理顾客投诉、差评的记录或总结（如有）', '同上，聊天截图也行', '', ''],
    ['区域经理', '填第 2 页《门店情况》，每店一行', '直接填表', '', ''],
], fill=IN)
dv = DataValidation(type='list', formula1='"是,否,部分"', allow_blank=True)
ws.add_data_validation(dv)
dv.add('E2:E5')
for r in range(2, 6):
    ws.row_dimensions[r].height = 36
note = ws.cell(7, 1, '说明：不用整理、不用改格式，原样发过来即可；拍照的请保证字看得清。资料只在公司内部使用。')
note.font = Font(name=F, size=10, color='5B675F')
ws.merge_cells('A7:E7')

# 2 门店情况
ws = wb.create_sheet('2 门店情况（区域经理）')
cols = ['门店名称\n（与大众点评一致）', '高峰时段', '取号方式', '门店最近的特殊情况\n（装修、缺人、设备坏了等，没有就空着）', '其他想让系统知道的']
header(ws, cols, [28, 18, 14, 38, 30])
rows(ws, [['示例：大树餐厅（××店）', '午 11:30-13:00\n晚 17:30-19:30', '线上线下都有', '东侧区域装修到 12 月底', '座位较挤，6 人桌只有 2 张']], italic=True, fill=EX)
for r in range(3, 63):
    for c in range(1, 6):
        cell = ws.cell(r, c)
        cell.fill = IN
        cell.border = BD
        cell.font = Font(name=F, size=10)
        cell.alignment = Alignment(wrap_text=True, vertical='top')
dv = DataValidation(type='list', formula1='"线下取号,线上取号,线上线下都有,不需排队"', allow_blank=True)
ws.add_data_validation(dv)
dv.add('C3:C62')
ws.row_dimensions[2].height = 36

# 3 审核表（示意）
ws = wb.create_sheet('3 审核（品牌部，之后发）')
header(ws, ['编号', 'AI 整理的内容', '来源', '对吗？', '哪里不对（一句话）'], [10, 56, 22, 10, 30])
rows(ws, [
    ['示例 DC-001', '问题：咖喱面包鸡偏甜偏腻\n常见原因：酱汁配比不对；熬制过久\n整改：厨师长当天午市前按标准卡复核配比并试做一份，拍照回传',
     '出品标准卡第 3 条；近 90 天 18 条差评', '对', ''],
    ['示例 DC-002', '问题：等位时没人告知还要等多久\n整改：前厅主管高峰期专人负责等位区，取号时告知预计时间',
     '等位服务流程；近 90 天 9 条差评', '改', '我们是线上排队，看手机就行，改成检查线上排队页面是否开启'],
], italic=True, fill=EX)
for r in (2, 3):
    ws.row_dimensions[r].height = 64
dv = DataValidation(type='list', formula1='"对,改,删"', allow_blank=True)
ws.add_data_validation(dv)
dv.add('D2:D300')
n = ws.cell(5, 1, '这一页现在不用填。等 AI 根据交来的资料和近 90 天差评整理出条目后，会生成这样一张表发给品牌部：每行只需选“对 / 改 / 删”，选“改”的写一句哪里不对。')
n.font = Font(name=F, size=10, color='5B675F')
ws.merge_cells('A5:E5')
ws.row_dimensions[5].height = 36

wb.save(sys.argv[1])
