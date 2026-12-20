import datetime as dt
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

out = sys.argv[1]
wb = Workbook()

HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(bold=True, color="FFFFFF")
thin = Side(style="thin", color="D0D7DE")
BORDER = Border(top=thin, bottom=thin, left=thin, right=thin)
D = lambda s: dt.date.fromisoformat(s)
T = lambda s: dt.time.fromisoformat(s) if s else None


def sheet(ws, headers, widths, rows, date_cols=(), time_cols=()):
    ws.append(headers)
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
        cell = ws.cell(row=1, column=c)
        cell.fill, cell.font, cell.border = HEAD_FILL, HEAD_FONT, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2, max_row=max(ws.max_row, 200)):
        for cell in row:
            h = headers[cell.column - 1]
            if h in date_cols:
                cell.number_format = "yyyy-mm-dd"
            elif h in time_cols:
                cell.number_format = "hh:mm"
            if cell.row <= ws.max_row:
                cell.border = BORDER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"
    ws.row_dimensions[1].height = 22


def dropdown(ws, headers, col_name, options, last=500):
    col = get_column_letter(headers.index(col_name) + 1)
    dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{last}")


# ---------- 使用说明 ----------
ws = wb.active
ws.title = "使用说明"
ws.column_dimensions["A"].width = 110
lines = [
    ("旅行计划（数据源）", True),
    ("这份表格是旅行看板和提醒脚本共用的数据。改完保存，看板点“重新读取”即可刷新；提醒脚本每 10 分钟自动读一次。", False),
    ("", False),
    ("各工作表", True),
    ("行程：每次旅行一行。行程ID 是其它表关联用的，时区填 IANA 名称，例如 Asia/Tokyo、Asia/Shanghai、Europe/Paris。", False),
    ("日程：景点、餐饮、住宿、活动等。日期/时间按当地时间填。纬度经度可留空（看板地图上就不显示该点，提醒脚本会改用地址查路线）。", False),
    ("交通：航班、高铁、地铁、打车等。出发时间是你要上车/登机的时间，提醒脚本会按“出发地”算你该几点出门。跨时区的航班在“出发时区”填出发地时区（如 Asia/Shanghai），留空则用行程时区；到达时间按到达地当地时间填。", False),
    ("提醒参数（SerpApi Key、交通方式、提前多久提醒、早报时间）在同一文件夹的 配置.xlsx 里。", False),
    ("", False),
    ("小技巧", True),
    ("• 不知道经纬度？在 Google 地图上右键地点，第一行就是“纬度, 经度”，复制后分别填入两列。", False),
    ("• 状态列填“取消”的行不会显示，也不会提醒。", False),
    ("• 提前到达(分钟)：例如航班填 120，表示要比出发时间早 2 小时到机场；留空则用提醒设置里的默认值。", False),
    ("• 也可以直接在 Claude 项目里说“帮我规划 X 月去 X 地 X 天”，由 Claude 填好这份表。", False),
]
for i, (t, bold) in enumerate(lines, 1):
    c = ws.cell(row=i, column=1, value=t)
    c.font = Font(bold=bold, size=14 if i == 1 else 11)
    c.alignment = Alignment(wrap_text=True, vertical="top")

# ---------- 行程 ----------
trip_h = ["行程ID", "名称", "目的地", "开始日期", "结束日期", "时区", "人数", "预算", "货币", "备注"]
ws = wb.create_sheet("行程")
sheet(ws, trip_h, [10, 22, 16, 13, 13, 16, 8, 10, 8, 40],
      [["T001", "布达佩斯 3 日游", "匈牙利 布达佩斯", D("2027-05-11"), D("2027-05-13"), "Europe/Budapest", None, None, "EUR", "后续行程待补充"]],
      date_cols={"开始日期", "结束日期"})

# ---------- 日程 ----------
it_h = ["ID", "行程ID", "日期", "开始时间", "结束时间", "类型", "名称", "地址", "纬度", "经度",
        "预订号", "费用", "货币", "状态", "提前到达(分钟)", "备注"]
types = ["景点", "餐饮", "住宿", "活动", "购物", "其它"]
I = []
def it(i, d, s, e, ty, name, addr, lat, lng, ref="", cost=None, cur="EUR", st="计划", early=None, note=""):
    I.append([i, "T001", D(d), T(s), T(e), ty, name, addr, lat, lng, ref, cost, cur, st, early, note])

it("A01", "2027-05-11", "20:30", "", "住宿", "W Budapest 入住", "Andrássy út 25, 1061 Budapest", 47.5025, 19.0598, cur="EUR", note="住 2 晚；落地后入住")
it("A02", "2027-05-13", "12:00", "", "住宿", "W Budapest 退房", "Andrássy út 25, 1061 Budapest", 47.5025, 19.0598, cur="EUR", note="退房时间待确认")
ws = wb.create_sheet("日程")
sheet(ws, it_h, [7, 8, 12, 10, 10, 8, 28, 30, 10, 11, 12, 9, 7, 8, 14, 24], I,
      date_cols={"日期"}, time_cols={"开始时间", "结束时间"})
dropdown(ws, it_h, "类型", types)
dropdown(ws, it_h, "状态", ["计划", "已预订", "已完成", "取消"])

# ---------- 交通 ----------
tr_h = ["ID", "行程ID", "日期", "出发时间", "到达时间", "方式", "班次号", "出发地", "出发纬度", "出发经度",
        "到达地", "到达纬度", "到达经度", "预订号", "费用", "货币", "状态", "提前到达(分钟)", "备注", "出发时区"]
modes = ["航班", "高铁", "火车", "地铁", "公交", "打车", "步行", "自驾", "轮渡", "其它"]
R = []
def tr(i, d, s, e, m, no, fr, flat, flng, to, tlat, tlng, ref="", cost=None, cur="JPY", st="计划", early=None, note="", tz=""):
    R.append([i, "T001", D(d), T(s), T(e), m, no, fr, flat, flng, to, tlat, tlng, ref, cost, cur, st, early, note, tz])

tr("B01", "2027-05-11", "17:00", "19:00", "航班", "KL1369", "阿姆斯特丹史基浦机场 AMS", 52.3105, 4.7683, "布达佩斯机场 BUD T2", 47.4333, 19.2617, cost=173, cur="EUR", early=120, note="KLM 航班，HOP 执飞，Embraer 190；Light 经济舱 12000 里程 + EUR 173；含 1 件 23kg 托运；不可退；未预订", tz="Europe/Amsterdam")
tr("B03", "2027-05-11", "19:45", "20:15", "打车", "", "布达佩斯机场 BUD T2", 47.4333, 19.2617, "W Budapest", 47.5025, 19.0598, cur="EUR", note="落地取行李后去酒店，时间按估算")
tr("B02", "2027-05-13", "12:15", "", "打车", "", "W Budapest", 47.5025, 19.0598, "布达佩斯机场 BUD T2", 47.4333, 19.2617, cur="EUR", early=10, note="退房后去机场；时间暂按退房后估，待航班确定再调")
ws = wb.create_sheet("交通")
sheet(ws, tr_h, [7, 8, 12, 10, 10, 8, 18, 22, 10, 11, 22, 10, 11, 10, 9, 7, 8, 14, 20, 15], R,
      date_cols={"日期"}, time_cols={"出发时间", "到达时间"})
dropdown(ws, tr_h, "方式", modes)
dropdown(ws, tr_h, "状态", ["计划", "已预订", "已完成", "取消"])

# ---------- 配置.xlsx（单独文件） ----------
cfg_h = ["参数", "值", "说明"]
cfg = [
    ["SerpApi Key", "", "粘贴你的 SerpApi Key。注意：此文件在 OneDrive 里会同步到云端；留空则改从 Mac 钥匙串读取"],
    ["默认交通方式", "公共交通", "去下一个地点时用来估算路程：公共交通 / 驾车 / 步行 / 最佳"],
    ["默认提前到达(分钟)", 10, "行里没填“提前到达(分钟)”时使用"],
    ["出门前提醒(分钟)", 15, "在“建议出门时间”之前多少分钟弹出提醒"],
    ["查询窗口(小时)", 3, "只为未来几小时内的安排查路线，节省 SerpApi 次数"],
    ["路线缓存(分钟)", 45, "同一段路线多久内不重复查询"],
    ["早报时间", "08:00", "每天这个时间推送当天日程 + 天气；留空则不发"],
    ["早报查天气", "是", "是 / 否（每天用 1 次 SerpApi）"],
    ["语言", "zh-CN", "SerpApi 返回语言"],
    ["手机推送(ntfy 频道)", "", "在手机 ntfy App 里订阅这个频道名即可收到提醒；留空则不推送。频道名相当于密码，别外传"],
    ["ntfy 服务器", "https://ntfy.sh", "一般不用改"],
    ["Mac 本地提醒", "是", "是 / 否。小程序云端提醒跑通后改成“否”，避免重复；同步不受影响"],
    ["小程序 AppID", "", "同步到微信小程序用"],
    ["小程序 AppSecret", "", "小程序后台 → 开发管理 → 开发设置。注意：此文件会同步到 OneDrive 云端"],
    ["云环境 ID", "", "云开发环境 ID"],
    ["同步口令", "", "小程序首页「Excel 同步」里生成后粘贴到这里"],
]
cwb = Workbook()
ws = cwb.active
ws.title = "提醒设置"
sheet(ws, cfg_h, [22, 40, 80], cfg)
ws["B2"].fill = PatternFill("solid", fgColor="FFF4CE")
cwb.save(sys.argv[2])
print("saved", sys.argv[2])

wb.save(out)
print("saved", out)
