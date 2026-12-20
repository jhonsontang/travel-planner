"""把 旅行计划.xlsx 转成手机看板页面（数据快照内嵌在页面里）。
用法: python3 build_mobile.py 旅行计划.xlsx 模板.html 输出.html [routes.json]
"""
import datetime as dt
import json
import sys
import openpyxl

src, tpl, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src, data_only=True)


def rows(name):
    if name not in wb.sheetnames:
        return []
    it = wb[name].iter_rows(values_only=True)
    head = [str(h).strip() if h else "" for h in next(it)]
    return [dict(zip(head, r)) for r in it if any(v not in (None, "") for v in r)]


def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def d(v):
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return s(v)[:10]


def t(v):
    if isinstance(v, (dt.time, dt.datetime)):
        return v.strftime("%H:%M")
    return s(v)[:5]


def n(v):
    try:
        return float(v) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


trips = [{"id": s(r.get("行程ID")), "name": s(r.get("名称")), "dest": s(r.get("目的地")),
          "start": d(r.get("开始日期")), "end": d(r.get("结束日期")), "tz": s(r.get("时区")),
          "budget": n(r.get("预算")), "cur": s(r.get("货币"))} for r in rows("行程") if s(r.get("行程ID"))]
items = []
for r in rows("日程"):
    if not s(r.get("名称")) or s(r.get("状态")) == "取消":
        continue
    items.append({"k": "stop", "trip": s(r.get("行程ID")), "date": d(r.get("日期")), "start": t(r.get("开始时间")),
                  "end": t(r.get("结束时间")), "type": s(r.get("类型")) or "其它", "name": s(r.get("名称")),
                  "addr": s(r.get("地址")), "lat": n(r.get("纬度")), "lng": n(r.get("经度")), "ref": s(r.get("预订号")),
                  "cost": n(r.get("费用")), "cur": s(r.get("货币")), "status": s(r.get("状态")), "note": s(r.get("备注"))})
for r in rows("交通"):
    if s(r.get("状态")) == "取消" or not (s(r.get("出发地")) or s(r.get("到达地"))):
        continue
    items.append({"k": "move", "trip": s(r.get("行程ID")), "date": d(r.get("日期")), "start": t(r.get("出发时间")),
                  "end": t(r.get("到达时间")), "edate": d(r.get("到达日期")) or d(r.get("日期")), "type": "交通", "mode": s(r.get("方式")) or "其它", "no": s(r.get("班次号")),
                  "from": s(r.get("出发地")), "flat": n(r.get("出发纬度")), "flng": n(r.get("出发经度")),
                  "to": s(r.get("到达地")), "tlat": n(r.get("到达纬度")), "tlng": n(r.get("到达经度")),
                  "ref": s(r.get("预订号")), "cost": n(r.get("费用")), "cur": s(r.get("货币")),
                  "status": s(r.get("状态")), "note": s(r.get("备注"))})
# 跨天到达的交通（比如 5/13 起飞、5/14 落地），在到达那天加一条“抵达”
for i in [i for i in items if i["k"] == "move" and i["edate"] > i["date"] and i["end"]]:
    items.append({"k": "stop", "arr": True, "trip": i["trip"], "date": i["edate"], "start": i["end"], "end": "", "type": "交通",
                  "name": f"抵达 {i['to']}", "addr": f"{i['mode']} {i['no']}".strip() + f"，{i['date'][5:]} {i['start']} 从 {i['from']} 出发",
                  "lat": i["tlat"], "lng": i["tlng"], "ref": "", "cost": None, "cur": "", "status": i["status"], "note": ""})
PROFILE = {"打车": "car", "自驾": "car", "公交": "car", "驾车": "car", "步行": "foot", "骑行": "bike"}
routes = {}
if len(sys.argv) > 4:
    try:
        routes = json.load(open(sys.argv[4], encoding="utf-8"))
    except FileNotFoundError:
        pass
for i in items:
    if i["k"] == "move" and None not in (i["flat"], i["flng"], i["tlat"], i["tlng"]) and i["mode"] in PROFILE:
        rk = f'{i["flat"]:.5f},{i["flng"]:.5f};{i["tlat"]:.5f},{i["tlng"]:.5f};{PROFILE[i["mode"]]}'
        if rk in routes:
            i["route"] = routes[rk]["pts"]
items.sort(key=lambda i: (i["date"], i["start"]))
recs = [{"trip": s(r.get("行程ID")), "date": d(r.get("日期")), "meal": s(r.get("餐次")), "name": s(r.get("店名")),
         "kind": s(r.get("类型")), "addr": s(r.get("地址")), "lat": n(r.get("纬度")), "lng": n(r.get("经度")),
         "price": s(r.get("人均")), "why": s(r.get("推荐理由")), "must": s(r.get("必点")), "city": s(r.get("城市")),
         "note": s(r.get("备注"))} for r in rows("美食推荐") if s(r.get("店名"))]
data = {"trips": trips, "items": items, "recs": recs, "built": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
js = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
html = open(tpl, encoding="utf-8").read().replace("/*__DATA__*/null", js)
open(out, "w", encoding="utf-8").write(html)
print("items", len(items), "->", out)
