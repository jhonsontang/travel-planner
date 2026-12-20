#!/usr/bin/env python3
"""旅行提醒：读取 旅行计划.xlsx，按时间 + 地点用 SerpApi 估算路程，在该出门时弹出 Mac 通知。

只用 Python 标准库（macOS 自带的 python3 即可运行）。
用法：
    python3 trip_reminder.py                 # 正常运行一次（launchd 每 10 分钟调用）
    python3 trip_reminder.py --dry-run       # 只打印将要提醒的内容，不弹通知、不记状态
    python3 trip_reminder.py --now "2027-01-16 08:50"   # 假装现在是某个当地时间，用来测试
    python3 trip_reminder.py --list          # 列出接下来 24 小时的安排和建议出门时间
    python3 trip_reminder.py --test-push     # 发一条测试通知（Mac + 手机）
    python3 trip_reminder.py --sync          # 立即同步到微信小程序

参数读取自同文件夹的 配置.xlsx（「提醒设置」表）。
SerpApi Key 读取顺序：环境变量 SERPAPI_KEY → 配置.xlsx 的“SerpApi Key” → macOS 钥匙串（服务名 trip-reminder-serpapi）。
没有 Key 时仍然会按“开始时间 - 提前量”提醒，只是不估算路程。
"""
import argparse
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from zoneinfo import ZoneInfo

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_XLSX = os.path.join(os.path.dirname(HERE), "旅行计划.xlsx")
STATE_FILE = os.environ.get("TRIP_STATE") or os.path.expanduser("~/Library/Application Support/trip-reminder/state.json")
STATE_DIR = os.path.dirname(STATE_FILE)
CLOUD = os.environ.get("TRIP_RUNNER") == "cloud"  # 在 GitHub 上运行：不弹 Mac 通知，不做小程序同步
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


# ---------------- 读取 xlsx（无第三方依赖） ----------------
def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    out = {}
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = {r.get("Id"): r.get("Target") for r in rels}
        for sh in wb.find("m:sheets", NS):
            t = target[sh.get(REL_NS)].lstrip("/")
            t = t if t.startswith("xl/") else "xl/" + t
            root = ET.fromstring(z.read(t))
            rows = []
            for row in root.iter("{%s}row" % NS["m"]):
                vals = {}
                for c in row.findall("m:c", NS):
                    typ, v = c.get("t"), c.find("m:v", NS)
                    if typ == "s" and v is not None:
                        val = shared[int(v.text)]
                    elif typ == "inlineStr":
                        val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
                    elif v is None:
                        val = None
                    elif typ in ("str", "e"):
                        val = v.text
                    elif typ == "b":
                        val = v.text == "1"
                    else:
                        val = float(v.text)
                    vals[col_index(c.get("r"))] = val
                if vals:
                    rows.append([vals.get(i) for i in range(max(vals) + 1)])
            if rows:
                head = [str(h).strip() if h is not None else "" for h in rows[0]]
                out[sh.get("name")] = [dict(zip(head, r + [None] * (len(head) - len(r)))) for r in rows[1:]]
            else:
                out[sh.get("name")] = []
    return out


def s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def fnum(v):
    try:
        return float(v) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


def to_date(v):
    if isinstance(v, (int, float)):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", s(v))
    return dt.date(int(m[1]), int(m[2]), int(m[3])) if m else None


def to_time(v):
    if isinstance(v, (int, float)):
        total = round((v % 1) * 1440)
        return dt.time((total // 60) % 24, total % 60)
    m = re.search(r"(\d{1,2})[:：](\d{2})", s(v))
    return dt.time(int(m[1]), int(m[2])) if m else None


# ---------------- 数据整理 ----------------
def load_plan(path):
    book = read_xlsx(path)
    trips = {}
    for r in book.get("行程", []):
        tid = s(r.get("行程ID"))
        if tid:
            trips[tid] = {"name": s(r.get("名称")), "dest": s(r.get("目的地")), "tz": s(r.get("时区")) or None}

    cfg = {s(r.get("参数")): r.get("值") for r in book.get("提醒设置", []) if s(r.get("参数"))}

    events = []
    def tzof(tid):
        name = (trips.get(tid) or {}).get("tz")
        try:
            return ZoneInfo(name) if name else None
        except Exception:
            return None

    for r in book.get("日程", []):
        if not s(r.get("名称")) or s(r.get("状态")) in ("取消", "已完成"):
            continue
        d, t = to_date(r.get("日期")), to_time(r.get("开始时间"))
        if not d or not t:
            continue
        tz = tzof(s(r.get("行程ID")))
        if s(r.get("时区")):  # 日程行可以单独指定时区（例如同一行程跨了时区）
            try:
                tz = ZoneInfo(s(r.get("时区")))
            except Exception:
                pass
        lat, lng = fnum(r.get("纬度")), fnum(r.get("经度"))
        events.append({
            "key": "日程:" + (s(r.get("ID")) or s(r.get("名称"))) + ":" + d.isoformat(),
            "kind": "stop", "type": s(r.get("类型")), "trip": s(r.get("行程ID")),
            "start": dt.datetime.combine(d, t, tz), "end": _end(d, r.get("结束时间"), tz),
            "title": s(r.get("名称")), "place": s(r.get("地址")) or s(r.get("名称")),
            "coords": (lat, lng) if lat is not None and lng is not None else None,
            "end_place": s(r.get("地址")) or s(r.get("名称")),
            "end_coords": (lat, lng) if lat is not None and lng is not None else None,
            "early": fnum(r.get("提前到达(分钟)")), "ref": s(r.get("预订号")),
        })
    for r in book.get("交通", []):
        if s(r.get("状态")) in ("取消", "已完成") or not (s(r.get("出发地")) or s(r.get("到达地"))):
            continue
        d, t = to_date(r.get("日期")), to_time(r.get("出发时间"))
        if not d or not t:
            continue
        tz = tzof(s(r.get("行程ID")))
        if s(r.get("出发时区")):
            try:
                tz = ZoneInfo(s(r.get("出发时区")))
            except Exception:
                pass
        arrive_tz = tzof(s(r.get("行程ID"))) or tz
        if s(r.get("到达时区")):
            try:
                arrive_tz = ZoneInfo(s(r.get("到达时区")))
            except Exception:
                pass
        flat, flng = fnum(r.get("出发纬度")), fnum(r.get("出发经度"))
        tlat, tlng = fnum(r.get("到达纬度")), fnum(r.get("到达经度"))
        mode, no = s(r.get("方式")), s(r.get("班次号"))
        events.append({
            "key": "交通:" + (s(r.get("ID")) or no or s(r.get("出发地"))) + ":" + d.isoformat(),
            "kind": "move", "type": mode, "trip": s(r.get("行程ID")),
            "start": dt.datetime.combine(d, t, tz),
            # 到达日期 / 到达时区 可以不填：默认和出发同一天，时区用行程时区
            "end": _end(to_date(r.get("到达日期")) or d, r.get("到达时间"), arrive_tz),
            "title": f"{mode} {no}".strip() + f"：{s(r.get('出发地'))} → {s(r.get('到达地'))}",
            "place": s(r.get("出发地")), "coords": (flat, flng) if flat is not None and flng is not None else None,
            "end_place": s(r.get("到达地")), "end_coords": (tlat, tlng) if tlat is not None and tlng is not None else None,
            "early": fnum(r.get("提前到达(分钟)")), "ref": s(r.get("预订号")),
        })
    events.sort(key=lambda e: e["start"].astimezone(dt.timezone.utc) if e["start"].tzinfo else e["start"].astimezone())
    return trips, cfg, events


def _end(d, v, tz):
    t = to_time(v)
    return dt.datetime.combine(d, t, tz) if t else None


def aware(x):
    return x if x.tzinfo else x.astimezone()


def previous_location(events, ev):
    """上一项结束的位置：同一行程里、开始时间早于本项的最后一个事件。"""
    prev = None
    for e in events:
        if e is ev:
            break
        if e["trip"] == ev["trip"] and aware(e["start"]) < aware(ev["start"]):
            prev = e
    same_day = prev and ev["start"].date() in (prev["start"].date(), prev["end"].date() if prev.get("end") else None)
    if not same_day:  # 跨天到达的航班（比如 5/13 起飞 5/14 落地）也算当天的上一项
        # 隔夜：找当前行程里最近的住宿
        hotels = [e for e in events if e["trip"] == ev["trip"] and e["type"] == "住宿" and aware(e["start"]) < aware(ev["start"])]
        if hotels:
            return hotels[-1]["end_place"], hotels[-1]["end_coords"], hotels[-1]["title"]
        if not prev:
            return None, None, None
    label = prev["title"] if prev["kind"] == "stop" else prev["end_place"]
    return prev["end_place"], prev["end_coords"], label


# ---------------- SerpApi ----------------
MODE_CODE = {"公共交通": "3", "驾车": "0", "步行": "2", "最佳": "6", "骑行": "1"}


def serpapi_key(cfg=None):
    if os.environ.get("SERPAPI_KEY"):
        return os.environ["SERPAPI_KEY"]
    if cfg and s(cfg.get("SerpApi Key")):
        return s(cfg.get("SerpApi Key"))
    try:
        return subprocess.run(["security", "find-generic-password", "-s", "trip-reminder-serpapi", "-w"],
                              capture_output=True, text=True, timeout=10).stdout.strip() or None
    except Exception:
        return None


_SSL = None


def ssl_context():
    """python.org 安装的 Python 默认没有根证书：依次尝试 certifi、系统默认、macOS 钥匙串里的系统根证书。"""
    global _SSL
    if _SSL:
        return _SSL
    import ssl
    ctx = ssl.create_default_context()
    try:
        import certifi
        ctx.load_verify_locations(certifi.where())
    except Exception:
        pass
    if not ctx.get_ca_certs() and sys.platform == "darwin":
        pem = ""
        for kc in ("/System/Library/Keychains/SystemRootCertificates.keychain", "/Library/Keychains/System.keychain"):
            try:
                pem += subprocess.run(["security", "find-certificate", "-a", "-p", kc],
                                      capture_output=True, text=True, timeout=20).stdout
            except Exception:
                pass
        if pem:
            ctx.load_verify_locations(cadata=pem)
    _SSL = ctx
    return ctx


def serpapi(params, key):
    params = dict(params, api_key=key)
    url = "https://serpapi.com/search.json?" + urllib.parse.urlencode(params)
    with urllib.request.urlopen(url, timeout=30, context=ssl_context()) as r:
        return json.loads(r.read().decode())


def directions(origin, ocoords, dest, dcoords, arrive_by, mode, hl, key):
    p = {"engine": "google_maps_directions", "hl": hl, "travel_mode": MODE_CODE.get(mode, "3")}
    if ocoords:
        p["start_coords"] = f"{ocoords[0]},{ocoords[1]}"
    else:
        p["start_addr"] = origin
    if dcoords:
        p["end_coords"] = f"{dcoords[0]},{dcoords[1]}"
    else:
        p["end_addr"] = dest
    if p["travel_mode"] == "3":
        p["time"] = f"arrive_by:{int(arrive_by.timestamp())}"
    data = serpapi(p, key)
    routes = data.get("directions") or []
    if not routes:
        raise RuntimeError(data.get("error") or "没有找到路线")
    best = min(routes, key=lambda r: r.get("duration") or 10 ** 9)
    summary = best.get("via") or " → ".join(t.get("title", "") for t in best.get("trips", [])[:4] if t.get("title"))
    return {"seconds": best.get("duration") or 0, "text": best.get("formatted_duration", ""),
            "via": summary, "url": data.get("search_metadata", {}).get("google_maps_directions_url", "")}


def weather(place, hl, key):
    data = serpapi({"engine": "google", "q": f"{place} 天气", "hl": hl}, key)
    ab = data.get("answer_box") or {}
    if ab.get("temperature"):
        temp, unit = ab.get("temperature"), (ab.get("unit") or "").lower()
        try:
            if unit.startswith("f"):
                temp = round((float(temp) - 32) * 5 / 9)
        except ValueError:
            pass
        return f"{ab.get('weather', '')} {temp}°C".strip()
    return None


# ---------------- 通知 ----------------
PUSH = {}  # 手机推送设置：topic / server


def push_phone(title, body, click=""):
    topic = PUSH.get("topic")
    if not topic:
        return
    server = (PUSH.get("server") or "https://ntfy.sh").rstrip("/")
    msg = {"topic": topic, "title": title, "message": body, "tags": ["alarm_clock"]}
    if click:
        msg["click"] = click
    req = urllib.request.Request(server, data=json.dumps(msg).encode(), method="POST",
                                 headers={"Content-Type": "application/json"})
    try:
        urllib.request.urlopen(req, timeout=20, context=ssl_context()).read()
    except Exception as ex:
        print("手机推送失败：", ex)


def notify(title, body, dry, click=""):
    print(f"[通知] {title} | {body}")
    if dry:
        return
    push_phone(title, body, click)
    if CLOUD or not shutil.which("osascript"):
        return
    q = lambda x: x.replace("\\", "\\\\").replace('"', '\\"')
    subprocess.run(["osascript", "-e", f'display notification "{q(body)}" with title "{q(title)}" sound name "Glass"'],
                   check=False)


def load_state():
    try:
        with open(STATE_FILE) as f:
            return json.load(f)
    except Exception:
        return {"sent": {}, "cache": {}, "brief": ""}


def save_state(st):
    os.makedirs(STATE_DIR, exist_ok=True)
    cutoff = (dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=7)).isoformat()
    st["sent"] = {k: v for k, v in st["sent"].items() if v > cutoff}
    with open(STATE_FILE, "w") as f:
        json.dump(st, f, ensure_ascii=False, indent=1)


# ---------------- 主逻辑 ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx", nargs="?", default=DEFAULT_XLSX)
    ap.add_argument("--config", help="配置文件，默认是 Excel 同文件夹的 配置.xlsx")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--sync", action="store_true", help="立即同步到微信小程序（不管内容有没有变）")
    ap.add_argument("--test-push", action="store_true", help="发一条测试通知到 Mac 和手机")
    ap.add_argument("--now", help="当地时间，例如 2027-01-16 08:50（按行程时区解释）")
    a = ap.parse_args()

    trips, cfg, events = load_plan(a.xlsx)
    cfg_path = a.config or os.path.join(os.path.dirname(os.path.abspath(a.xlsx)), "配置.xlsx")
    if os.path.exists(cfg_path):
        rows = read_xlsx(cfg_path).get("提醒设置", [])
        cfg.update({s(r.get("参数")): r.get("值") for r in rows if s(r.get("参数"))})
    mode = s(cfg.get("默认交通方式")) or "公共交通"
    default_early = fnum(cfg.get("默认提前到达(分钟)")) or 10
    lead = fnum(cfg.get("出门前提醒(分钟)")) or 15
    window = dt.timedelta(hours=fnum(cfg.get("查询窗口(小时)")) or 3)
    cache_min = fnum(cfg.get("路线缓存(分钟)")) or 45
    hl = s(cfg.get("语言")) or "zh-CN"
    key = serpapi_key(cfg)
    PUSH.update(topic=os.environ.get("NTFY_TOPIC") or s(cfg.get("手机推送(ntfy 频道)")), server=s(cfg.get("ntfy 服务器")))
    dry = a.dry_run or a.list
    if a.test_push:
        notify("旅行提醒测试", "收到这条说明手机推送已经通了 ✅", False)
        return

    now = dt.datetime.now(dt.timezone.utc)
    if a.now:
        fake = dt.datetime.fromisoformat(a.now)
        tz = next((e["start"].tzinfo for e in events if e["start"].tzinfo and aware(e["start"]).date() >= fake.date()), None)
        now = (fake.replace(tzinfo=tz) if tz else fake.astimezone()).astimezone(dt.timezone.utc)

    st = load_state() if not a.dry_run else {"sent": {}, "cache": {}, "brief": ""}
    if a.list:
        window = dt.timedelta(hours=24)

    # ---- 同步到微信小程序 ----
    if not a.dry_run and not a.list and not CLOUD:
        try:
            sys.path.insert(0, HERE)
            import excel_sync
            excel_sync.sync(read_xlsx(a.xlsx), cfg, st, {"s": s, "fnum": fnum, "to_date": to_date, "to_time": to_time},
                            ssl_context(), force=a.sync)
        except Exception as ex:
            print("同步到小程序出错：", ex)
        if a.sync:
            save_state(st)
            return
    if s(cfg.get("Mac 本地提醒")) == "否" and not a.list and not a.dry_run and not CLOUD:
        save_state(st)
        return

    # ---- 早报 ----
    brief_t = to_time(cfg.get("早报时间"))
    if brief_t and not a.list:
        upcoming = [e for e in events if aware(e["start"]) > now - dt.timedelta(hours=12)]
        if upcoming:
            tz = upcoming[0]["start"].tzinfo
            local_now = now.astimezone(tz) if tz else now.astimezone()
            today = local_now.date()
            todays = [e for e in events if aware(e["start"]).astimezone(local_now.tzinfo).date() == today]
            if todays and local_now.time() >= brief_t and st.get("brief") != today.isoformat():
                lines = [f"{e['start'].strftime('%H:%M')} {e['title']}" for e in todays[:6]]
                w = None
                if key and s(cfg.get("早报查天气")) != "否":
                    dest = trips.get(todays[0]["trip"], {}).get("dest") or todays[0]["place"]
                    try:
                        w = weather(dest, hl, key)
                    except Exception as ex:
                        print("天气查询失败：", ex)
                notify(f"今日行程 {today.strftime('%m-%d')}" + (f" · {w}" if w else ""), "；".join(lines), dry)
                st["brief"] = today.isoformat()

    # ---- 出门提醒 ----
    for ev in events:
        start = aware(ev["start"])
        if not (now <= start <= now + window) or ev["key"] in st["sent"]:
            continue
        early = ev["early"] if ev["early"] is not None else default_early
        travel, via, url = None, "", ""
        origin, ocoords, olabel = previous_location(events, ev)
        same_place = origin and (origin == ev["place"] or (ocoords and ev["coords"] and
                                 abs(ocoords[0] - ev["coords"][0]) + abs(ocoords[1] - ev["coords"][1]) < 0.002))
        if key and origin and not same_place:
            ck = f"{origin}|{ocoords}|{ev['place']}|{ev['coords']}|{mode}"
            c = st["cache"].get(ck)
            if c and now - dt.datetime.fromisoformat(c["at"]) < dt.timedelta(minutes=cache_min):
                r = c["r"]
            else:
                try:
                    r = directions(origin, ocoords, ev["place"], ev["coords"], start - dt.timedelta(minutes=early), mode, hl, key)
                    st["cache"][ck] = {"at": now.isoformat(), "r": r}
                except Exception as ex:
                    print(f"路线查询失败（{ev['title']}）：", ex)
                    r = None
            if r:
                travel, via, url = r["seconds"], r["via"], r["url"]

        leave_by = start - dt.timedelta(minutes=early) - dt.timedelta(seconds=travel or 0)
        notify_at = leave_by - dt.timedelta(minutes=lead)
        loc = ev["start"].tzinfo
        fmt = lambda x: x.astimezone(loc).strftime("%H:%M") if loc else x.astimezone().strftime("%H:%M")
        if a.list:
            print(f"{fmt(start)}  {ev['title']}  | 建议 {fmt(leave_by)} 出门"
                  + (f"（路程约 {round(travel / 60)} 分钟，从 {olabel}）" if travel else "（未估算路程）"))
            continue
        if now >= notify_at:
            body = f"{fmt(start)} {ev['title']}。"
            if travel:
                body += f" 从{olabel}出发约 {round(travel / 60)} 分钟" + (f"（{via}）" if via else "") + "。"
            if early:
                body += f" 已含提前 {int(early)} 分钟。"
            if ev["ref"]:
                body += f" 预订号 {ev['ref']}"
            mins_left = int((leave_by - now).total_seconds() // 60)
            title = f"⏰ {fmt(leave_by)} 前出门" + (f"（还有 {mins_left} 分钟）" if mins_left > 0 else "（现在就该出发）")
            notify(title, body, dry, url)
            if url:
                print("   路线：", url)
            st["sent"][ev["key"]] = now.isoformat()
        elif dry:
            print(f"[未到提醒时间] {fmt(start)} {ev['title']}：建议 {fmt(leave_by)} 出门，{fmt(notify_at)} 提醒"
                  + (f"（路程约 {round(travel / 60)} 分钟，从 {olabel}）" if travel else "（未估算路程）"))

    if not a.dry_run and not a.list:
        save_state(st)


if __name__ == "__main__":
    try:
        main()
    except FileNotFoundError as e:
        print("找不到 Excel：", e, file=sys.stderr)
        sys.exit(1)
