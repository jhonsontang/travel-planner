"""给 Excel 里的地面交通算出大致的行车 / 步行路线，存到 plan/routes.json，示意地图用。
用的是开放路网 OSRM 的公共服务（只算新出现的路段，结果会缓存）。航班、火车这类不需要算，前端会画弧线。
用法: python3 cloud/routes.py plan/旅行计划.xlsx plan/routes.json
"""
import json
import os
import sys
import time
import urllib.request

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "reminder"))
from trip_reminder import read_xlsx, fnum, s  # noqa: E402

PROFILE = {"打车": "car", "自驾": "car", "公交": "car", "驾车": "car", "步行": "foot", "骑行": "bike"}
SERVER = {
    "car": "https://router.project-osrm.org/route/v1/driving/",
    "foot": "https://routing.openstreetmap.de/routed-foot/route/v1/foot/",
    "bike": "https://routing.openstreetmap.de/routed-bike/route/v1/bike/",
}


def key(a, b, prof):
    return f"{a[0]:.5f},{a[1]:.5f};{b[0]:.5f},{b[1]:.5f};{prof}"


def simplify(pts, tol=0.00012):
    """Douglas-Peucker，坐标是 [纬度, 经度]"""
    if len(pts) < 3:
        return pts
    keep = [False] * len(pts)
    keep[0] = keep[-1] = True
    stack = [(0, len(pts) - 1)]
    while stack:
        i, j = stack.pop()
        (ay, ax), (by, bx) = pts[i], pts[j]
        dx, dy = bx - ax, by - ay
        L = (dx * dx + dy * dy) ** 0.5 or 1e-12
        best, idx = 0, None
        for k in range(i + 1, j):
            py, px = pts[k]
            d = abs(dy * (px - ax) - dx * (py - ay)) / L
            if d > best:
                best, idx = d, k
        if idx is not None and best > tol:
            keep[idx] = True
            stack += [(i, idx), (idx, j)]
    return [p for p, k in zip(pts, keep) if k]


def fetch(a, b, prof):
    url = f"{SERVER[prof]}{a[1]},{a[0]};{b[1]},{b[0]}?overview=full&geometries=geojson"
    req = urllib.request.Request(url, headers={"User-Agent": "travel-planner/1.0"})
    with urllib.request.urlopen(req, timeout=20) as r:
        j = json.load(r)
    rt = j["routes"][0]
    pts = [[round(y, 5), round(x, 5)] for x, y in rt["geometry"]["coordinates"]]
    return {"pts": simplify(pts), "km": round(rt["distance"] / 1000, 1), "min": round(rt["duration"] / 60)}


def main(src, out):
    old = {}
    if os.path.exists(out):
        with open(out, encoding="utf-8") as f:
            old = json.load(f)
    new, fetched = {}, 0
    for r in read_xlsx(src).get("交通", []):
        prof = PROFILE.get(s(r.get("方式")))
        a = (fnum(r.get("出发纬度")), fnum(r.get("出发经度")))
        b = (fnum(r.get("到达纬度")), fnum(r.get("到达经度")))
        if not prof or None in a + b:
            continue
        k = key(a, b, prof)
        if k in old:
            new[k] = old[k]
            continue
        try:
            new[k] = fetch(a, b, prof)
            fetched += 1
            print("路线", s(r.get("出发地")), "→", s(r.get("到达地")), new[k]["km"], "km", len(new[k]["pts"]), "点")
            time.sleep(1.2)  # 公共服务限速
        except Exception as e:  # 算不出来就让前端画弧线
            print("跳过", s(r.get("出发地")), "→", s(r.get("到达地")), e)
    with open(out, "w", encoding="utf-8") as f:
        json.dump(new, f, ensure_ascii=False, separators=(",", ":"))
    print(f"共 {len(new)} 段，新算 {fetched} 段 -> {out}")


if __name__ == "__main__":
    main(*sys.argv[1:3])
