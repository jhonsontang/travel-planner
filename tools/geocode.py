"""一次性地理编码：读 plan/geocode_in.json（[{"key":..,"q":..}]），用 OSM Nominatim 查坐标，写 plan/geocode_out.json。"""
import json, time, urllib.parse, urllib.request
src = json.load(open("plan/geocode_in.json", encoding="utf-8"))
out = {}
for it in src:
    url = "https://nominatim.openstreetmap.org/search?" + urllib.parse.urlencode({"q": it["q"], "format": "json", "limit": 1})
    req = urllib.request.Request(url, headers={"User-Agent": "travel-planner/1.0 (personal trip planner)"})
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            j = json.load(r)
        out[it["key"]] = {"lat": float(j[0]["lat"]), "lng": float(j[0]["lon"]), "name": j[0]["display_name"]} if j else None
    except Exception as e:
        out[it["key"]] = {"error": str(e)}
    print(it["key"], out[it["key"]])
    time.sleep(1.2)
json.dump(out, open("plan/geocode_out.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
