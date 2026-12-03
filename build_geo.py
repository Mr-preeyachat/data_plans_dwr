"""
build_geo.py  -  แปลงเชฟไฟล์ (GeoJSON พิกัด UTM) ให้เป็นไฟล์เบาสำหรับแผนที่ Full-screen

วิธีใช้ (ติดตั้งครั้งเดียว):   pip install shapely pyproj
รัน:                           python build_geo.py
                               (หรือระบุโฟลเดอร์: python build_geo.py โฟลเดอร์ต้นทาง)

ต้นทาง (วางไว้ในโฟลเดอร์ assets/ ข้างไฟล์นี้ หรือข้าง build_geo.py):
    DWR_5.geojson    ชั้นจังหวัด  (ฟิลด์ PROVINCE_N, PROVINCE_I, ภาคสทนช, DWR1_11)
    MB_5_1.geojson   ชั้นลุ่มน้ำ  (ฟิลด์ MBASIN_T, MB_CODE)

ปลายทาง: assets/geo/
    provinces.json   77 จังหวัด
    regions.json     ภาค (รวมจังหวัดตามฟิลด์ ภาคสทนช)
    agencies.json    หน่วยงาน (รวมจังหวัดตามฟิลด์ DWR1_11 : สทภ.1-11, ส่วนกลาง)
    basins.json      ลุ่มน้ำหลัก (รวมส่วน "(เกาะ)" เข้ากับลุ่มน้ำแม่)

ทำอะไรบ้าง: แปลงพิกัด UTM -> ละติจูด/ลองจิจูด, รวมพื้นที่ตามกลุ่ม, ลดความละเอียดเส้นขอบ,
            ตัดเกาะเล็กจิ๋วทิ้ง แล้วบันทึกแบบกะทัดรัด (หลัก MB แทนที่จะเป็น 25 MB)
"""
import json
import os
import re
import sys
from collections import defaultdict

from pyproj import Transformer
from shapely.geometry import shape, mapping, MultiPolygon, Polygon
from shapely.ops import unary_union, transform

HERE = os.path.dirname(os.path.abspath(__file__))

# ---- ตั้งค่า ----
PROVINCE_FILE = "DWR_5.geojson"
BASIN_FILE = "MB_5_1.geojson"
SIMPLIFY_M = 150          # ความละเอียดเส้นขอบ (เมตร) ยิ่งน้อยยิ่งละเอียดแต่ไฟล์ใหญ่ขึ้น
MIN_AREA_M2 = 300_000     # ตัดเกาะ/ชิ้นที่เล็กกว่า 0.3 ตร.กม.
DECIMALS = 4              # ทศนิยมของพิกัด (4 ~ 11 เมตร)
CLOSE_M = 30              # ปิดรอยแยกเล็ก ๆ ระหว่างจังหวัดหลังรวมพื้นที่


def find_source(name, extra_dir=None):
    cands = []
    if extra_dir:
        cands += [os.path.join(extra_dir, name)]
    cands += [os.path.join(HERE, "assets", name), os.path.join(HERE, name)]
    for c in cands:
        if os.path.exists(c):
            return c
    raise FileNotFoundError(f"ไม่พบไฟล์ {name} (ค้นใน: {', '.join(cands)})")


def load(path):
    with open(path, encoding="utf-8") as f:
        gj = json.load(f)
    crs = "EPSG:32647"
    try:
        m = re.search(r"EPSG:+(\d+)", gj["crs"]["properties"]["name"])
        if m:
            crs = "EPSG:" + m.group(1)
    except Exception:
        pass
    return gj["features"], crs


def clean(geom, to_wgs84):
    """ลดความละเอียด -> ตัดชิ้นเล็ก -> แปลงเป็นละติจูด/ลองจิจูด -> ปัดเศษพิกัด"""
    geom = geom.simplify(SIMPLIFY_M, preserve_topology=True)
    if not geom.is_valid:
        geom = geom.buffer(0)
    polys = list(geom.geoms) if hasattr(geom, "geoms") else [geom]
    polys = [p for p in polys if isinstance(p, Polygon) and p.area >= MIN_AREA_M2]
    if not polys:
        return None
    geom = MultiPolygon(polys)
    geom = transform(to_wgs84, geom)
    return round_coords(mapping(geom))


def round_coords(g):
    def rc(c):
        if isinstance(c[0], (int, float)):
            return [round(c[0], DECIMALS), round(c[1], DECIMALS)]
        return [rc(x) for x in c]
    return {"type": g["type"], "coordinates": rc(g["coordinates"])}


def dissolve(geoms):
    u = unary_union(geoms)
    if CLOSE_M:
        u = u.buffer(CLOSE_M).buffer(-CLOSE_M)
    return u


def write(out_dir, filename, features):
    path = os.path.join(out_dir, filename)
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"type": "FeatureCollection", "features": features}, f, ensure_ascii=False, separators=(",", ":"))
    print(f"  {filename:16s} {len(features):3d} พื้นที่  {os.path.getsize(path) / 1024:8.0f} KB")


def main():
    src_dir = sys.argv[1] if len(sys.argv) > 1 else None
    out_dir = os.path.join(HERE, "assets", "geo")
    os.makedirs(out_dir, exist_ok=True)
    print("ผลลัพธ์ ->", out_dir)

    # ---------- จังหวัด / ภาค / หน่วยงาน ----------
    feats, crs = load(find_source(PROVINCE_FILE, src_dir))
    tr = Transformer.from_crs(crs, "EPSG:4326", always_xy=True).transform
    prov = []
    by_region, by_agency = defaultdict(list), defaultdict(list)
    for f in feats:
        p = f["properties"]
        g = shape(f["geometry"])
        by_region[p["ภาคสทนช"]].append(g)
        by_agency[p["DWR1_11"]].append(g)
        cg = clean(g, tr)
        if cg:
            prov.append({"type": "Feature", "geometry": cg, "properties": {
                "name": p["PROVINCE_N"], "code": p["PROVINCE_I"], "region": p["ภาคสทนช"], "agency": p["DWR1_11"]}})
    write(out_dir, "provinces.json", prov)

    def grouped(groups):
        out = []
        for name in sorted(groups):
            cg = clean(dissolve(groups[name]), tr)
            if cg:
                out.append({"type": "Feature", "geometry": cg, "properties": {"name": name}})
        return out

    write(out_dir, "regions.json", grouped(by_region))
    write(out_dir, "agencies.json", grouped(by_agency))

    # ---------- ลุ่มน้ำ (รวมส่วนเกาะเข้ากับลุ่มน้ำแม่) ----------
    feats, crs = load(find_source(BASIN_FILE, src_dir))
    tr = Transformer.from_crs(crs, "EPSG:4326", always_xy=True).transform
    by_basin, codes = defaultdict(list), {}
    for f in feats:
        p = f["properties"]
        name = re.sub(r"\s*\(เกาะ\)\s*$", "", p["MBASIN_T"]).strip()
        by_basin[name].append(shape(f["geometry"]))
        codes.setdefault(name, re.sub(r"-is$", "", str(p["MB_CODE"])))
    basins = []
    for name in sorted(by_basin, key=lambda n: codes[n]):
        cg = clean(dissolve(by_basin[name]), tr)
        if cg:
            basins.append({"type": "Feature", "geometry": cg, "properties": {"name": name, "code": codes[name]}})
    write(out_dir, "basins.json", basins)
    print("เสร็จแล้ว")


if __name__ == "__main__":
    main()
