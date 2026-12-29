#!/usr/bin/env python3
"""
ระบบจัดการข้อมูลปั๊ม-สาขา + Dashboard สรุปยอด  (Flask + SQLite)
รัน:  pip install -r requirements.txt   แล้ว   python app.py
เปิดเบราว์เซอร์ที่ http://127.0.0.1:5000

ตัวแปรแวดล้อม (ไม่บังคับ):
  SECRET_KEY=...      คีย์สำหรับ session/flash
  FLASK_DEBUG=1       เปิดโหมด debug (ห้ามใช้บนเครื่องที่คนอื่นเข้าถึงได้)
  HOST=0.0.0.0        เปิดให้เครื่องอื่นในวงแลนเข้าได้
  PORT=5000
"""
import io
import os
import re
import sqlite3
from collections import Counter, defaultdict
from datetime import datetime

from flask import (Flask, flash, g, redirect, render_template_string, request,
                   send_file, url_for)
from jinja2 import DictLoader
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("DATABASE_PATH", os.path.join(BASE_DIR, "stations.db"))

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or "change-me-please"

# ----------------------------------------------------------------------------
# ข้อมูลอ้างอิง
# ----------------------------------------------------------------------------
REGIONS = {
    "กรุงเทพฯ และปริมณฑล": "กรุงเทพมหานคร นนทบุรี ปทุมธานี สมุทรปราการ นครปฐม สมุทรสาคร",
    "ภาคกลาง": "พระนครศรีอยุธยา อ่างทอง ลพบุรี สิงห์บุรี ชัยนาท สระบุรี นครนายก สุพรรณบุรี สมุทรสงคราม",
    "ภาคตะวันออก": "ชลบุรี ระยอง จันทบุรี ตราด ฉะเชิงเทรา ปราจีนบุรี สระแก้ว",
    "ภาคตะวันตก": "ราชบุรี กาญจนบุรี เพชรบุรี ประจวบคีรีขันธ์ ตาก",
    "ภาคเหนือ": "เชียงใหม่ เชียงราย ลำปาง ลำพูน แม่ฮ่องสอน พะเยา แพร่ น่าน อุตรดิตถ์ สุโขทัย พิษณุโลก พิจิตร กำแพงเพชร นครสวรรค์ อุทัยธานี เพชรบูรณ์",
    "ภาคตะวันออกเฉียงเหนือ": "นครราชสีมา บุรีรัมย์ สุรินทร์ ศรีสะเกษ อุบลราชธานี ยโสธร ชัยภูมิ อำนาจเจริญ บึงกาฬ หนองบัวลำภู ขอนแก่น อุดรธานี เลย หนองคาย มหาสารคาม ร้อยเอ็ด กาฬสินธุ์ สกลนคร นครพนม มุกดาหาร",
    "ภาคใต้": "นครศรีธรรมราช กระบี่ พังงา ภูเก็ต สุราษฎร์ธานี ระนอง ชุมพร สงขลา สตูล ตรัง พัทลุง ปัตตานี ยะลา นราธิวาส",
}
PROV2REGION = {p: r for r, ps in REGIONS.items() for p in ps.split()}
ALL_PROVINCES = sorted(PROV2REGION)
PALETTE = ["#2f5bd6", "#0ea5a4", "#8b5cf6", "#f59e0b", "#ec4899", "#16a34a", "#64748b", "#ef4444"]

FIELDS = ["code", "name", "address", "subdistrict", "district", "province",
          "postcode", "phone", "credit", "fleetcard", "sheet", "latitude", "longitude"]
LABELS = {
    "code": "รหัส", "name": "ชื่อปั๊ม-สาขา", "address": "ที่อยู่",
    "subdistrict": "ตำบล/แขวง", "district": "อำเภอ/เขต", "province": "จังหวัด",
    "postcode": "รหัสไปรษณีย์", "phone": "เบอร์โทร", "credit": "เครดิต",
    "fleetcard": "ฟลีทการ์ด", "sheet": "ชีต/กลุ่ม",
    "latitude": "ละติจูด", "longitude": "ลองจิจูด",
}
EXPORT_FIELDS = [f for f in FIELDS if f != "sheet"]

# ลำดับสำคัญ: คำที่เจาะจงกว่าต้องมาก่อน (เช่น "รหัสไปรษณ" ต้องมาก่อน "รหัส")
HEADER_MAP = [
    ("รหัสไปรษณ", "postcode"), ("ไปรษณ", "postcode"),
    ("รหัส", "code"), ("ชื่อ", "name"),
    ("ที่อยู่", "address"), ("ตำบล", "subdistrict"), ("แขวง", "subdistrict"),
    ("อำเภอ", "district"), ("เขต", "district"), ("จังหวัด", "province"),
    ("เบอร์", "phone"), ("เครดิต", "credit"), ("เคร", "credit"),
    ("ฟลีท", "fleetcard"), ("fleet", "fleetcard"),
]
# ถ้าหัวตารางมีคำเหล่านี้ ถือว่าเป็นชีตรายการเติมก๊าซ/ทะเบียนรถ ไม่ใช่ข้อมูลปั๊ม -> ข้าม
SKIP_HINTS = ("ทะเบียนรถ", "คนขับ", "จำนวนลิตร", "เลขที่ใบสั่ง")
TRUE_VALUES = {"✓", "✔", "√", "/", "1", "true", "yes", "y", "มี", "x", "✅"}
SORTS = {"code": "code", "name": "name", "district": "district", "province": "province",
         "postcode": "postcode", "fleet": "fleetcard", "sheet": "sheet", "updated": "updated_at"}


# ----------------------------------------------------------------------------
# ฐานข้อมูล
# ----------------------------------------------------------------------------
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_):
    db = g.pop("db", None)
    if db:
        db.close()


def init_db():
    db = sqlite3.connect(DB_PATH)
    db.execute("""CREATE TABLE IF NOT EXISTS stations(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT UNIQUE NOT NULL, name TEXT NOT NULL,
        address TEXT DEFAULT '', subdistrict TEXT DEFAULT '',
        district TEXT DEFAULT '', province TEXT DEFAULT '',
        postcode TEXT DEFAULT '', phone TEXT DEFAULT '',
        credit TEXT DEFAULT '', fleetcard INTEGER DEFAULT 0,
        sheet TEXT DEFAULT '', latitude REAL, longitude REAL,
        updated_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    cols = [r[1] for r in db.execute("PRAGMA table_info(stations)")]
    if "sheet" not in cols:  # อัปเกรดฐานข้อมูลเก่า
        db.execute("ALTER TABLE stations ADD COLUMN sheet TEXT DEFAULT ''")
    if "latitude" not in cols:
        db.execute("ALTER TABLE stations ADD COLUMN latitude REAL")
    if "longitude" not in cols:
        db.execute("ALTER TABLE stations ADD COLUMN longitude REAL")
    if db.execute("SELECT COUNT(*) FROM stations").fetchone()[0] == 0:
        for row in SAMPLE:
            clean = clean_record(dict(zip(FIELDS, row)))
            db.execute(f"INSERT INTO stations({','.join(FIELDS)}) VALUES({','.join('?'*len(FIELDS))})",
                       [clean[f] for f in FIELDS])
    db.commit()
    db.close()


# ข้อมูลตัวอย่าง — นำเข้าไฟล์จริงได้ที่เมนู "นำเข้า Excel" (ติ๊ก "ลบข้อมูลเดิม" เพื่อล้างตัวอย่างนี้)
SAMPLE = [
    ("00626", "สยาม เอ็น เอส ปิโตรเลียม", "439/1 ถนนพระราม 2", "แสมดำ", "บางขุนเทียน", "กรุงเทพมหานคร", "10150", "-", "", 1),
    ("00628", "โกลด์ลีฟ โปรดักซ์", "88/1-2 หมู่ที่ 3", "บ้านแป้ง", "พรหมบุรี", "สิงห์บุรี", "16120", "-", "", 1),
    ("00630", "สุขศรี ธุรกิจ", "135 หมู่ที่ 4 ถนนมาลัยแมน", "ทุ่งกระพังโหม", "กำแพงแสน", "นครปฐม", "73140", "-", "", 1),
    ("00632", "Susco บางบ่อ", "", "", "", "", "", "", "", 0),
    ("00634", "สาขายิ่งวัฒนา เอ็นจีวี", "10 หมู่ที่ 4 ถนนหมายเลข 317", "วังน้ำเย็น", "วังน้ำเย็น", "สระแก้ว", "27210", "-", "", 0),
    ("00636", "ดีซีเค บางพลี", "89 หมู่ที่ 20 ถนนบางพลี-ดำรู", "บางพลีใหญ่", "บางพลี", "สมุทรปราการ", "10540", "-", "", 0),
    ("00639", "ธวัชภิญโญ(ขาออก)", "9/5 หมู่ที่ 7 ถนนพระราม 2", "บางแก้ว", "เมืองสมุทรสงคราม", "สมุทรสงคราม", "75000", "-", "", 1),
    ("00640", "ดนัยนา", "54 หมู่ที่ 7", "จิมพลี", "คลิ่งชัน", "กรุงเทพมหานคร", "10170", "-", "", 0),
    ("00654", "โชคดี เอ็นจีวี", "22/23-24 หมู่ที่ 3", "หน้าไม้", "ลาดหลุมแก้ว", "ปทุมธานี", "12140", "-", "", 1),
    ("00673", "ลัคกี้ พลาซ่า แอนด์ ซุปเปอรสโตร์", "4 หมู่ 13 ถนนบางนา-ตราด กม 47", "บางประกง", "บางประกง", "ฉะเชิงเทรา", "24130", "-", "", 1),
    ("00685", "สาขา ธัญสิริ", "", "", "", "", "", "", "", 0),
    ("00716", "เอส.พี.พี.ออยล์", "109/26 หมู่ที่ 3 ถนนสุขุมวิท", "คลองคำหรุ", "ชลบุรี", "ชลบุรี", "20000", "-", "", 1),
    ("00725", "บ้านบึง ซุปเปอร์ เอ็นจีวี เซอร์วิส", "23 ถนนบ้านบึง-บ้านค่าย", "บ้างบึง", "เมืองบ้านบึง", "ชลบุรี", "20170", "-", "", 1),
    ("00789", "เอกสุขสวัสดิ์", "", "", "", "", "", "", "", 0),
    ("01076", "ศรีประจันต์ปิโตรเลียม", "9/9 หมู่ที่ 2", "วังน้ำซับ", "ศรีประจันต์", "สุพรรณบุรี", "72140", "-", "", 1),
    ("01367", "สมาพันธ์พัฒนา", "", "", "", "", "", "", "", 0),
]


# ----------------------------------------------------------------------------
# ฟังก์ชันช่วย
# ----------------------------------------------------------------------------
def to_int(v, default):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def norm_province(p):
    p = (p or "").strip()
    p = re.sub(r"^(จังหวัด|จ\.)\s*", "", p)
    if p in ("กรุงเทพ", "กรุงเทพฯ", "กทม", "กทม.", "Bangkok"):
        p = "กรุงเทพมหานคร"
    return p


def to_bool(v):
    return 1 if str(v or "").strip().lower() in TRUE_VALUES else 0


def clean_record(d):
    out = {f: ("" if d.get(f) is None else str(d.get(f)).strip()) for f in FIELDS}
    if out["code"].isdigit():
        out["code"] = out["code"].zfill(5)
    out["province"] = norm_province(out["province"])
    out["postcode"] = re.sub(r"\.0$", "", out["postcode"])
    out["fleetcard"] = to_bool(d.get("fleetcard"))
    for key in ("latitude", "longitude"):
        try:
            value = str(d.get(key) or "").strip()
            out[key] = float(value) if value else None
        except (TypeError, ValueError):
            out[key] = None
    return out


def missing_list(r):
    m = []
    if not r["address"]: m.append("ที่อยู่")
    if not r["subdistrict"]: m.append("ตำบล")
    if not r["district"]: m.append("อำเภอ")
    if not r["province"]: m.append("จังหวัด")
    if not r["postcode"]: m.append("ไปรษณีย์")
    if r["phone"] in ("", "-"): m.append("เบอร์โทร")
    return m


def upsert(db, rec, merge=False):
    """เพิ่ม/อัปเดตตามรหัส  merge=True: ช่องที่ว่างจะไม่ทับค่าเดิม"""
    old = db.execute("SELECT * FROM stations WHERE code=?", (rec["code"],)).fetchone()
    if old:
        if merge:
            rec = {f: (rec[f] if rec[f] not in ("", None) else old[f]) for f in FIELDS}
            rec["fleetcard"] = max(int(rec["fleetcard"] or 0), int(old["fleetcard"] or 0))
        sets = ",".join(f"{f}=?" for f in FIELDS if f != "code")
        db.execute(f"UPDATE stations SET {sets}, updated_at=CURRENT_TIMESTAMP WHERE code=?",
                   [rec[f] for f in FIELDS if f != "code"] + [rec["code"]])
        return "updated"
    db.execute(f"INSERT INTO stations({','.join(FIELDS)}) VALUES({','.join('?'*len(FIELDS))})",
               [rec[f] for f in FIELDS])
    return "added"


def find_header(rows):
    """หาแถวหัวตารางข้อมูลปั๊ม -> (index, {col_index: field}) หรือ (None, {})"""
    for i, row in enumerate(rows[:30]):
        texts = [str(c or "").strip().lower() for c in row]
        if any(h in t for t in texts for h in SKIP_HINTS):
            return None, {}  # ชีตรายการเติมก๊าซ/ทะเบียนรถ -> ข้าม
        cand = {}
        for j, t in enumerate(texts):
            if not t:
                continue
            for key, field in HEADER_MAP:
                if t.startswith(key) and field not in cand.values():
                    cand[j] = field
                    break
        if "code" in cand.values() and "name" in cand.values():
            return i, cand
    return None, {}


def read_sheet(file_storage):
    """อ่านไฟล์ xlsx/csv ทุกชีต -> (records, report)"""
    name = (file_storage.filename or "").lower()
    if name.endswith(".csv"):
        import csv
        text = file_storage.read().decode("utf-8-sig", errors="replace")
        sheets = [(os.path.splitext(os.path.basename(file_storage.filename))[0],
                   list(csv.reader(io.StringIO(text))))]
    else:
        wb = load_workbook(file_storage, data_only=True, read_only=True)
        sheets = [(ws.title, [list(r) for r in ws.iter_rows(values_only=True)])
                  for ws in wb.worksheets]
    result, report = [], []
    for title, rows in sheets:
        hdr_i, mapping = find_header(rows)
        if hdr_i is None:
            report.append({"sheet": title, "rows": 0, "status": "ข้าม (ไม่ใช่ตารางข้อมูลปั๊ม)"})
            continue
        n = 0
        for row in rows[hdr_i + 1:]:
            d = {f: (row[j] if j < len(row) else "") for j, f in mapping.items()}
            if not str(d.get("code") or "").strip() and not str(d.get("name") or "").strip():
                continue
            d["sheet"] = title
            result.append(d); n += 1
        report.append({"sheet": title, "rows": n, "status": "นำเข้า"})
    if not result:
        raise ValueError("ไม่พบตารางข้อมูลปั๊มในทุกชีต (ต้องมีคอลัมน์ 'รหัส' และ 'ชื่อปั๊ม-สาขา')")
    return result, report


def build_where(a):
    where, args = [], []
    q = a.get("q", "").strip()
    if q:
        where.append("(code LIKE ? OR name LIKE ? OR address LIKE ? OR district LIKE ? "
                     "OR subdistrict LIKE ? OR phone LIKE ? OR postcode LIKE ?)")
        args += [f"%{q}%"] * 7
    if a.get("province"):
        where.append("province=?"); args.append(a["province"])
    if a.get("sheet"):
        where.append("sheet=?"); args.append(a["sheet"])
    if a.get("fleet") in ("1", "0"):
        where.append("fleetcard=?"); args.append(int(a["fleet"]))
    if a.get("missing"):
        where.append("(address='' OR subdistrict='' OR district='' OR province='' "
                     "OR postcode='' OR phone IN ('','-'))")
    return (("WHERE " + " AND ".join(where)) if where else ""), args


def donut_css(items, total):
    if not total:
        return "#e5e7eb"
    acc, parts = 0.0, []
    for color, n in items:
        start = acc
        acc += 100 * n / total
        parts.append(f"{color} {start:.2f}% {acc:.2f}%")
    return "conic-gradient(" + ",".join(parts) + ")"


# ----------------------------------------------------------------------------
# Dashboard
# ----------------------------------------------------------------------------
@app.route("/")
def dashboard():
    db = get_db()
    all_rows = [dict(r) for r in db.execute("SELECT * FROM stations")]
    f_sheet, f_prov = request.args.get("sheet", ""), request.args.get("province", "")
    rows = [r for r in all_rows
            if (not f_sheet or r["sheet"] == f_sheet) and (not f_prov or r["province"] == f_prov)]
    total = len(rows)
    pct = lambda n, d=None: round(100 * n / (d or total), 1) if (d or total) else 0

    fleet = sum(r["fleetcard"] for r in rows)
    complete = [r for r in rows if not missing_list(r)]
    has_addr = sum(1 for r in rows if r["address"])
    has_phone = sum(1 for r in rows if r["phone"] not in ("", "-"))

    prov = defaultdict(lambda: {"n": 0, "fleet": 0, "miss": 0})
    dist = Counter()
    drill = defaultdict(lambda: defaultdict(lambda: {"n": 0, "fleet": 0}))
    region = defaultdict(lambda: {"n": 0, "fleet": 0})
    sh = defaultdict(lambda: {"n": 0, "fleet": 0, "miss": 0, "prov": set()})
    credit = Counter()
    for r in rows:
        p = r["province"] or "(ไม่ระบุจังหวัด)"
        prov[p]["n"] += 1
        prov[p]["fleet"] += r["fleetcard"]
        prov[p]["miss"] += 1 if missing_list(r) else 0
        d = r["district"] or "(ไม่ระบุอำเภอ/เขต)"
        dist[f"{d} · {p}"] += 1
        drill[p][d]["n"] += 1
        drill[p][d]["fleet"] += r["fleetcard"]
        rg = PROV2REGION.get(r["province"], "ไม่ระบุ/อื่นๆ")
        region[rg]["n"] += 1
        region[rg]["fleet"] += r["fleetcard"]
        sk = r["sheet"] or "(ไม่ระบุชีต)"
        sh[sk]["n"] += 1; sh[sk]["fleet"] += r["fleetcard"]
        sh[sk]["miss"] += 1 if missing_list(r) else 0
        if r["province"]:
            sh[sk]["prov"].add(r["province"])
        if r["credit"]:
            credit[r["credit"]] += 1

    prov_rows = sorted(({"name": k, **v, "pct": pct(v["n"]),
                         "region": PROV2REGION.get(k, "")} for k, v in prov.items()),
                       key=lambda x: (-x["n"], x["name"]))
    region_rows = sorted(({"name": k, **v, "pct": pct(v["n"])} for k, v in region.items()),
                         key=lambda x: -x["n"])
    for i, rr in enumerate(region_rows):
        rr["color"] = PALETTE[i % len(PALETTE)]
    region_donut = donut_css([(x["color"], x["n"]) for x in region_rows], total)
    sheet_rows = sorted(({"name": k, "n": v["n"], "fleet": v["fleet"], "miss": v["miss"],
                          "nprov": len(v["prov"]), "pct": pct(v["n"])} for k, v in sh.items()),
                        key=lambda x: -x["n"])
    drill_list = [(p["name"], p["n"],
                   sorted(({"name": d, **v} for d, v in drill[p["name"]].items()),
                          key=lambda x: -x["n"])) for p in prov_rows]
    completeness = [
        ("ที่อยู่", has_addr), ("ตำบล/แขวง", sum(1 for r in rows if r["subdistrict"])),
        ("อำเภอ/เขต", sum(1 for r in rows if r["district"])),
        ("จังหวัด", sum(1 for r in rows if r["province"])),
        ("รหัสไปรษณีย์", sum(1 for r in rows if r["postcode"])), ("เบอร์โทร", has_phone),
    ]
    incomplete = [dict(r, missing=missing_list(r)) for r in rows if missing_list(r)]
    incomplete.sort(key=lambda r: (-len(r["missing"]), r["code"]))
    miss_counter = Counter(m for r in incomplete for m in r["missing"])
    bad_post = [r for r in rows if r["postcode"] and not re.fullmatch(r"\d{5}", r["postcode"])]
    recent = sorted(rows, key=lambda r: (r["updated_at"] or "", r["id"]), reverse=True)[:6]

    return render_template_string(
        TPL["dashboard"], total=total, fleet=fleet, fleet_pct=pct(fleet), nofleet=total - fleet,
        complete=len(complete), complete_pct=pct(len(complete)), has_addr=has_addr,
        has_phone=has_phone, n_prov=len([p for p in prov if not p.startswith("(")]),
        n_dist=len({k for k in dist if "(ไม่ระบุอำเภอ" not in k}),
        n_sheet=len([s for s in sh if not s.startswith("(")]),
        prov_rows=prov_rows, top_prov=prov_rows[:15], region_rows=region_rows,
        region_donut=region_donut, sheet_rows=sheet_rows, drill_list=drill_list,
        top_dist=dist.most_common(10), completeness=completeness, pct=pct,
        incomplete=incomplete[:15], n_incomplete=len(incomplete),
        miss_counter=miss_counter.most_common(), bad_post=bad_post, credit=credit.most_common(),
        recent=recent, now=datetime.now().strftime("%d/%m/%Y %H:%M"),
        sheets=sorted({r["sheet"] for r in all_rows if r["sheet"]}),
        provinces=sorted({r["province"] for r in all_rows if r["province"]}),
        f_sheet=f_sheet, f_prov=f_prov, n_all=len(all_rows), active="dash")


# ----------------------------------------------------------------------------
# รายการ / CRUD
# ----------------------------------------------------------------------------
@app.route("/stations")
def stations():
    a = request.args
    page = max(to_int(a.get("page"), 1), 1)
    per = to_int(a.get("per"), 25)
    per = per if per in (25, 50, 100, 200) else 25
    sort = a.get("sort", "code") if a.get("sort", "code") in SORTS else "code"
    direction = "DESC" if a.get("dir") == "desc" else "ASC"
    w, args = build_where(a)
    db = get_db()
    count = db.execute(f"SELECT COUNT(*) FROM stations {w}", args).fetchone()[0]
    rows = db.execute(
        f"SELECT * FROM stations {w} ORDER BY {SORTS[sort]} {direction}, code LIMIT ? OFFSET ?",
        args + [per, (page - 1) * per]).fetchall()
    provinces = [r[0] for r in db.execute(
        "SELECT DISTINCT province FROM stations WHERE province<>'' ORDER BY province")]
    sheets = [r[0] for r in db.execute(
        "SELECT DISTINCT sheet FROM stations WHERE sheet<>'' ORDER BY sheet")]
    pages = max((count + per - 1) // per, 1)
    base_qs = {k: v for k, v in a.items() if k != "page" and v}

    def sort_url(col):
        nd = "desc" if (sort == col and direction == "ASC") else "asc"
        return url_for("stations", **{**base_qs, "sort": col, "dir": nd})

    arrow = lambda col: (" ▲" if direction == "ASC" else " ▼") if sort == col else ""
    return render_template_string(
        TPL["list"], rows=rows, count=count, page=page, pages=pages, per=per,
        provinces=provinces, sheets=sheets, q=a.get("q", ""), province=a.get("province", ""),
        sheet=a.get("sheet", ""), fleet=a.get("fleet", ""), only_missing=a.get("missing", ""),
        qs=base_qs, sort=sort, dir=direction.lower(), sort_url=sort_url, arrow=arrow,
        active="list")


@app.route("/stations/map")
def stations_map():
    rows = [dict(r) for r in get_db().execute(
        "SELECT * FROM stations WHERE latitude IS NOT NULL AND longitude IS NOT NULL "
        "AND latitude BETWEEN -90 AND 90 AND longitude BETWEEN -180 AND 180 ORDER BY name")]
    all_count = get_db().execute("SELECT COUNT(*) FROM stations").fetchone()[0]
    return render_template_string(TPL["map"], rows=rows, all_count=all_count, active="map")


def form_ctx():
    db = get_db()
    return dict(
        all_provinces=sorted(set(ALL_PROVINCES) | {r[0] for r in db.execute(
            "SELECT DISTINCT province FROM stations WHERE province<>''")}),
        districts=[r[0] for r in db.execute(
            "SELECT DISTINCT district FROM stations WHERE district<>'' ORDER BY district")],
        sheets=[r[0] for r in db.execute(
            "SELECT DISTINCT sheet FROM stations WHERE sheet<>'' ORDER BY sheet")])


def form_data():
    d = {f: request.form.get(f, "") for f in FIELDS}
    d["fleetcard"] = "1" if request.form.get("fleetcard") else "0"
    return clean_record(d)


@app.route("/stations/new", methods=["GET", "POST"])
def station_new():
    if request.method == "POST":
        rec = form_data()
        db = get_db()
        if not rec["code"] or not rec["name"]:
            flash("กรุณากรอก รหัส และ ชื่อปั๊ม-สาขา", "err")
        elif db.execute("SELECT 1 FROM stations WHERE code=?", (rec["code"],)).fetchone():
            flash(f"รหัส {rec['code']} มีอยู่แล้ว", "err")
        else:
            upsert(db, rec); db.commit()
            flash("เพิ่มข้อมูลเรียบร้อย", "ok")
            return redirect(url_for("stations"))
        return render_template_string(TPL["form"], s=rec, mode="new", active="list", **form_ctx())
    empty = {f: "" for f in FIELDS}
    empty["fleetcard"] = 0
    return render_template_string(TPL["form"], s=empty, mode="new", active="list", **form_ctx())


@app.route("/stations/<int:sid>/edit", methods=["GET", "POST"])
def station_edit(sid):
    db = get_db()
    s = db.execute("SELECT * FROM stations WHERE id=?", (sid,)).fetchone()
    if not s:
        flash("ไม่พบข้อมูล", "err"); return redirect(url_for("stations"))
    if request.method == "POST":
        rec = form_data()
        dup = db.execute("SELECT 1 FROM stations WHERE code=? AND id<>?", (rec["code"], sid)).fetchone()
        if dup or not rec["name"] or not rec["code"]:
            flash("รหัสซ้ำ หรือไม่ได้กรอกรหัส/ชื่อ", "err")
            return render_template_string(TPL["form"], s=rec, mode="edit", sid=sid,
                                          active="list", **form_ctx())
        sets = ",".join(f"{f}=?" for f in FIELDS)
        db.execute(f"UPDATE stations SET {sets}, updated_at=CURRENT_TIMESTAMP WHERE id=?",
                   [rec[f] for f in FIELDS] + [sid])
        db.commit(); flash("บันทึกการแก้ไขแล้ว", "ok")
        return redirect(url_for("stations"))
    return render_template_string(TPL["form"], s=dict(s), mode="edit", sid=sid,
                                  active="list", **form_ctx())


@app.route("/stations/<int:sid>/delete", methods=["POST"])
def station_delete(sid):
    db = get_db()
    db.execute("DELETE FROM stations WHERE id=?", (sid,)); db.commit()
    flash("ลบข้อมูลแล้ว", "ok")
    return redirect(request.referrer or url_for("stations"))


@app.route("/stations/<int:sid>/toggle-fleet", methods=["POST"])
def toggle_fleet(sid):
    db = get_db()
    db.execute("UPDATE stations SET fleetcard=1-fleetcard, updated_at=CURRENT_TIMESTAMP WHERE id=?", (sid,))
    db.commit()
    return redirect(request.referrer or url_for("stations"))


@app.route("/stations/bulk", methods=["POST"])
def stations_bulk():
    ids = [int(i) for i in request.form.getlist("ids") if i.isdigit()]
    action = request.form.get("action", "")
    if not ids:
        flash("ยังไม่ได้เลือกรายการ", "err")
        return redirect(request.referrer or url_for("stations"))
    db = get_db()
    ph = ",".join("?" * len(ids))
    if action == "delete":
        db.execute(f"DELETE FROM stations WHERE id IN ({ph})", ids)
        flash(f"ลบ {len(ids)} รายการแล้ว", "ok")
    elif action in ("fleet_on", "fleet_off"):
        db.execute(f"UPDATE stations SET fleetcard=?, updated_at=CURRENT_TIMESTAMP WHERE id IN ({ph})",
                   [1 if action == "fleet_on" else 0] + ids)
        flash(f"อัปเดตฟลีทการ์ด {len(ids)} รายการแล้ว", "ok")
    elif action == "set_sheet":
        name = request.form.get("sheet_name", "").strip()
        db.execute(f"UPDATE stations SET sheet=?, updated_at=CURRENT_TIMESTAMP WHERE id IN ({ph})",
                   [name] + ids)
        flash(f"ย้าย {len(ids)} รายการไปกลุ่ม '{name or '(ว่าง)'}' แล้ว", "ok")
    db.commit()
    return redirect(request.referrer or url_for("stations"))


# ----------------------------------------------------------------------------
# นำเข้า / ส่งออก / แม่แบบ
# ----------------------------------------------------------------------------
@app.route("/import", methods=["GET", "POST"])
def import_excel():
    report = None
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename:
            flash("กรุณาเลือกไฟล์", "err")
        else:
            try:
                records, report = read_sheet(f)
                db = get_db()
                if request.form.get("replace"):
                    db.execute("DELETE FROM stations")
                cnt, seen, multi = Counter(), {}, set()
                for d in records:
                    rec = clean_record(d)
                    if not rec["code"] or not rec["name"]:
                        cnt["skipped"] += 1
                        continue
                    if rec["code"] in seen and seen[rec["code"]] != rec["sheet"]:
                        multi.add(rec["code"])
                    seen[rec["code"]] = rec["sheet"]
                    cnt[upsert(db, rec, merge=True)] += 1
                db.commit()
                flash(f"นำเข้าสำเร็จ: เพิ่มใหม่ {cnt['added']} / อัปเดต {cnt['updated']} / "
                      f"ข้าม {cnt['skipped']}", "ok")
                if multi:
                    flash(f"พบรหัสเดียวกันในหลายชีต {len(multi)} รายการ — "
                          f"รวมข้อมูลเข้าด้วยกันแล้ว (ช่องว่างไม่ทับข้อมูลเดิม)", "ok")
            except Exception as e:  # noqa
                flash(f"นำเข้าไม่สำเร็จ: {e}", "err")
    return render_template_string(TPL["import"], report=report, active="import")


def style_sheet(ws):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="8EA9DB")
        c.alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDEFGHIJ", (9, 38, 40, 18, 18, 18, 14, 14, 10, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


@app.route("/export")
def export_excel():
    w, args = build_where(request.args)
    rows = get_db().execute(f"SELECT * FROM stations {w} ORDER BY sheet, code", args).fetchall()
    groups = defaultdict(list)
    for r in rows:
        groups[r["sheet"] or "ไม่ระบุชีต"].append(r)
    if not groups:
        groups["ปั๊ม-สาขา"] = []
    wb = Workbook(); wb.remove(wb.active)
    used = set()
    for title, items in groups.items():
        t = re.sub(r'[\\/*?:\[\]]', "-", title)[:31] or "Sheet"
        base, k = t, 2
        while t in used:
            t = f"{base[:28]}_{k}"; k += 1
        used.add(t)
        ws = wb.create_sheet(t)
        ws.append([LABELS[f] for f in EXPORT_FIELDS])
        for r in items:
            ws.append([r["code"], r["name"], r["address"], r["subdistrict"], r["district"],
                       r["province"], r["postcode"], r["phone"], r["credit"],
                       "✓" if r["fleetcard"] else ""])
        style_sheet(ws)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"stations_{datetime.now():%Y%m%d_%H%M}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/template")
def template_excel():
    wb = Workbook(); ws = wb.active; ws.title = "แม่แบบ"
    ws.append([LABELS[f] for f in EXPORT_FIELDS])
    ws.append(["00001", "ตัวอย่าง ปิโตรเลียม", "99 หมู่ที่ 1 ถนนตัวอย่าง", "บางแก้ว", "บางพลี",
               "สมุทรปราการ", "10540", "02-000-0000", "", "✓"])
    style_sheet(ws)
    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="stations_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ----------------------------------------------------------------------------
# Templates
# ----------------------------------------------------------------------------
SHELL = r"""<style>
header{position:fixed;inset:0 auto 0 0;width:210px;flex-direction:column;flex-wrap:nowrap;align-items:stretch;padding:14px 10px;gap:14px;overflow:auto;z-index:20}
header nav{flex-direction:column}header nav a{transition:.15s}header nav a:hover{transform:translateX(3px)}
body{padding:0 0 30px 210px}main{max-width:none;animation:open .28s ease-out}@keyframes open{from{opacity:0;transform:scale(.985)}}
.card{border:1px solid var(--line);border-radius:10px;box-shadow:none}.btn{transition:.12s}.btn:hover{filter:brightness(1.08)}.btn:active{transform:scale(.95)}
#sbar{position:fixed;left:210px;right:0;bottom:0;height:28px;background:var(--nav);color:#cbd5f5;font-size:12px;display:flex;justify-content:space-between;padding:5px 14px;z-index:20}
#ctx{position:fixed;display:none;min-width:200px;background:var(--card);border:1px solid var(--line);border-radius:10px;box-shadow:0 10px 30px #0005;padding:5px;z-index:2000;animation:open .12s}
#ctx button{display:block;width:100%;text-align:left;border:0;background:none;color:var(--ink);font:inherit;padding:7px 12px;border-radius:6px;cursor:pointer}#ctx button:hover,#ctx button:focus{background:var(--pri);color:#fff}
tr.picked td{background:var(--soft)!important}
@media(max-width:800px){header{position:static;width:auto}header nav{flex-direction:row}body{padding-left:0}#sbar{left:0}}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
@media print{ #sbar,#ctx{display:none}body{padding:0}}
</style><div id="ctx" role="menu"></div><div id="sbar"><span>คลิกขวาเพื่อเปิดเมนู (กด Shift ค้าง = เมนูของเบราว์เซอร์)</span><span id="clock"></span></div>
<script>(()=>{const M=document.getElementById('ctx'),tick=()=>document.getElementById('clock').textContent=new Date().toLocaleString('th-TH');tick();setInterval(tick,1000);
const hide=()=>{M.style.display='none';document.querySelectorAll('.picked').forEach(r=>r.classList.remove('picked'))};
window.showMenu=(x,y,items)=>{M.innerHTML='';items.forEach(([t,f])=>{const b=document.createElement('button');b.type='button';b.textContent=t;b.onclick=()=>{hide();f()};M.appendChild(b)});
 M.style.display='block';M.style.left=Math.min(x,innerWidth-M.offsetWidth-8)+'px';M.style.top=Math.min(y,innerHeight-M.offsetHeight-8)+'px'};
const copy=t=>navigator.clipboard?navigator.clipboard.writeText(t):prompt('คัดลอกข้อความ',t);
document.addEventListener('contextmenu',e=>{if(e.defaultPrevented||e.shiftKey||e.target.closest('input,select,textarea,.leaflet-container'))return;e.preventDefault();hide();
 const tr=e.target.closest('tbody tr'),td=e.target.closest('td'),it=[];
 if(tr){tr.classList.add('picked');tr.querySelectorAll('a.btn,button').forEach(b=>{const t=b.classList.contains('fleet')?'สลับเครื่องหมาย ✓':b.textContent.trim();it.push([t,()=>b.click()])});
  const c=tr.querySelector('.rowchk');if(c)it.push(['เลือก / ยกเลิกเลือกแถว',()=>c.click()]);
  if(td)it.push(['คัดลอกช่องนี้',()=>copy(td.innerText.trim())]);it.push(['คัดลอกทั้งแถว',()=>copy([...tr.cells].map(x=>x.innerText.trim()).join('\t'))])}
 it.push(['＋ ลงบิลหลายใบ',()=>location.href='/fuel/batch'],['รายการเติมก๊าซ',()=>location.href='/fuel/'],['สรุปยอดเติม',()=>location.href='/fuel/summary'],['รีเฟรช',()=>location.reload()]);
 showMenu(e.clientX,e.clientY,it)});
document.addEventListener('click',e=>{if(!M.contains(e.target))hide()});document.addEventListener('keydown',e=>{if(e.key==='Escape')hide()});addEventListener('scroll',hide,true)})();</script>"""

BASE = """<!doctype html><html lang="th"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>ระบบจัดการปั๊ม-สาขา</title>
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>⛽</text></svg>">
<style>
:root{--bg:#f4f6fb;--card:#fff;--ink:#1f2937;--mut:#6b7280;--pri:#2f5bd6;--ok:#16a34a;--warn:#d97706;--bad:#dc2626;--line:#e5e7eb;--track:#eef1f8;--soft:#e8ecf8;--softink:#243b88;--th:#e3eaf8;--hover:#f6f8ff;--nav:#1e2a4a}
@media(prefers-color-scheme:dark){:root{--bg:#0f1420;--card:#182033;--ink:#e5e9f5;--mut:#98a2b8;--pri:#6b8cff;--line:#2a3550;--track:#222c45;--soft:#25305a;--softink:#c7d3ff;--th:#223059;--hover:#1d2742;--nav:#0b1020}}
*{box-sizing:border-box}body{margin:0;font-family:'Sarabun','Noto Sans Thai','Segoe UI',Tahoma,sans-serif;background:var(--bg);color:var(--ink);font-size:15px}
a{color:var(--pri)}header{background:var(--nav);color:#fff;display:flex;align-items:center;gap:24px;padding:0 24px;min-height:56px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}nav{display:flex;gap:4px;flex-wrap:wrap}
nav a{color:#cbd5f5;text-decoration:none;padding:8px 14px;border-radius:8px}nav a.on,nav a:hover{background:#34437a;color:#fff}
main{max-width:1320px;margin:20px auto;padding:0 20px 40px}
.card{background:var(--card);border-radius:14px;padding:18px 20px;box-shadow:0 1px 3px rgba(0,0,0,.08)}
.card h3{margin:0 0 12px;font-size:16px}.grid{display:grid;gap:16px}.g4{grid-template-columns:repeat(4,1fr)}.g2{grid-template-columns:1fr 1fr}
@media(max-width:900px){.g4,.g2{grid-template-columns:1fr 1fr}}@media(max-width:600px){.g4,.g2{grid-template-columns:1fr}main{padding:0 10px 30px}}
.kpi .v{font-size:32px;font-weight:700;line-height:1.2}.kpi .l{color:var(--mut);font-size:13px}.kpi .s{font-size:13px;margin-top:4px;color:var(--mut)}
table{border-collapse:collapse;width:100%}th,td{padding:8px 10px;text-align:left;border-bottom:1px solid var(--line);vertical-align:top}
th{background:var(--th);font-weight:600;white-space:nowrap}th a{color:inherit;text-decoration:none}tbody tr:hover td{background:var(--hover)}
tfoot td{font-weight:700;background:var(--th)}.num{text-align:right;font-variant-numeric:tabular-nums}
table.sortable th{cursor:pointer;user-select:none}table.sortable th:hover{filter:brightness(.95)}
.bar{display:flex;align-items:center;gap:8px;margin:5px 0;font-size:14px}.bar .n{width:170px;flex:none;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.bar .t{flex:1;background:var(--track);border-radius:6px;height:16px;overflow:hidden}.bar .t i{display:flex;height:100%;background:var(--pri);border-radius:6px;overflow:hidden}
.bar .t i b{display:block;height:100%;background:var(--ok)}
.bar .c{width:92px;text-align:right;font-variant-numeric:tabular-nums;color:var(--mut)}
.donut{width:150px;height:150px;border-radius:50%;position:relative;flex:none}.donut:after{content:'';position:absolute;inset:28px;background:var(--card);border-radius:50%}
.donut b{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;z-index:1;font-size:22px}
.legend p{margin:6px 0}.legend span.dot{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px}
.tag{display:inline-block;padding:2px 8px;border-radius:99px;font-size:12px;background:#fee2e2;color:#991b1b;margin:1px}.tag.g{background:#dcfce7;color:#166534}.tag.b{background:var(--soft);color:var(--softink)}
.btn{display:inline-block;padding:8px 14px;border-radius:8px;border:0;background:var(--pri);color:#fff;text-decoration:none;cursor:pointer;font:inherit}
.btn.sec{background:var(--soft);color:var(--softink)}.btn.red{background:#fee2e2;color:#991b1b}.btn.sm{padding:4px 9px;font-size:13px}
input,select{font:inherit;padding:8px 10px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)}
.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;align-items:center}
.flash{padding:10px 14px;border-radius:10px;margin-bottom:14px}.flash.ok{background:#dcfce7;color:#166534}.flash.err{background:#fee2e2;color:#991b1b}
.form{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}.form label{display:flex;flex-direction:column;gap:4px;font-size:13px;color:var(--mut)}.form .full{grid-column:1/-1}
@media(max-width:600px){.form{grid-template-columns:1fr}}
.pager{display:flex;gap:6px;margin-top:14px;flex-wrap:wrap;align-items:center}.pager a,.pager span{padding:5px 11px;border-radius:7px;background:var(--soft);text-decoration:none;color:var(--softink)}.pager span.cur{background:var(--pri);color:#fff}.pager span.dots{background:none}
.muted{color:var(--mut)}.fleet{color:var(--ok);font-weight:700;font-size:18px;border:0;background:none;cursor:pointer}
.bulk{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:0 0 10px;padding:8px 10px;background:var(--soft);border-radius:10px}
details{border-bottom:1px solid var(--line);padding:6px 0}summary{cursor:pointer;font-weight:600}summary .tag{margin-left:6px}
.drop{display:block;border:2px dashed var(--pri);border-radius:14px;padding:30px;text-align:center;cursor:pointer;background:var(--hover)}
.drop.hover{background:var(--soft)}.scroll{overflow-x:auto}.empty{padding:30px;text-align:center;color:var(--mut)}
@media print{header,.filters,.btn,.bulk,.pager,.noprint{display:none!important}body{background:#fff;color:#000}.card{box-shadow:none;border:1px solid #ddd;break-inside:avoid}}
</style></head><body>
<header><h1>⛽ ระบบจัดการปั๊ม-สาขา</h1><nav>
<a href="{{url_for('dashboard')}}" class="{{'on' if active=='dash'}}">Dashboard</a>
<a href="{{url_for('stations')}}" class="{{'on' if active=='list'}}">ข้อมูลปั๊ม</a>
<a href="{{url_for('stations_map')}}" class="{{'on' if active=='map'}}">แผนที่ปั๊ม</a>
<a href="{{url_for('fuel.fills')}}" class="{{'on' if active=='fuel'}}">รายการเติมก๊าซ</a>
<a href="{{url_for('fuel.summary')}}" class="{{'on' if active=='fuelsum'}}">สรุปยอดเติม</a>
<a href="{{url_for('fuel.cars')}}" class="{{'on' if active=='cars'}}">รถ/คนขับ</a>
<a href="{{url_for('import_excel')}}" class="{{'on' if active=='import'}}">นำเข้า Excel</a>
<a href="{{url_for('export_excel')}}">ส่งออก Excel</a></nav></header>
<main>{% for cat,msg in get_flashed_messages(with_categories=true) %}<div class="flash {{cat}}">{{msg}}</div>{% endfor %}
{% block body %}{% endblock %}</main>
<script>
document.querySelectorAll('.flash.ok').forEach(f=>setTimeout(()=>f.style.display='none',6000));
const num=s=>{const v=parseFloat(String(s).replace(/[,%()\\s]/g,'').split(/[^\\d.\\-]/)[0]);return isNaN(v)?null:v};
document.querySelectorAll('table.sortable').forEach(t=>{
  t.querySelectorAll('thead th').forEach((th,i)=>{th.addEventListener('click',()=>{
    const dir=th.dataset.dir==='asc'?'desc':'asc';t.querySelectorAll('thead th').forEach(x=>x.dataset.dir='');th.dataset.dir=dir;
    const body=t.tBodies[0],rows=[...body.rows];
    rows.sort((a,b)=>{const x=a.cells[i].textContent.trim(),y=b.cells[i].textContent.trim(),nx=num(x),ny=num(y);
      const r=(nx!==null&&ny!==null)?nx-ny:x.localeCompare(y,'th');return dir==='asc'?r:-r});
    rows.forEach(r=>body.appendChild(r))})})});
document.querySelectorAll('input[data-filter]').forEach(inp=>inp.addEventListener('input',()=>{
  const v=inp.value.toLowerCase();document.querySelectorAll(inp.dataset.filter+' tbody tr').forEach(tr=>tr.style.display=tr.textContent.toLowerCase().includes(v)?'':'none')}));
const sa=document.getElementById('selall');if(sa)sa.addEventListener('change',()=>document.querySelectorAll('.rowchk').forEach(c=>c.checked=sa.checked));
const drop=document.getElementById('drop');if(drop){const fi=drop.querySelector('input');
  ['dragenter','dragover'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.add('hover')}));
  ['dragleave','drop'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.remove('hover')}));
  drop.addEventListener('drop',ev=>{fi.files=ev.dataTransfer.files;show()});fi.addEventListener('change',show);
  function show(){document.getElementById('fname').textContent=fi.files.length?'📄 '+fi.files[0].name:''}}
</script></body></html>"""

BASE = BASE.replace('</body>', SHELL + '</body>')

DASH = """{% extends 'base' %}{% block body %}
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;flex-wrap:wrap;gap:8px">
<h2 style="margin:0">Dashboard สรุปข้อมูลปั๊ม</h2><span class="muted">ข้อมูล ณ {{now}}{% if total!=n_all %} · แสดง {{total}} จาก {{n_all}} รายการ{% endif %}</span></div>

<form class="filters card" method="get" style="padding:12px 16px">
<b>ตัวกรอง:</b>
<select name="sheet" onchange="this.form.submit()"><option value="">ทุกชีต</option>{% for x in sheets %}<option {{'selected' if x==f_sheet}}>{{x}}</option>{% endfor %}</select>
<select name="province" onchange="this.form.submit()"><option value="">ทุกจังหวัด</option>{% for x in provinces %}<option {{'selected' if x==f_prov}}>{{x}}</option>{% endfor %}</select>
{% if f_sheet or f_prov %}<a class="btn sec" href="{{url_for('dashboard')}}">ล้างตัวกรอง</a>{% endif %}
<span style="flex:1"></span>
<a class="btn sec" href="{{url_for('export_excel',sheet=f_sheet,province=f_prov)}}">⬇ ส่งออก Excel (ตามตัวกรอง)</a>
<button type="button" class="btn sec" onclick="window.print()">🖨 พิมพ์ / PDF</button></form>

{% if total==0 %}<div class="card empty" style="margin-top:16px">ไม่มีข้อมูลตามเงื่อนไขนี้ — <a href="{{url_for('import_excel')}}">นำเข้าข้อมูลจาก Excel</a></div>{% else %}
<div class="grid g4" style="margin-top:16px">
 <div class="card kpi"><div class="l">ปั๊ม/สาขาทั้งหมด</div><div class="v">{{total}}</div><div class="s">{{n_prov}} จังหวัด · {{n_dist}} อำเภอ/เขต</div></div>
 <div class="card kpi"><div class="l">มีฟลีทการ์ด</div><div class="v" style="color:var(--ok)">{{fleet}}</div><div class="s">{{fleet_pct}}% ของทั้งหมด · ไม่มี {{nofleet}}</div></div>
 <div class="card kpi"><div class="l">ข้อมูลครบถ้วน</div><div class="v" style="color:var(--pri)">{{complete}}</div><div class="s">{{complete_pct}}% ของทั้งหมด</div></div>
 <div class="card kpi"><div class="l">ข้อมูลที่ต้องแก้ไข</div><div class="v" style="color:var(--warn)">{{n_incomplete}}</div><div class="s"><a href="{{url_for('stations',missing=1,sheet=f_sheet,province=f_prov)}}">ดูรายการ →</a></div></div>
 <div class="card kpi"><div class="l">มีที่อยู่</div><div class="v">{{has_addr}}</div><div class="s">{{pct(has_addr)}}% · ไม่มี {{total-has_addr}}</div></div>
 <div class="card kpi"><div class="l">มีเบอร์โทรจริง</div><div class="v">{{has_phone}}</div><div class="s">{{pct(has_phone)}}% · ไม่มี {{total-has_phone}}</div></div>
 <div class="card kpi"><div class="l">จำนวนชีตในไฟล์</div><div class="v">{{n_sheet}}</div><div class="s">กลุ่มข้อมูลที่นำเข้า</div></div>
 <div class="card kpi"><div class="l">ปั๊มต่อจังหวัด (เฉลี่ย)</div><div class="v">{{ (total/n_prov)|round(1) if n_prov else 0 }}</div><div class="s">{{n_prov}} จังหวัดที่มีปั๊ม</div></div>
</div>

<div class="grid g2" style="margin-top:16px">
 <div class="card"><h3>ฟลีทการ์ด</h3>
  <div style="display:flex;gap:24px;align-items:center;flex-wrap:wrap">
   <div class="donut" style="background:conic-gradient(var(--ok) 0 {{fleet_pct}}%,#cbd5e1 {{fleet_pct}}% 100%)"><b>{{fleet_pct}}%</b></div>
   <div class="legend"><p><span class="dot" style="background:var(--ok)"></span>มีฟลีทการ์ด <b>{{fleet}}</b></p><p><span class="dot" style="background:#cbd5e1"></span>ไม่มี <b>{{nofleet}}</b></p>
   {% if credit %}<p class="muted">เครดิต: {% for n,c in credit %}<span class="tag b">{{n}} {{c}}</span>{% endfor %}</p>{% endif %}</div></div></div>
 <div class="card"><h3>ความครบถ้วนของข้อมูลแต่ละช่อง</h3>
  {% for n,c in completeness %}<div class="bar" title="{{n}}: {{c}} จาก {{total}}"><div class="n">{{n}}</div><div class="t"><i style="width:{{pct(c)}}%;background:{{'var(--ok)' if pct(c)>=90 else ('var(--warn)' if pct(c)>=60 else 'var(--bad)')}}"></i></div><div class="c">{{c}} ({{pct(c)}}%)</div></div>{% endfor %}</div>
</div>

<div class="grid g2" style="margin-top:16px">
 <div class="card"><h3>จำนวนปั๊มแยกตามจังหวัด (Top 15)</h3>
  <p class="muted" style="margin:-6px 0 8px;font-size:13px"><span class="dot" style="display:inline-block;width:10px;height:10px;border-radius:3px;background:var(--ok)"></span> มีฟลีทการ์ด &nbsp;<span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:var(--pri)"></span> ไม่มี</p>
  {% set mx = top_prov[0].n if top_prov else 1 %}
  {% for p in top_prov %}<div class="bar" title="{{p.name}}: {{p.n}} แห่ง (ฟลีท {{p.fleet}})"><div class="n">{{p.name}}</div><div class="t"><i style="width:{{100*p.n/mx}}%"><b style="width:{{100*p.fleet/p.n}}%"></b></i></div><div class="c">{{p.n}} ({{p.pct}}%)</div></div>{% endfor %}</div>
 <div class="card"><h3>แยกตามภูมิภาค</h3>
  <div style="display:flex;gap:24px;align-items:center;flex-wrap:wrap">
   <div class="donut" style="background:{{region_donut}}"><b>{{total}}</b></div>
   <div class="legend">{% for p in region_rows %}<p title="ฟลีทการ์ด {{p.fleet}}"><span class="dot" style="background:{{p.color}}"></span>{{p.name}} <b>{{p.n}}</b> <span class="muted">({{p.pct}}%)</span></p>{% endfor %}</div></div>
  <h3 style="margin-top:18px">อำเภอ/เขต ที่มีปั๊มมากที่สุด</h3>
  {% set md = top_dist[0][1] if top_dist else 1 %}
  {% for n,c in top_dist %}<div class="bar"><div class="n" title="{{n}}">{{n}}</div><div class="t"><i style="width:{{100*c/md}}%;background:#8b5cf6"></i></div><div class="c">{{c}}</div></div>{% endfor %}</div>
</div>

{% if sheet_rows|length > 1 or (sheet_rows and sheet_rows[0].name != '(ไม่ระบุชีต)') %}
<div class="card" style="margin-top:16px"><h3>สรุปแยกตามชีตในไฟล์ Excel ({{sheet_rows|length}} ชีต)</h3>
<div class="scroll"><table class="sortable"><thead><tr><th>ชีต</th><th class="num">จำนวนปั๊ม</th><th class="num">สัดส่วน</th><th class="num">จังหวัด</th><th class="num">ฟลีทการ์ด</th><th class="num">ข้อมูลไม่ครบ</th></tr></thead><tbody>
{% for x in sheet_rows %}<tr><td><a href="{{url_for('stations',sheet=x.name if not x.name.startswith('(') else '')}}">{{x.name}}</a></td><td class="num">{{x.n}}</td><td class="num">{{x.pct}}%</td><td class="num">{{x.nprov}}</td><td class="num">{{x.fleet}}</td><td class="num">{% if x.miss %}<span class="tag">{{x.miss}}</span>{% else %}<span class="tag g">0</span>{% endif %}</td></tr>{% endfor %}</tbody>
<tfoot><tr><td>รวม</td><td class="num">{{total}}</td><td class="num">100%</td><td class="num">{{n_prov}}</td><td class="num">{{fleet}}</td><td class="num">{{n_incomplete}}</td></tr></tfoot></table></div></div>{% endif %}

<div class="card" style="margin-top:16px"><div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px"><h3 style="margin:0">สรุปรายจังหวัด (ละเอียด)</h3>
<input type="search" placeholder="ค้นหาจังหวัด..." data-filter="#provtbl" class="noprint"></div>
<div class="scroll" style="margin-top:10px"><table class="sortable" id="provtbl"><thead><tr><th>จังหวัด</th><th>ภูมิภาค</th><th class="num">จำนวนปั๊ม</th><th class="num">สัดส่วน</th><th class="num">มีฟลีทการ์ด</th><th class="num">ไม่มี</th><th class="num">ข้อมูลไม่ครบ</th></tr></thead><tbody>
{% for p in prov_rows %}<tr><td><a href="{{url_for('stations',province=p.name if not p.name.startswith('(') else '',sheet=f_sheet)}}">{{p.name}}</a></td><td class="muted">{{p.region}}</td>
<td class="num">{{p.n}}</td><td class="num">{{p.pct}}%</td><td class="num">{{p.fleet}}</td><td class="num">{{p.n-p.fleet}}</td><td class="num">{% if p.miss %}<span class="tag">{{p.miss}}</span>{% else %}<span class="tag g">0</span>{% endif %}</td></tr>{% endfor %}</tbody>
<tfoot><tr><td>รวม</td><td></td><td class="num">{{total}}</td><td class="num">100%</td><td class="num">{{fleet}}</td><td class="num">{{nofleet}}</td><td class="num">{{n_incomplete}}</td></tr></tfoot></table></div></div>

<div class="card" style="margin-top:16px"><h3>เจาะลึกอำเภอ/เขต รายจังหวัด <span class="muted" style="font-size:13px;font-weight:400">(คลิกที่จังหวัดเพื่อขยาย)</span></h3>
{% for pname,pn,ds in drill_list %}<details><summary>{{pname}} <span class="tag b">{{pn}} แห่ง</span><span class="tag b">{{ds|length}} อำเภอ/เขต</span></summary>
<table style="margin:8px 0"><thead><tr><th>อำเภอ/เขต</th><th class="num">จำนวนปั๊ม</th><th class="num">มีฟลีทการ์ด</th></tr></thead><tbody>
{% for d in ds %}<tr><td>{{d.name}}</td><td class="num">{{d.n}}</td><td class="num">{{d.fleet}}</td></tr>{% endfor %}</tbody></table></details>{% endfor %}</div>

<div class="grid g2" style="margin-top:16px">
 <div class="card"><h3>ข้อมูลที่ต้องแก้ไข ({{n_incomplete}} แห่ง)</h3>
  <p class="muted">ขาดบ่อย: {% for m,c in miss_counter %}<span class="tag">{{m}} {{c}}</span>{% endfor %}</p>
  <div class="scroll"><table><thead><tr><th>รหัส</th><th>ชื่อ</th><th>ขาด</th><th class="noprint"></th></tr></thead><tbody>
  {% for r in incomplete %}<tr><td>{{r.code}}</td><td>{{r.name}}</td><td>{% for m in r.missing %}<span class="tag">{{m}}</span>{% endfor %}</td><td class="noprint"><a class="btn sm sec" href="{{url_for('station_edit',sid=r.id)}}">แก้ไข</a></td></tr>{% else %}<tr><td colspan="4">ข้อมูลครบทุกรายการ 🎉</td></tr>{% endfor %}</tbody></table></div>
  {% if n_incomplete>15 %}<p><a href="{{url_for('stations',missing=1,sheet=f_sheet,province=f_prov)}}">ดูทั้งหมด {{n_incomplete}} รายการ →</a></p>{% endif %}
  {% if bad_post %}<p class="muted">⚠ รหัสไปรษณีย์ผิดรูปแบบ: {% for r in bad_post %}<a href="{{url_for('station_edit',sid=r.id)}}">{{r.code}} ({{r.postcode}})</a> {% endfor %}</p>{% endif %}</div>
 <div class="card"><h3>แก้ไขล่าสุด</h3>
  <table><thead><tr><th>รหัส</th><th>ชื่อ</th><th>จังหวัด</th><th>เวลา</th></tr></thead><tbody>{% for r in recent %}<tr><td>{{r.code}}</td><td>{{r.name}}</td><td>{{r.province}}</td><td class="muted">{{r.updated_at}}</td></tr>{% endfor %}</tbody></table></div>
</div>{% endif %}{% endblock %}"""

LIST = """{% extends 'base' %}{% block body %}
{% macro c(v) %}{% if v %}{{v}}{% else %}<span class="tag">ว่าง</span>{% endif %}{% endmacro %}
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;flex-wrap:wrap;gap:8px"><h2 style="margin:0">ข้อมูลปั๊ม-สาขา <span class="muted" style="font-size:15px">({{count}} รายการ)</span></h2>
<div><a class="btn sec" href="{{url_for('stations_map')}}">🗺 แผนที่ปั๊ม</a> <a class="btn sec" href="{{url_for('export_excel',**qs)}}">⬇ ส่งออก (ตามตัวกรอง)</a> <a class="btn" href="{{url_for('station_new')}}">+ เพิ่มปั๊ม</a></div></div>
<div class="card"><form class="filters" method="get">
<input type="search" name="q" value="{{q}}" placeholder="ค้นหา รหัส / ชื่อ / ที่อยู่ / เบอร์ / ไปรษณีย์" style="min-width:260px">
<select name="province"><option value="">ทุกจังหวัด</option>{% for p in provinces %}<option {{'selected' if p==province}}>{{p}}</option>{% endfor %}</select>
{% if sheets %}<select name="sheet"><option value="">ทุกชีต</option>{% for x in sheets %}<option {{'selected' if x==sheet}}>{{x}}</option>{% endfor %}</select>{% endif %}
<select name="fleet"><option value="">ฟลีทการ์ด: ทั้งหมด</option><option value="1" {{'selected' if fleet=='1'}}>มี</option><option value="0" {{'selected' if fleet=='0'}}>ไม่มี</option></select>
<select name="per">{% for n in (25,50,100,200) %}<option value="{{n}}" {{'selected' if n==per}}>{{n}} แถว/หน้า</option>{% endfor %}</select>
<label><input type="checkbox" name="missing" value="1" {{'checked' if only_missing}}> เฉพาะข้อมูลไม่ครบ</label>
<input type="hidden" name="sort" value="{{sort}}"><input type="hidden" name="dir" value="{{dir}}">
<button class="btn">ค้นหา</button><a class="btn sec" href="{{url_for('stations')}}">ล้างตัวกรอง</a></form>

<form id="bulk" method="post" action="{{url_for('stations_bulk')}}"></form>
<div class="bulk noprint"><b>ที่เลือก:</b>
<button class="btn sm sec" form="bulk" name="action" value="fleet_on">✓ ตั้งเป็นมีฟลีทการ์ด</button>
<button class="btn sm sec" form="bulk" name="action" value="fleet_off">– ยกเลิกฟลีทการ์ด</button>
<input form="bulk" name="sheet_name" placeholder="ชื่อกลุ่ม/ชีต" list="sheetlist" style="padding:4px 8px">
<datalist id="sheetlist">{% for x in sheets %}<option value="{{x}}">{% endfor %}</datalist>
<button class="btn sm sec" form="bulk" name="action" value="set_sheet">ย้ายกลุ่ม</button>
<button class="btn sm red" form="bulk" name="action" value="delete" onclick="return confirm('ลบรายการที่เลือกทั้งหมด?')">ลบ</button></div>

<div class="scroll"><table><thead><tr><th><input type="checkbox" id="selall" title="เลือกทั้งหมดในหน้านี้"></th>
<th><a href="{{sort_url('code')}}">รหัส{{arrow('code')}}</a></th><th><a href="{{sort_url('name')}}">ชื่อปั๊ม-สาขา{{arrow('name')}}</a></th><th>ที่อยู่</th><th>ตำบล/แขวง</th>
<th><a href="{{sort_url('district')}}">อำเภอ/เขต{{arrow('district')}}</a></th><th><a href="{{sort_url('province')}}">จังหวัด{{arrow('province')}}</a></th>
<th><a href="{{sort_url('postcode')}}">ไปรษณีย์{{arrow('postcode')}}</a></th><th>เบอร์โทร</th><th><a href="{{sort_url('fleet')}}">ฟลีท{{arrow('fleet')}}</a></th>
<th><a href="{{sort_url('sheet')}}">ชีต{{arrow('sheet')}}</a></th><th class="noprint"></th></tr></thead><tbody>
{% for r in rows %}<tr><td><input type="checkbox" class="rowchk" form="bulk" name="ids" value="{{r.id}}"></td>
<td>{{r.code}}</td><td>{{r.name}}</td><td>{{c(r.address)}}</td><td>{{c(r.subdistrict)}}</td><td>{{c(r.district)}}</td><td>{{c(r.province)}}</td><td>{{c(r.postcode)}}</td><td>{{r.phone}}</td>
<td><form method="post" action="{{url_for('toggle_fleet',sid=r.id)}}"><button class="fleet" title="คลิกเพื่อสลับ">{{'✓' if r.fleetcard else '–'}}</button></form></td><td class="muted">{{r.sheet}}</td>
<td style="white-space:nowrap" class="noprint"><a class="btn sm sec" href="{{url_for('station_edit',sid=r.id)}}">แก้ไข</a>
<button type="button" class="btn sm sec" onclick="copyStationText(this)" data-name="{{r.name|e}}" data-code="{{r.code|e}}" data-address="{{[r.address, r.subdistrict and ('ต.' ~ r.subdistrict), r.district and ('อ.' ~ r.district), r.province, r.postcode]|select|join(' ')|e}}" data-phone="{{r.phone|e}}" data-lat="{{r.latitude or ''}}" data-lng="{{r.longitude or ''}}">คัดลอกส่ง LINE</button>
<form method="post" action="{{url_for('station_delete',sid=r.id)}}" style="display:inline" onsubmit="return confirm('ลบ {{r.name}} ?')"><button class="btn sm red">ลบ</button></form></td></tr>
{% else %}<tr><td colspan="12" class="empty">ไม่พบข้อมูล</td></tr>{% endfor %}</tbody></table></div>
<div class="pager">{% for p in range(1,pages+1) %}{% if p==page %}<span class="cur">{{p}}</span>
{% elif p==1 or p==pages or (p-page)|abs<=2 %}<a href="{{url_for('stations',page=p,**qs)}}">{{p}}</a>
{% elif (p-page)|abs==3 %}<span class="dots">…</span>{% endif %}{% endfor %}
<span class="dots muted">หน้า {{page}}/{{pages}}</span></div></div>
<script>
async function copyStationText(b){
 const lat=b.dataset.lat,lng=b.dataset.lng;
 const map=lat&&lng?`https://www.google.com/maps?q=${lat},${lng}`:'ยังไม่ได้ระบุพิกัด';
 const text=`ปั๊ม: ${b.dataset.name}\\nรหัส: ${b.dataset.code}\\nที่อยู่: ${b.dataset.address||'-'}\\nโทร: ${b.dataset.phone||'-'}\\nพิกัด: ${lat&&lng?lat+', '+lng:'-'}\\nแผนที่: ${map}`;
 try{await navigator.clipboard.writeText(text);alert('คัดลอกรายละเอียดแล้ว นำไปวางใน LINE ได้เลย')}
 catch(e){prompt('คัดลอกข้อความนี้ไปส่ง LINE',text)}
}
</script>{% endblock %}"""

FORM = """{% extends 'base' %}{% block body %}
<h2>{{'เพิ่มปั๊มใหม่' if mode=='new' else 'แก้ไขข้อมูลปั๊ม'}}</h2>
<div class="card"><form method="post" class="form">
<label>รหัส *<input name="code" value="{{s.code}}" required></label>
<label>ชื่อปั๊ม-สาขา *<input name="name" value="{{s.name}}" required></label>
<label class="full">ที่อยู่<input name="address" value="{{s.address}}"></label>
<label>ตำบล/แขวง<input name="subdistrict" value="{{s.subdistrict}}"></label>
<label>อำเภอ/เขต<input name="district" value="{{s.district}}" list="dl-dist"></label>
<label>จังหวัด<input name="province" value="{{s.province}}" list="dl-prov"></label>
<label>รหัสไปรษณีย์ (5 หลัก)<input name="postcode" value="{{s.postcode}}" pattern="[0-9]{5}" maxlength="5" inputmode="numeric" title="ตัวเลข 5 หลัก"></label>
<label>เบอร์โทร<input name="phone" value="{{s.phone}}"></label>
<label>ละติจูด<input name="latitude" type="number" step="any" min="-90" max="90" value="{{s.latitude or ''}}" placeholder="เช่น 13.7563"></label>
<label>ลองจิจูด<input name="longitude" type="number" step="any" min="-180" max="180" value="{{s.longitude or ''}}" placeholder="เช่น 100.5018"></label>
<p class="full muted" style="margin:0">พิกัด GPS ใช้รูปแบบละติจูด, ลองจิจูด เช่น 13.7563, 100.5018</p>
<label>เครดิต<input name="credit" value="{{s.credit}}"></label>
<label>ชีต/กลุ่ม<input name="sheet" value="{{s.sheet}}" list="dl-sheet"></label>
<label class="full" style="flex-direction:row;align-items:center;gap:8px;color:var(--ink)"><input type="checkbox" name="fleetcard" {{'checked' if s.fleetcard}}> รับฟลีทการ์ด</label>
<datalist id="dl-prov">{% for p in all_provinces %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="dl-dist">{% for p in districts %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="dl-sheet">{% for p in sheets %}<option value="{{p}}">{% endfor %}</datalist>
<div class="full"><button class="btn">บันทึก</button> <a class="btn sec" href="{{url_for('stations')}}">ยกเลิก</a></div></form></div>{% endblock %}"""

IMPORT = """{% extends 'base' %}{% block body %}
<h2>นำเข้าข้อมูลจาก Excel / CSV</h2>
<div class="card"><p>รองรับไฟล์ <b>.xlsx / .csv</b> — <b>อ่านทุกชีตในไฟล์</b> แล้วเก็บชื่อชีตไว้ในช่อง "ชีต/กลุ่ม" (ใช้กรองและสรุปใน Dashboard)<br>
หัวตารางที่ต้องมี: <b>รหัส, ชื่อปั๊ม-สาขา</b> (ช่องอื่น: ที่อยู่, ตำบล/แขวง, อำเภอ/เขต, จังหวัด, รหัสไปรษณีย์, เบอร์โทร, เครดิต, ฟลีทการ์ด ติ๊ก ✓ = มี)<br>
ระบบหาแถวหัวตารางของแต่ละชีตให้เอง · <b>ชีตรายการเติมก๊าซ/ทะเบียนรถจะถูกข้ามอัตโนมัติ</b> · รหัสซ้ำจะรวมข้อมูลเข้ากับของเดิม (ช่องว่างไม่ทับค่าเดิม) · รหัสตัวเลขจะเติม 0 ให้ครบ 5 หลัก</p>
<p><a class="btn sec" href="{{url_for('template_excel')}}">⬇ ดาวน์โหลดไฟล์แม่แบบ</a></p>
<form method="post" enctype="multipart/form-data">
<label class="drop" id="drop"><input type="file" name="file" accept=".xlsx,.csv" required style="display:none">
<div style="font-size:34px">📥</div><div>ลากไฟล์มาวางที่นี่ หรือคลิกเพื่อเลือกไฟล์</div><div id="fname" style="margin-top:8px;font-weight:600"></div></label>
<div class="filters" style="margin-top:14px"><label><input type="checkbox" name="replace"> ลบข้อมูลเดิมทั้งหมดก่อนนำเข้า</label>
<button class="btn">นำเข้า</button></div></form></div>
{% if report %}<div class="card" style="margin-top:16px"><h3>ผลการอ่านแต่ละชีต</h3><table><thead><tr><th>ชีต</th><th class="num">จำนวนแถว</th><th>สถานะ</th></tr></thead><tbody>
{% for x in report %}<tr><td>{{x.sheet}}</td><td class="num">{{x.rows}}</td><td>{{x.status}}</td></tr>{% endfor %}</tbody></table>
<p><a class="btn" href="{{url_for('dashboard')}}">ไปที่ Dashboard →</a></p></div>{% endif %}{% endblock %}"""


MAP = r"""{% extends 'base' %}{% block body %}
<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap">
<h2 style="margin:0">แผนที่ปั๊มทั้งหมด</h2><span class="muted">มีพิกัด {{rows|length}} / {{all_count}} ปั๊ม</span></div>
<div class="card" style="margin-top:14px"><p class="muted">แตะหมุดเพื่อดูรายละเอียดและคัดลอกข้อความส่งให้คนขับทาง LINE · ปั๊มที่ยังไม่มีพิกัดจะไม่แสดงบนแผนที่</p>
<div id="stationmap" style="height:68vh;min-height:420px;border-radius:12px;z-index:1"></div></div>
<link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
<script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
<script>
const stations={{rows|tojson}},map=L.map('stationmap').setView([13.5,101],6);
L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png',{maxZoom:19,attribution:'&copy; OpenStreetMap'}).addTo(map);
const bounds=[];
function esc(v){return String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
stations.forEach(s=>{const lat=Number(s.latitude),lng=Number(s.longitude);if(!Number.isFinite(lat)||!Number.isFinite(lng))return;
 bounds.push([lat,lng]);const address=[s.address,s.subdistrict&&'ต.'+s.subdistrict,s.district&&'อ.'+s.district,s.province,s.postcode].filter(Boolean).join(' ');
 const gmap=`https://www.google.com/maps?q=${lat},${lng}`;
 const msg=`ปั๊ม: ${s.name}\nรหัส: ${s.code}\nที่อยู่: ${address||'-'}\nโทร: ${s.phone||'-'}\nพิกัด: ${lat}, ${lng}\nแผนที่: ${gmap}`;
 const popup=`<div style="min-width:220px"><b>${esc(s.name)}</b><br>รหัส ${esc(s.code)}<br>${esc(address||'ไม่ระบุที่อยู่')}<br>โทร ${esc(s.phone||'-')}<br><b>พิกัด:</b> ${lat}, ${lng}<br><a href="${gmap}" target="_blank" rel="noopener">เปิด Google Maps</a><br><button type="button" onclick='copyMapStation(${JSON.stringify(msg).replace(/</g,"\\u003c").replace(/'/g,"&#39;")})'  style="margin-top:8px;padding:7px 10px">คัดลอกรายละเอียดส่ง LINE</button></div>`;
 L.marker([lat,lng]).addTo(map).bindPopup(popup);});
if(bounds.length)map.fitBounds(bounds,{padding:[24,24],maxZoom:12});
async function copyMapStation(text){try{await navigator.clipboard.writeText(text);alert('คัดลอกรายละเอียดแล้ว นำไปวางใน LINE ได้เลย')}catch(e){prompt('คัดลอกข้อความนี้ไปส่ง LINE',text)}}
</script>{% endblock %}"""

TPL = {"dashboard": DASH, "list": LIST, "form": FORM, "import": IMPORT, "map": MAP}
app.jinja_loader = DictLoader({"base": BASE, **TPL})
app.jinja_env.loader = app.jinja_loader
import fuel  # noqa: E402
fuel.init_app(app, DB_PATH)

if __name__ == "__main__":
    init_db()
    app.run(host=os.environ.get("HOST", "127.0.0.1"),
            port=to_int(os.environ.get("PORT"), 5000),
            debug=os.environ.get("FLASK_DEBUG") == "1")