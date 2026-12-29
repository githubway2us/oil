#!/usr/bin/env python3
"""
ระบบจัดการข้อมูลปั๊ม-สาขา + Dashboard สรุปยอด  (Flask + SQLite)
รัน:  pip install -r requirements.txt   แล้ว   python app.py
เปิดเบราว์เซอร์ที่ http://127.0.0.1:5000

ปุ่ม "+ บันทึกด่วน" (มุมขวาล่าง หรือกด Alt+N): บันทึกรายการเติม / วางข้อมูลจาก Excel / เพิ่มปั๊ม
ได้ทันทีโดยไม่ต้องเปลี่ยนหน้า พร้อมเติมชื่อคนขับ ชื่อปั๊ม และคำนวณจำนวนเงินให้อัตโนมัติ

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

from flask import (Flask, flash, g, jsonify, redirect, render_template_string,
                   request, send_file, url_for)
from jinja2 import DictLoader
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "stations.db")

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
          "postcode", "phone", "credit", "fleetcard", "sheet"]
LABELS = {
    "code": "รหัส", "name": "ชื่อปั๊ม-สาขา", "address": "ที่อยู่",
    "subdistrict": "ตำบล/แขวง", "district": "อำเภอ/เขต", "province": "จังหวัด",
    "postcode": "รหัสไปรษณีย์", "phone": "เบอร์โทร", "credit": "เครดิต",
    "fleetcard": "ฟลีทการ์ด", "sheet": "ชีต/กลุ่ม",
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
        sheet TEXT DEFAULT '',
        updated_at TEXT DEFAULT CURRENT_TIMESTAMP)""")
    cols = [r[1] for r in db.execute("PRAGMA table_info(stations)")]
    if "sheet" not in cols:  # อัปเกรดฐานข้อมูลเก่า
        db.execute("ALTER TABLE stations ADD COLUMN sheet TEXT DEFAULT ''")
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
# API สำหรับหน้า "บันทึกด่วน" (Quick Add)
# ----------------------------------------------------------------------------
@app.route("/api/stations/quick", methods=["POST"])
def stations_quick():
    """เพิ่มปั๊มใหม่จากปุ่มบันทึกด่วน (ไม่ต้องเปลี่ยนหน้า)"""
    d = request.get_json(silent=True) or {}
    rec = clean_record({f: d.get(f, "") for f in FIELDS})
    if not rec["code"] or not rec["name"]:
        return jsonify(ok=False, msg="กรุณากรอก รหัส และ ชื่อปั๊ม-สาขา"), 400
    db = get_db()
    if db.execute("SELECT 1 FROM stations WHERE code=?", (rec["code"],)).fetchone():
        return jsonify(ok=False, msg=f"รหัส {rec['code']} มีอยู่แล้ว"), 409
    upsert(db, rec)
    db.commit()
    return jsonify(ok=True, msg=f"เพิ่ม {rec['name']} ({rec['code']}) เรียบร้อยแล้ว")


@app.route("/api/stations/quick-data")
def stations_quick_data():
    """รายการจังหวัด/อำเภอ/ชีต สำหรับช่องกรอกของปั๊ม"""
    return jsonify(**form_ctx())


# ----------------------------------------------------------------------------
# Templates
# ----------------------------------------------------------------------------
BASE = r"""<!doctype html>
<html lang="th">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>ระบบจัดการปั๊ม-สาขา</title>
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>⛽</text></svg>">
<style>
:root{--bg:#f4f6fb;--card:#fff;--ink:#0f172a;--mut:#64748b;--pri:#2563eb;--pri2:#4f46e5;--ok:#059669;--warn:#d97706;--bad:#dc2626;--line:#e6e9f2;--track:#edf1f8;--soft:#eef2ff;--softink:#3730a3;--th:#f1f5fb;--hover:#f8faff;--nav:#0f172a;--shadow:0 1px 2px rgba(15,23,42,.06),0 10px 28px -16px rgba(15,23,42,.18);--shadow-lg:0 24px 60px -24px rgba(2,6,23,.45)}
@media(prefers-color-scheme:dark){:root{--bg:#0b1220;--card:#111a2c;--ink:#e6ecf7;--mut:#94a3b8;--pri:#6d8cff;--pri2:#8b5cf6;--line:#22304a;--track:#1a2540;--soft:#1b2745;--softink:#c7d3ff;--th:#16233c;--hover:#16223a;--nav:#080e1b}}
*{box-sizing:border-box}
body{margin:0;font-family:'IBM Plex Sans Thai','Sarabun','Noto Sans Thai','Segoe UI',Tahoma,sans-serif;background:radial-gradient(1100px 520px at 100% -10%,#e7edff 0%,transparent 55%),var(--bg);color:var(--ink);font-size:15px;line-height:1.5;-webkit-font-smoothing:antialiased}
@media(prefers-color-scheme:dark){body{background:var(--bg)}}
a{color:var(--pri)}
h2{font-size:20px}
header{position:sticky;top:0;z-index:40;background:rgba(15,23,42,.95);backdrop-filter:blur(10px);color:#fff;display:flex;align-items:center;gap:18px;padding:8px 22px;min-height:58px;flex-wrap:wrap;box-shadow:0 8px 24px -16px rgba(2,6,23,.7)}
.brand{display:flex;align-items:center;gap:10px}
.brand .logo{width:34px;height:34px;border-radius:10px;background:linear-gradient(135deg,#38bdf8,#6366f1);display:flex;align-items:center;justify-content:center;font-size:18px;box-shadow:0 6px 14px -6px rgba(99,102,241,.9)}
header h1{font-size:16px;margin:0;font-weight:700;letter-spacing:.2px}
nav{display:flex;gap:4px;flex-wrap:wrap;align-items:center}
nav a,nav button{color:#cbd5f5;text-decoration:none;padding:8px 13px;border-radius:10px;background:none;border:0;font:inherit;font-size:14px;cursor:pointer;transition:background .15s,color .15s}
nav a:hover,nav button:hover{background:rgba(255,255,255,.1);color:#fff}
nav a.on{background:linear-gradient(135deg,rgba(59,130,246,.4),rgba(99,102,241,.4));color:#fff;box-shadow:inset 0 0 0 1px rgba(255,255,255,.12)}
nav .quick{background:linear-gradient(135deg,var(--pri),var(--pri2));color:#fff;font-weight:700;margin-left:6px;box-shadow:0 6px 16px -6px rgba(37,99,235,.7)}
main{max-width:1340px;margin:22px auto;padding:0 20px 96px}
.card{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:18px 20px;box-shadow:var(--shadow)}
.card h3{margin:0 0 12px;font-size:16px;font-weight:600}
.grid{display:grid;gap:16px}.g4{grid-template-columns:repeat(4,1fr)}.g2{grid-template-columns:1fr 1fr}
@media(max-width:900px){.g4,.g2{grid-template-columns:1fr 1fr}}
@media(max-width:600px){.g4,.g2{grid-template-columns:1fr}main{padding:0 12px 90px}}
.kpi{transition:transform .18s,box-shadow .18s}
.kpi:hover{transform:translateY(-2px);box-shadow:0 14px 32px -16px rgba(15,23,42,.3)}
.kpi .v{font-size:32px;font-weight:700;line-height:1.15;letter-spacing:-.5px;font-variant-numeric:tabular-nums}
.kpi .l{color:var(--mut);font-size:13px}.kpi .s{font-size:13px;margin-top:4px;color:var(--mut)}
table{border-collapse:collapse;width:100%}
th,td{padding:9px 11px;text-align:left;border-bottom:1px solid var(--line);vertical-align:top}
th{background:var(--th);font-weight:600;white-space:nowrap;font-size:13.5px;color:var(--mut)}
th a{color:inherit;text-decoration:none}
tbody tr:hover td{background:var(--hover)}
tfoot td{font-weight:700;background:var(--th)}
.num{text-align:right;font-variant-numeric:tabular-nums}
table.sortable th{cursor:pointer;user-select:none}
table.sortable th:hover{filter:brightness(.96)}
.bar{display:flex;align-items:center;gap:8px;margin:5px 0;font-size:14px}
.bar .n{width:170px;flex:none;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.bar .t{flex:1;background:var(--track);border-radius:6px;height:16px;overflow:hidden}
.bar .t i{display:flex;height:100%;background:var(--pri);border-radius:6px;overflow:hidden}
.bar .t i b{display:block;height:100%;background:var(--ok)}
.bar .c{width:92px;text-align:right;font-variant-numeric:tabular-nums;color:var(--mut)}
.donut{width:150px;height:150px;border-radius:50%;position:relative;flex:none}
.donut:after{content:'';position:absolute;inset:28px;background:var(--card);border-radius:50%}
.donut b{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;z-index:1;font-size:22px}
.legend p{margin:6px 0}.legend span.dot{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:6px}
.tag{display:inline-block;padding:2px 9px;border-radius:99px;font-size:12px;background:#fee2e2;color:#991b1b;margin:1px;font-weight:600}
.tag.g{background:#dcfce7;color:#166534}.tag.b{background:var(--soft);color:var(--softink)}
.btn{display:inline-flex;align-items:center;justify-content:center;gap:6px;padding:9px 16px;border-radius:11px;border:0;background:linear-gradient(135deg,var(--pri),var(--pri2));color:#fff;text-decoration:none;cursor:pointer;font:inherit;font-weight:600;font-size:14px;box-shadow:0 8px 18px -8px rgba(37,99,235,.65);transition:transform .15s,box-shadow .15s,filter .15s;white-space:nowrap}
.btn:hover{transform:translateY(-1px);filter:brightness(1.05);box-shadow:0 12px 22px -8px rgba(37,99,235,.75)}
.btn:active{transform:none}
.btn.sec{background:var(--soft);color:var(--softink);box-shadow:none}
.btn.sec:hover{box-shadow:0 6px 14px -8px rgba(37,99,235,.5)}
.btn.red{background:#fee2e2;color:#b91c1c;box-shadow:none}
.btn.red:hover{background:#fecaca}
.btn.sm{padding:5px 10px;font-size:13px;border-radius:8px}
.btn:disabled{opacity:.55;cursor:not-allowed;transform:none;box-shadow:none}
input,select,textarea{font:inherit;font-size:14.5px;padding:9px 12px;border:1px solid var(--line);border-radius:11px;background:var(--card);color:var(--ink);min-height:42px;transition:border-color .15s,box-shadow .15s}
input:focus,select:focus,textarea:focus{outline:none;border-color:var(--pri);box-shadow:0 0 0 4px rgba(37,99,235,.16)}
input[type=checkbox]{min-height:0;width:17px;height:17px;accent-color:var(--pri);padding:0}
input[type=date]{min-width:145px}
::placeholder{color:#9aa6bb}
.filters{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;align-items:center}
.flash{padding:10px 14px;border-radius:10px;margin-bottom:14px}
.flash.ok{background:#dcfce7;color:#166534}.flash.err{background:#fee2e2;color:#991b1b}
.form{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}
.form label{display:flex;flex-direction:column;gap:4px;font-size:13px;color:var(--mut)}
.form .full{grid-column:1/-1}
@media(max-width:600px){.form{grid-template-columns:1fr}}
.form-stack{display:grid;gap:14px}
.form-grid{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}
.form-grid .full{grid-column:1/-1}
@media(max-width:600px){.form-grid{grid-template-columns:1fr}}
.field{display:flex;flex-direction:column;gap:5px;font-size:12.5px;color:var(--mut);font-weight:600;min-width:0}
.field.full{grid-column:1/-1}
.field em{color:var(--bad);font-style:normal}
.field input,.field select{width:100%}
.field.check input{width:17px;flex:none}
.field .hint,.hint{font-size:12px;color:var(--mut);font-weight:400}
.field.check{flex-direction:row;align-items:center;gap:8px;color:var(--ink);font-weight:500}
.amount-input{font-size:20px;font-weight:700;color:var(--pri)}
.chips{display:flex;gap:6px;flex-wrap:wrap}
.chip{border:1px solid var(--line);background:var(--track);color:var(--softink);padding:4px 11px;border-radius:99px;font-size:12.5px;cursor:pointer;transition:.15s;font-weight:600}
.chip:hover{border-color:var(--pri);background:var(--soft)}
.seg{display:flex;background:var(--track);padding:4px;border-radius:12px;gap:4px}
.seg label{flex:1;position:relative;margin:0}
.seg input{position:absolute;opacity:0;pointer-events:none;min-height:0}
.seg span{display:block;text-align:center;padding:8px 6px;border-radius:9px;font-size:13.5px;color:var(--mut);cursor:pointer;transition:.15s;font-weight:600}
.seg input:checked+span{background:var(--card);color:var(--pri);box-shadow:0 2px 6px rgba(15,23,42,.12)}
.pager{display:flex;gap:6px;margin-top:14px;flex-wrap:wrap;align-items:center}
.pager a,.pager span{padding:5px 11px;border-radius:8px;background:var(--soft);text-decoration:none;color:var(--softink)}
.pager span.cur{background:var(--pri);color:#fff}.pager span.dots{background:none}
.muted{color:var(--mut)}
.fleet{color:var(--ok);font-weight:700;font-size:18px;border:0;background:none;cursor:pointer}
.bulk{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:0 0 10px;padding:8px 10px;background:var(--soft);border-radius:12px}
details{border:1px solid var(--line);border-radius:12px;padding:10px 14px;margin:8px 0;background:var(--hover)}
summary{cursor:pointer;font-weight:600}
summary .tag{margin-left:6px}
.drop{display:block;border:2px dashed var(--pri);border-radius:16px;padding:34px;text-align:center;cursor:pointer;background:var(--hover)}
.drop.hover{background:var(--soft)}
.scroll{overflow-x:auto}
.empty{padding:34px;text-align:center;color:var(--mut)}
.page-head{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:14px}
.page-head h2{margin:0}
.fab{position:fixed;right:22px;bottom:22px;z-index:50;display:inline-flex;align-items:center;gap:8px;padding:0 20px;height:54px;border-radius:16px;border:0;background:linear-gradient(135deg,var(--pri),var(--pri2));color:#fff;font:inherit;font-weight:700;font-size:15px;cursor:pointer;box-shadow:0 16px 34px -10px rgba(37,99,235,.75);transition:transform .18s,box-shadow .18s}
.fab:hover{transform:translateY(-2px);box-shadow:0 20px 40px -10px rgba(37,99,235,.85)}
.fab .plus{font-size:22px;line-height:1}
@media(max-width:640px){.fab{right:14px;bottom:14px;height:50px;padding:0 15px}.fab .lbl{display:none}}
.qa-backdrop{position:fixed;inset:0;background:rgba(2,6,23,.5);backdrop-filter:blur(3px);z-index:60;opacity:0;pointer-events:none;transition:opacity .25s}
.qa-backdrop.show{opacity:1;pointer-events:auto}
.qa-drawer{position:fixed;top:0;right:0;height:100vh;height:100dvh;width:min(580px,100%);background:var(--card);z-index:61;display:flex;flex-direction:column;transform:translateX(105%);transition:transform .32s cubic-bezier(.22,1,.36,1);box-shadow:var(--shadow-lg);border-left:1px solid var(--line)}
.qa-drawer.show{transform:none}
body.qa-open{overflow:hidden}
body.qa-open .toasts{right:auto;left:18px}
.qa-head{display:flex;align-items:center;gap:10px;padding:13px 16px;border-bottom:1px solid var(--line);background:linear-gradient(180deg,var(--soft),transparent)}
.qa-tabs{display:flex;gap:6px;flex:1;flex-wrap:wrap}
.qa-tabs button{border:0;background:var(--track);color:var(--mut);padding:8px 13px;border-radius:10px;font:inherit;font-size:13px;font-weight:700;cursor:pointer;transition:.15s}
.qa-tabs button.on{background:linear-gradient(135deg,var(--pri),var(--pri2));color:#fff;box-shadow:0 6px 14px -6px rgba(37,99,235,.6)}
.qa-close{width:36px;height:36px;border-radius:10px;border:0;background:var(--track);color:var(--mut);font-size:15px;cursor:pointer;flex:none}
.qa-close:hover{background:#fee2e2;color:#b91c1c}
.qa-body{flex:1;overflow-y:auto;padding:16px 18px 26px}
.qa-panel[hidden]{display:none}
.qa-grid{display:grid;grid-template-columns:1fr 1fr;gap:12px}
.qa-grid .full{grid-column:1/-1}
.qa-today{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-bottom:14px}
.qa-today div{background:linear-gradient(135deg,#eef4ff,#f5f3ff);border:1px solid #dfe7ff;border-radius:12px;padding:8px 10px;font-size:11.5px;color:var(--mut)}
.qa-today b{display:block;font-size:17px;color:var(--ink);font-variant-numeric:tabular-nums}
@media(prefers-color-scheme:dark){.qa-today div{background:var(--soft);border-color:var(--line)}}
.qa-actions{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-top:16px;padding-top:14px;border-top:1px solid var(--line);position:sticky;bottom:-26px;background:var(--card);z-index:3}
.qa-more{margin-top:12px}
.qa-help{background:var(--soft);border:1px solid #dfe7ff;border-radius:12px;padding:12px 14px;font-size:13.5px;margin-bottom:12px}
.qa-help p{margin:4px 0 8px;color:var(--mut)}
.qa-help code{display:block;background:var(--card);border:1px dashed var(--line);border-radius:8px;padding:7px 9px;font-size:11.5px;overflow:auto;white-space:nowrap;color:var(--mut)}
@media(prefers-color-scheme:dark){.qa-help{border-color:var(--line)}}
.qa-paste{width:100%;min-height:170px;font-family:'IBM Plex Mono','SFMono-Regular',Consolas,monospace;font-size:12.5px;line-height:1.6;resize:vertical}
.qa-paste-sum{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0}
.qa-preview{max-height:330px;border:1px solid var(--line);border-radius:12px;margin-top:8px}
.qa-table{font-size:12.5px}
.qa-table th{position:sticky;top:0}
.qa-table .bad-row td{background:#fff7f7}
@media(prefers-color-scheme:dark){.qa-table .bad-row td{background:#2a1b1b}}
.toasts{position:fixed;right:18px;bottom:96px;z-index:80;display:flex;flex-direction:column;gap:9px;max-width:min(92vw,430px);pointer-events:none}
.toast{pointer-events:auto;display:flex;align-items:flex-start;gap:10px;background:var(--card);border:1px solid var(--line);border-left:4px solid var(--ok);border-radius:13px;padding:11px 14px;box-shadow:var(--shadow-lg);font-size:14px;animation:toastIn .3s cubic-bezier(.22,1,.36,1);transition:opacity .25s,transform .25s}
.toast.err{border-left-color:var(--bad)}
.toast.warn{border-left-color:var(--warn)}
.toast .x{margin-left:auto;background:none;border:0;color:var(--mut);cursor:pointer;font-size:16px;line-height:1;padding:0 2px}
@keyframes toastIn{from{opacity:0;transform:translateY(10px) scale(.98)}to{opacity:1;transform:none}}
@media print{header,.fab,.qa-backdrop,.qa-drawer,.toasts,.filters,.btn,.bulk,.pager,.noprint{display:none!important}body{background:#fff;color:#000}.card{box-shadow:none;border:1px solid #ddd;break-inside:avoid}main{padding:0}}
</style>
</head>
<body data-url-quick-fill="{{url_for('fuel.quick_add')}}" data-url-quick-batch="{{url_for('fuel.batch_add')}}" data-url-quick-data="{{url_for('fuel.quick_data')}}" data-url-station-quick="{{url_for('stations_quick')}}" data-url-station-data="{{url_for('stations_quick_data')}}">
<header>
<div class="brand"><span class="logo">⛽</span><h1>ระบบจัดการปั๊ม-สาขา</h1></div>
<nav>
<a href="{{url_for('dashboard')}}" class="{{'on' if active=='dash'}}">Dashboard</a>
<a href="{{url_for('stations')}}" class="{{'on' if active=='list'}}">ข้อมูลปั๊ม</a>
<a href="{{url_for('fuel.fills')}}" class="{{'on' if active=='fuel'}}">รายการเติมก๊าซ</a>
<a href="{{url_for('fuel.summary')}}" class="{{'on' if active=='fuelsum'}}">สรุปยอดเติม</a>
<a href="{{url_for('fuel.cars')}}" class="{{'on' if active=='cars'}}">รถ/คนขับ</a>
<a href="{{url_for('import_excel')}}" class="{{'on' if active=='import'}}">นำเข้า Excel</a>
<a href="{{url_for('export_excel')}}">ส่งออก Excel</a>
<button type="button" class="quick" onclick="QuickAdd.open('fill')">＋ บันทึกด่วน</button>
</nav>
</header>
<main>
{% block body %}{% endblock %}
</main>
<button class="fab" type="button" onclick="QuickAdd.open('fill')" title="บันทึกด่วน (Alt+N)"><span class="plus">＋</span><span class="lbl">บันทึกด่วน</span></button>
<div class="qa-backdrop" id="qaBackdrop"></div>
<aside class="qa-drawer" id="qaDrawer" role="dialog" aria-modal="true" aria-label="บันทึกข้อมูลด่วน" aria-hidden="true">
<div class="qa-head">
<div class="qa-tabs">
<button type="button" data-tab="fill" class="on">⚡ เติมก๊าซ</button>
<button type="button" data-tab="paste">📋 วางจาก Excel</button>
<button type="button" data-tab="station">⛽ เพิ่มปั๊ม</button>
</div>
<button type="button" class="qa-close" onclick="QuickAdd.close()" aria-label="ปิด">✕</button>
</div>
<div class="qa-body">

<section class="qa-panel" data-panel="fill">
<form id="qaFillForm" autocomplete="off">
<div class="qa-today" aria-live="polite">
<div><span>วันนี้ · ครั้ง</span><b id="tdN">0</b></div>
<div><span>ลิตรวันนี้</span><b id="tdL">0</b></div>
<div><span>เงินวันนี้ (บาท)</span><b id="tdM">0</b></div>
</div>
<div class="qa-grid">
<label class="field full"><span>ทะเบียนรถ <em>*</em></span><input name="plate" id="qaPlate" list="qaPlates" placeholder="เช่น 70-8364" required></label>
<div class="chips full" id="qaPlatesChips"></div>
<label class="field"><span>ชื่อคนขับ</span><input name="driver" id="qaDriver" list="qaDrivers" placeholder="กรอกอัตโนมัติ"></label>
<label class="field"><span>วันที่เติม <em>*</em></span><input type="date" name="fill_date" id="qaDate" required></label>
<label class="field"><span>เวลา (ชม.นาที)</span><input name="fill_time" id="qaTime" placeholder="12.32"></label>
<label class="field"><span>รหัสปั๊มก๊าซ</span><input name="pump_code" id="qaPumpCode" list="qaPumps" placeholder="00377 หรือ 377"></label>
<label class="field full"><span>ชื่อปั๊มก๊าซ</span><input name="pump_name" id="qaPumpName" placeholder="กรอกอัตโนมัติจากรหัสปั๊ม"></label>
<div class="field full"><span>ชำระเงิน</span>
<div class="seg">
<label><input type="radio" name="paytype" value="0" checked><span>ไม่ระบุ</span></label>
<label><input type="radio" name="paytype" value="1"><span>เงินสด</span></label>
<label><input type="radio" name="paytype" value="2"><span>เครดิต</span></label>
</div>
</div>
<label class="field"><span>จำนวนลิตร <em>*</em></span><input type="number" step="0.001" min="0" name="liters" id="qaLiters" placeholder="0.000" required></label>
<label class="field"><span>ราคา/ลิตร <em>*</em></span><input type="number" step="0.01" min="0" name="price" id="qaPrice" placeholder="0.00" required></label>
<label class="field full"><span>จำนวนเงิน (บาท)</span><input type="number" step="0.01" name="amount" id="qaAmount" class="amount-input"><small id="qaCalc" class="hint"></small></label>
<label class="field"><span>เลขที่ใบสั่งเติม</span><input name="order_no" id="qaOrder" placeholder="fleet card"></label>
<label class="field"><span>บริษัท</span><input name="company" id="qaCompany" list="qaCompanies"></label>
</div>
<details class="qa-more"><summary>เพิ่มเติม · วันที่ตั๋ว / ใบกำกับ / หมายเหตุ</summary>
<div class="qa-grid" style="margin-top:10px">
<label class="field"><span>วันที่คิดตั๋ว</span><input type="date" name="ticket_date" id="qaTicketDate"></label>
<label class="field"><span>เลขที่ใบกำกับภาษี</span><input name="tax_invoice" id="qaTax"></label>
<label class="field full"><span>หมายเหตุ</span><input name="note" id="qaNote" placeholder="เช่น วันที่ตรวจ 20/7/2569"></label>
<label class="field check"><input type="checkbox" name="checked" id="qaChecked"><span>ตรวจสอบแล้ว (✓)</span></label>
</div>
</details>
<div class="qa-actions">
<button type="button" class="btn sec" onclick="QuickAdd.close()">ปิด</button>
<button type="submit" class="btn" id="qaSave">บันทึก</button>
<button type="button" class="btn sec" onclick="QuickAdd.save(true)">บันทึกและปิด</button>
<span class="hint">Ctrl + Enter = บันทึก</span>
</div>
</form>
<datalist id="qaPlates"></datalist>
<datalist id="qaDrivers"></datalist>
<datalist id="qaPumps"></datalist>
<datalist id="qaCompanies"></datalist>
</section>

<section class="qa-panel" data-panel="paste" hidden>
<div class="qa-help">
<b>วางข้อมูลจาก Excel ได้ทันที</b>
<p>คัดลอกตารางจาก Excel <b>รวมแถวหัวตาราง</b> แล้วกด Ctrl+V ในช่องด้านล่าง ระบบจะอ่านทะเบียน วันที่เติม ลิตร ราคา และคำนวณจำนวนเงินให้อัตโนมัติ</p>
<code>ทะเบียนรถ ชื่อคนขับรถ     วันที่เติม      เวลา    รหัสปั๊มก๊าซ    จำนวนลิตร       ราคา:ลิตร       จำนวนเงิน</code>
</div>
<textarea class="qa-paste" id="qaPaste" placeholder="วางข้อมูลที่คัดลอกจาก Excel ที่นี่..." spellcheck="false"></textarea>
<div class="qa-paste-sum" id="qaPasteSum" hidden></div>
<div class="scroll qa-preview" id="qaPreviewWrap" hidden>
<table class="qa-table"><thead><tr><th>#</th><th>ทะเบียน</th><th>วันที่เติม</th><th>ปั๊ม</th><th class="num">ลิตร</th><th class="num">ราคา</th><th class="num">เงิน</th><th>สถานะ</th></tr></thead><tbody id="qaPreviewBody"></tbody></table>
</div>
<div class="qa-actions">
<button type="button" class="btn sec" onclick="QuickAdd.clearPaste()">ล้าง</button>
<button type="button" class="btn" id="qaPasteSave" onclick="QuickAdd.savePaste()" disabled>บันทึกทั้งหมด</button>
<span class="hint">ตรวจสอบตัวอย่างก่อนบันทึก</span>
</div>
</section>

<section class="qa-panel" data-panel="station" hidden>
<form id="qaStationForm" autocomplete="off">
<div class="qa-grid">
<label class="field"><span>รหัส <em>*</em></span><input name="code" id="qsCode" placeholder="00626"></label>
<label class="field"><span>ชื่อปั๊ม-สาขา <em>*</em></span><input name="name" id="qsName"></label>
<label class="field full"><span>ที่อยู่</span><input name="address" id="qsAddr"></label>
<label class="field"><span>ตำบล/แขวง</span><input name="subdistrict" id="qsSub"></label>
<label class="field"><span>อำเภอ/เขต</span><input name="district" id="qsDist" list="qsDists"></label>
<label class="field"><span>จังหวัด</span><input name="province" id="qsProv" list="qsProvs"></label>
<label class="field"><span>รหัสไปรษณีย์</span><input name="postcode" id="qsPost" inputmode="numeric" maxlength="5" placeholder="5 หลัก"></label>
<label class="field"><span>เบอร์โทร</span><input name="phone" id="qsPhone"></label>
<label class="field"><span>ชีต/กลุ่ม</span><input name="sheet" id="qsSheet" list="qsSheets"></label>
<label class="field"><span>เครดิต</span><input name="credit" id="qsCredit"></label>
<label class="field check full"><input type="checkbox" name="fleetcard" id="qsFleet"><span>รับฟลีทการ์ด</span></label>
</div>
<div class="qa-actions">
<button type="button" class="btn sec" onclick="QuickAdd.close()">ปิด</button>
<button type="submit" class="btn">บันทึกปั๊ม</button>
<span class="hint">เพิ่มปั๊มใหม่ได้ทันทีโดยไม่ต้องเปลี่ยนหน้า</span>
</div>
</form>
<datalist id="qsProvs"></datalist>
<datalist id="qsDists"></datalist>
<datalist id="qsSheets"></datalist>
</section>

</div>
</aside>
<div class="toasts" id="toasts">
{% for cat,msg in get_flashed_messages(with_categories=true) %}<div class="toast {{'err' if cat=='err' else 'ok'}}">{{msg}}</div>{% endfor %}
</div>
<script>
(function(){
'use strict';
var $ = function(id){ return document.getElementById(id); };
var esc = function(s){ return String(s == null ? '' : s).replace(/[&<>"']/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]; }); };
var fmt = function(v, n){ return Number(v || 0).toLocaleString('th-TH', {minimumFractionDigits: n || 0, maximumFractionDigits: n || 0}); };

function toast(msg, type, ms){
  var box = $('toasts'); if(!box) return;
  var el = document.createElement('div');
  el.className = 'toast ' + (type === 'err' ? 'err' : type === 'warn' ? 'warn' : 'ok');
  el.innerHTML = '<span>' + esc(msg) + '</span><button type="button" class="x" aria-label="ปิด">×</button>';
  el.querySelector('.x').addEventListener('click', function(){ el.remove(); });
  box.appendChild(el);
  setTimeout(function(){ el.style.opacity = '0'; el.style.transform = 'translateY(8px)'; setTimeout(function(){ el.remove(); }, 260); }, ms || 4500);
}
window.toast = toast;

document.querySelectorAll('#toasts .toast').forEach(function(el){
  if(!el.querySelector('.x')){
    var b = document.createElement('button'); b.type = 'button'; b.className = 'x'; b.setAttribute('aria-label', 'ปิด'); b.textContent = '×';
    b.addEventListener('click', function(){ el.remove(); }); el.appendChild(b);
  }
  setTimeout(function(){ el.style.opacity = '0'; setTimeout(function(){ el.remove(); }, 260); }, 5200);
});

var toNum = function(s){
  var v = parseFloat(String(s).replace(/[,()%\s]/g, '').split(/[^\d.\-]/)[0]);
  return isNaN(v) ? null : v;
};
document.querySelectorAll('table.sortable').forEach(function(t){
  t.querySelectorAll('thead th').forEach(function(th, i){
    th.addEventListener('click', function(){
      var dir = th.dataset.dir === 'asc' ? 'desc' : 'asc';
      t.querySelectorAll('thead th').forEach(function(x){ x.dataset.dir = ''; });
      th.dataset.dir = dir;
      var body = t.tBodies[0]; if(!body) return;
      var rows = Array.prototype.slice.call(body.rows);
      rows.sort(function(a, b){
        var x = a.cells[i] ? a.cells[i].textContent.trim() : '';
        var y = b.cells[i] ? b.cells[i].textContent.trim() : '';
        var nx = toNum(x), ny = toNum(y);
        var r = (nx !== null && ny !== null) ? nx - ny : x.localeCompare(y, 'th');
        return dir === 'asc' ? r : -r;
      });
      rows.forEach(function(r){ body.appendChild(r); });
    });
  });
});
document.querySelectorAll('input[data-filter]').forEach(function(inp){
  inp.addEventListener('input', function(){
    var v = inp.value.toLowerCase();
    document.querySelectorAll(inp.dataset.filter + ' tbody tr').forEach(function(tr){
      tr.style.display = tr.textContent.toLowerCase().includes(v) ? '' : 'none';
    });
  });
});
var sa = $('selall');
if(sa) sa.addEventListener('change', function(){ document.querySelectorAll('.rowchk').forEach(function(c){ c.checked = sa.checked; }); });
var drop = $('drop');
if(drop){
  var fi = drop.querySelector('input');
  ['dragenter','dragover'].forEach(function(e){ drop.addEventListener(e, function(ev){ ev.preventDefault(); drop.classList.add('hover'); }); });
  ['dragleave','drop'].forEach(function(e){ drop.addEventListener(e, function(ev){ ev.preventDefault(); drop.classList.remove('hover'); }); });
  drop.addEventListener('drop', function(ev){ fi.files = ev.dataTransfer.files; show(); });
  fi.addEventListener('change', show);
  function show(){ var n = $('fname'); if(n) n.textContent = fi.files.length ? '📄 ' + fi.files[0].name : ''; }
}

var QuickAdd = (function(){
  var DATA = null, STATION = null, amountTouched = false, DIRTY = false, PASTE = [], pasteTimer = null;

  function dl(id, values){
    var el = $(id); if(!el) return;
    el.innerHTML = (values || []).map(function(v){ return '<option value="' + esc(v) + '">'; }).join('');
  }
  function today(t){
    if(!t) return;
    if($('tdN')) $('tdN').textContent = fmt(t.n, 0);
    if($('tdL')) $('tdL').textContent = fmt(t.l, 3);
    if($('tdM')) $('tdM').textContent = fmt(t.m, 2);
  }
  function chips(){
    var box = $('qaPlatesChips'); if(!box) return;
    var seen = {}, out = [];
    (DATA.recent || []).forEach(function(r){
      if(r.plate && !seen[r.plate]){ seen[r.plate] = 1; out.push(r.plate); }
    });
    box.innerHTML = out.slice(0, 6).map(function(p){
      return '<button type="button" class="chip" data-plate="' + esc(p) + '">' + esc(p) + '</button>';
    }).join('');
    box.querySelectorAll('.chip').forEach(function(b){
      b.addEventListener('click', function(){
        $('qaPlate').value = b.dataset.plate; applyPlate(); $('qaLiters').focus();
      });
    });
  }
  function loadFill(){
    if(DATA) return Promise.resolve(DATA);
    return fetch(document.body.dataset.urlQuickData, {headers: {'Accept': 'application/json'}})
      .then(function(r){ if(!r.ok) throw new Error('โหลดข้อมูลไม่สำเร็จ'); return r.json(); })
      .then(function(d){
        DATA = d;
        dl('qaPlates', DATA.plates || []);
        dl('qaCompanies', DATA.companies || []);
        var drivers = [];
        Object.keys(DATA.cars || {}).forEach(function(k){
          var v = DATA.cars[k].driver;
          if(v && drivers.indexOf(v) < 0) drivers.push(v);
        });
        dl('qaDrivers', drivers);
        dl('qaPumps', Object.keys(DATA.pumps || {}));
        chips(); today(DATA.today);
        return DATA;
      });
  }
  function loadStation(){
    if(STATION) return Promise.resolve(STATION);
    return fetch(document.body.dataset.urlStationData, {headers: {'Accept': 'application/json'}})
      .then(function(r){ if(!r.ok) throw new Error('โหลดข้อมูลไม่สำเร็จ'); return r.json(); })
      .then(function(d){
        STATION = d;
        dl('qsProvs', STATION.all_provinces || []);
        dl('qsDists', STATION.districts || []);
        dl('qsSheets', STATION.sheets || []);
        return STATION;
      });
  }
  function applyPlate(){
    if(!DATA) return;
    var p = $('qaPlate').value.trim();
    var c = DATA.cars[p];
    if(c){ if(c.driver) $('qaDriver').value = c.driver; if(c.company) $('qaCompany').value = c.company; }
  }
  function setPay(v){
    document.querySelectorAll('#qaFillForm input[name=paytype]').forEach(function(r){
      r.checked = String(r.value) === String(v);
    });
  }
  function applyPump(){
    if(!DATA) return;
    var v = $('qaPumpCode').value.trim();
    if(/^\d+$/.test(v)){ v = v.padStart(5, '0'); $('qaPumpCode').value = v; }
    var p = DATA.pumps[v];
    if(p){ $('qaPumpName').value = p.name || ''; if(p.pay) setPay(p.pay); }
  }
  function calc(){
    var l = parseFloat($('qaLiters').value), p = parseFloat($('qaPrice').value);
    var out = $('qaCalc'); if(!out) return;
    if(isNaN(l) || isNaN(p)){ out.textContent = ''; return; }
    var v = l * p;
    if(!amountTouched || !$('qaAmount').value) $('qaAmount').value = v.toFixed(2);
    var diff = Math.abs(parseFloat($('qaAmount').value || 0) - v);
    out.textContent = 'ลิตร × ราคา = ' + fmt(v, 2) + (diff > 1 ? ' · ไม่ตรงกับจำนวนเงิน' : '');
  }
  function resetFill(){
    ['qaPlate','qaDriver','qaLiters','qaAmount','qaOrder','qaNote'].forEach(function(id){
      var el = $(id); if(el) el.value = '';
    });
    var c = $('qaChecked'); if(c) c.checked = false;
    amountTouched = false; calc();
    $('qaPlate').focus();
  }
  function save(closeAfter){
    var f = $('qaFillForm'); if(!f) return;
    if(!f.reportValidity()) return;
    var payload = {};
    new FormData(f).forEach(function(v, k){ payload[k] = v; });
    payload.checked = $('qaChecked').checked ? 1 : 0;
    var btn = $('qaSave'), old = btn.textContent;
    btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
    fetch(document.body.dataset.urlQuickFill, {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload)
    }).then(function(r){ return r.json(); }).then(function(d){
      if(!d.ok){ toast(d.msg || 'บันทึกไม่สำเร็จ', 'err'); return; }
      (d.warnings || []).forEach(function(w){ toast('⚠ ' + w, 'warn'); });
      toast('✓ ' + d.msg, 'ok');
      today(d.today); DIRTY = true; resetFill();
      if(closeAfter) close();
    }).catch(function(){ toast('เชื่อมต่อเซิร์ฟเวอร์ไม่สำเร็จ', 'err'); })
      .finally(function(){ btn.disabled = false; btn.textContent = old; });
  }

  function num(v){
    if(v === null || v === undefined || v === '') return null;
    var n = parseFloat(String(v).replace(/[, ]/g, ''));
    return isNaN(n) ? null : n;
  }
  function parseDate(s){
    s = String(s || '').trim(); if(!s) return '';
    var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if(m){ var y = +m[1]; if(y > 2400) y -= 543; return y + '-' + String(+m[2]).padStart(2, '0') + '-' + String(+m[3]).padStart(2, '0'); }
    m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/);
    if(m){
      var d = +m[1], mo = +m[2], yy = +m[3];
      if(yy < 100) yy += 2500;
      if(yy > 2400) yy -= 543;
      return yy + '-' + String(mo).padStart(2, '0') + '-' + String(d).padStart(2, '0');
    }
    return '';
  }
  var HDR = [
    ['วันที่คิดตั๋วทะเบียน','skip'], ['วันที่คิดตั๋ว','ticket_date'], ['งวด','skip'],
    ['ทะเบียน','plate'], ['ชื่อคนขับ','driver'], ['คนขับ','driver'],
    ['วันที่เติม','fill_date'], ['เวลา','fill_time'], ['รหัสปั๊ม','pump_code'],
    ['ชื่อปั๊ม','pump_name'], ['เงินสด','paytype'], ['เครดิต','paytype'], ['ชำระ','paytype'],
    ['เลขที่ใบสั่ง','order_no'], ['จำนวนลิตร','liters'], ['ลิตร','liters'],
    ['ราคา','price'], ['จำนวนเงิน','amount'], ['เงิน','amount'],
    ['เลขที่ใบกำกับ','tax_invoice'], ['บริษัท','company'], ['ตรวจ','checked'], ['หมายเหตุ','note']
  ];
  function mapHeaders(cells){
    var map = {};
    cells.forEach(function(c, j){
      var h = String(c || '').replace(/\s+/g, '').toLowerCase();
      if(!h) return;
      for(var i = 0; i < HDR.length; i++){
        if(h.indexOf(HDR[i][0]) === 0){
          var field = HDR[i][1];
          if(field !== 'skip' && Object.keys(map).every(function(k){ return map[k] !== field; })) map[j] = field;
          break;
        }
      }
    });
    return map;
  }
  function normalizeRow(o, i){
    var plate = String(o.plate || '').trim();
    var fill_date = parseDate(o.fill_date);
    var liters = num(o.liters), price = num(o.price);
    var amount = num(o.amount);
    if(amount === null && liters !== null && price !== null) amount = +(liters * price).toFixed(2);
    var payRaw = String(o.paytype || '').trim();
    var paytype = 0;
    if(payRaw === '1' || /เงินสด|cash/i.test(payRaw)) paytype = 1;
    else if(payRaw === '2' || /เครดิต|credit/i.test(payRaw)) paytype = 2;
    var errors = [];
    if(!plate) errors.push('ไม่มีทะเบียน');
    if(!fill_date) errors.push('วันที่ไม่ถูกต้อง');
    if(liters === null || liters <= 0) errors.push('ลิตรไม่ถูกต้อง');
    if(price === null || price <= 0) errors.push('ราคาไม่ถูกต้อง');
    return {
      i: i, plate: plate, driver: String(o.driver || '').trim(),
      fill_date: fill_date, fill_time: String(o.fill_time || '').trim().replace(':', '.'),
      ticket_date: parseDate(o.ticket_date), pump_code: String(o.pump_code || '').trim(),
      pump_name: String(o.pump_name || '').trim(), paytype: paytype,
      order_no: String(o.order_no || '').trim(), liters: liters, price: price, amount: amount,
      tax_invoice: String(o.tax_invoice || '').trim(), company: String(o.company || '').trim(),
      note: String(o.note || '').trim(),
      checked: /[✓✔√1trueyมี]/i.test(String(o.checked || '')) ? 1 : 0,
      errors: errors
    };
  }
  function parsePaste(text){
    var lines = String(text || '').replace(/\r/g, '').split('\n').filter(function(l){ return l.trim().length; });
    if(!lines.length) return {rows: [], error: ''};
    var rows = lines.map(function(l){ return l.split('\t'); });
    var hi = -1;
    rows.slice(0, 5).forEach(function(r, i){
      if(hi < 0 && r.some(function(c){ return /ทะเบียน|วันที่เติม|จำนวนลิตร|ราคา/i.test(String(c || '')); })) hi = i;
    });
    var map = null;
    if(hi >= 0){ map = mapHeaders(rows[hi]); rows = rows.slice(hi + 1); }
    if(!map || !Object.keys(map).some(function(k){ return map[k] === 'plate'; })){
      return {rows: [], error: 'ไม่พบแถวหัวตาราง — กรุณาคัดลอกจาก Excel รวมแถวหัวตารางด้วย'};
    }
    var out = [];
    rows.forEach(function(r, idx){
      var o = {};
      Object.keys(map).forEach(function(j){ if(map[j] !== 'skip') o[map[j]] = r[j]; });
      if(!String(o.plate || '').trim() && !String(o.liters || '').trim()) return;
      out.push(normalizeRow(o, idx + 1));
    });
    return {rows: out, error: ''};
  }
  function renderPreview(res){
    var sum = $('qaPasteSum'), wrap = $('qaPreviewWrap'), tbody = $('qaPreviewBody');
    PASTE = res.rows || [];
    if(res.error){
      sum.hidden = false; sum.innerHTML = '<span class="tag">' + esc(res.error) + '</span>';
      wrap.hidden = true; $('qaPasteSave').disabled = true; return;
    }
    if(!PASTE.length){
      sum.hidden = true; wrap.hidden = true; $('qaPasteSave').disabled = true; return;
    }
    var okRows = PASTE.filter(function(r){ return !r.errors.length; });
    var l = okRows.reduce(function(s, r){ return s + (r.liters || 0); }, 0);
    var m = okRows.reduce(function(s, r){ return s + (r.amount || 0); }, 0);
    sum.hidden = false;
    sum.innerHTML =
      '<span class="tag g">พร้อมบันทึก ' + okRows.length + '</span>' +
      '<span class="tag">ผิด ' + (PASTE.length - okRows.length) + '</span>' +
      '<span class="tag b">ลิตร ' + fmt(l, 3) + '</span>' +
      '<span class="tag b">เงิน ' + fmt(m, 2) + '</span>';
    tbody.innerHTML = PASTE.map(function(r){
      return '<tr class="' + (r.errors.length ? 'bad-row' : '') + '">' +
        '<td>' + r.i + '</td>' +
        '<td>' + esc(r.plate) + '</td>' +
        '<td>' + esc(r.fill_date) + '</td>' +
        '<td>' + esc(r.pump_code) + '</td>' +
        '<td class="num">' + (r.liters === null ? '' : fmt(r.liters, 3)) + '</td>' +
        '<td class="num">' + (r.price === null ? '' : fmt(r.price, 2)) + '</td>' +
        '<td class="num">' + (r.amount === null ? '' : fmt(r.amount, 2)) + '</td>' +
        '<td>' + (r.errors.length ? '<span class="tag">' + esc(r.errors.join(', ')) + '</span>' : '<span class="tag g">พร้อม</span>') + '</td></tr>';
    }).join('');
    wrap.hidden = false;
    $('qaPasteSave').disabled = okRows.length === 0;
  }
  function onPaste(){
    clearTimeout(pasteTimer);
    pasteTimer = setTimeout(function(){ renderPreview(parsePaste($('qaPaste').value)); }, 120);
  }
  function savePaste(){
    var rows = PASTE.filter(function(r){ return !r.errors.length; });
    if(!rows.length) return;
    var btn = $('qaPasteSave'), old = btn.textContent;
    btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
    fetch(document.body.dataset.urlQuickBatch, {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify({rows: rows})
    }).then(function(r){ return r.json(); }).then(function(d){
      if(!d.ok){ toast(d.msg || 'บันทึกไม่สำเร็จ', 'err'); return; }
      toast('✓ บันทึก ' + d.added + ' รายการ · ซ้ำข้าม ' + d.dup + ' · ผิดพลาด ' + d.invalid, 'ok');
      today(d.today); DIRTY = true; clearPaste();
    }).catch(function(){ toast('เชื่อมต่อเซิร์ฟเวอร์ไม่สำเร็จ', 'err'); })
      .finally(function(){ btn.disabled = false; btn.textContent = old; });
  }
  function clearPaste(){
    PASTE = [];
    $('qaPaste').value = '';
    $('qaPasteSum').hidden = true; $('qaPasteSum').innerHTML = '';
    $('qaPreviewWrap').hidden = true; $('qaPreviewBody').innerHTML = '';
    $('qaPasteSave').disabled = true;
    $('qaPaste').focus();
  }
  function saveStation(e){
    e.preventDefault();
    var f = $('qaStationForm');
    var payload = {};
    new FormData(f).forEach(function(v, k){ payload[k] = v; });
    payload.fleetcard = $('qsFleet').checked;
    var btn = f.querySelector('button[type=submit]'), old = btn.textContent;
    btn.disabled = true; btn.textContent = 'กำลังบันทึก…';
    fetch(document.body.dataset.urlStationQuick, {
      method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(payload)
    }).then(function(r){ return r.json(); }).then(function(d){
      if(!d.ok){ toast(d.msg || 'บันทึกไม่สำเร็จ', 'err'); return; }
      toast('✓ ' + d.msg, 'ok');
      DIRTY = true; f.reset(); close();
    }).catch(function(){ toast('เชื่อมต่อเซิร์ฟเวอร์ไม่สำเร็จ', 'err'); })
      .finally(function(){ btn.disabled = false; btn.textContent = old; });
  }
  function switchTab(name){
    document.querySelectorAll('.qa-tabs button').forEach(function(b){
      b.classList.toggle('on', b.dataset.tab === name);
    });
    document.querySelectorAll('.qa-panel').forEach(function(p){
      p.hidden = p.dataset.panel !== name;
    });
    if(name === 'station') loadStation().catch(function(){});
    if(name === 'paste') setTimeout(function(){ $('qaPaste').focus(); }, 60);
  }
  function open(tab){
    var drawer = $('qaDrawer'); if(!drawer) return;
    loadFill().catch(function(e){ toast(e.message || 'โหลดข้อมูลไม่สำเร็จ', 'err'); });
    drawer.classList.add('show'); drawer.setAttribute('aria-hidden', 'false');
    $('qaBackdrop').classList.add('show');
    document.body.classList.add('qa-open');
    switchTab(tab || 'fill');
    var d = new Date();
    if(!$('qaDate').value) $('qaDate').value = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    if(!$('qaTime').value) $('qaTime').value = String(d.getHours()).padStart(2, '0') + '.' + String(d.getMinutes()).padStart(2, '0');
    setTimeout(function(){
      var el = tab === 'paste' ? $('qaPaste') : tab === 'station' ? $('qsCode') : $('qaPlate');
      if(el) el.focus();
    }, 300);
  }
  function close(){
    var drawer = $('qaDrawer'); if(!drawer) return;
    drawer.classList.remove('show'); drawer.setAttribute('aria-hidden', 'true');
    $('qaBackdrop').classList.remove('show');
    document.body.classList.remove('qa-open');
    if(DIRTY && ['/fuel/','/fuel','/stations'].indexOf(location.pathname) >= 0){
      setTimeout(function(){ location.reload(); }, 180);
    }
    DIRTY = false;
  }
  function init(){
    var f = $('qaFillForm');
    if(f){
      $('qaPlate').addEventListener('change', applyPlate);
      $('qaPumpCode').addEventListener('change', applyPump);
      ['qaLiters','qaPrice'].forEach(function(id){ $(id).addEventListener('input', calc); });
      $('qaAmount').addEventListener('input', function(){ amountTouched = true; calc(); });
      document.querySelectorAll('#qaFillForm input[name=paytype]').forEach(function(r){
        r.addEventListener('change', function(){
          if(r.value === '1' && !$('qaOrder').value) $('qaOrder').value = 'fleet card';
        });
      });
      f.addEventListener('submit', function(e){ e.preventDefault(); save(false); });
    }
    var p = $('qaPaste');
    if(p) p.addEventListener('input', onPaste);
    var sf = $('qaStationForm');
    if(sf) sf.addEventListener('submit', saveStation);
    document.querySelectorAll('.qa-tabs button').forEach(function(b){
      b.addEventListener('click', function(){ switchTab(b.dataset.tab); });
    });
    var bd = $('qaBackdrop');
    if(bd) bd.addEventListener('click', close);
  }
  init();
  return {open: open, close: close, save: save, savePaste: savePaste, clearPaste: clearPaste};
})();
window.QuickAdd = QuickAdd;

document.addEventListener('keydown', function(e){
  if(e.key === 'Escape'){ window.QuickAdd.close(); }
  if((e.ctrlKey || e.metaKey) && e.key === 'Enter'){
    var a = document.activeElement;
    if(a && a.closest && a.closest('#qaFillForm')){ e.preventDefault(); window.QuickAdd.save(false); }
    else if(a && a.closest && a.closest('#fillform')){ e.preventDefault(); var f = document.getElementById('fillform'); if(f) f.requestSubmit(); }
  }
  if(e.altKey && (e.key === 'n' || e.key === 'N')){ e.preventDefault(); window.QuickAdd.open('fill'); }
});
})();
</script>
</body>
</html>"""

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
<div><a class="btn sec" href="{{url_for('export_excel',**qs)}}">⬇ ส่งออก (ตามตัวกรอง)</a> <button type="button" class="btn" onclick="QuickAdd.open('station')">+ เพิ่มปั๊ม</button></div></div>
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
<form method="post" action="{{url_for('station_delete',sid=r.id)}}" style="display:inline" onsubmit="return confirm('ลบ {{r.name}} ?')"><button class="btn sm red">ลบ</button></form></td></tr>
{% else %}<tr><td colspan="12" class="empty">ไม่พบข้อมูล</td></tr>{% endfor %}</tbody></table></div>
<div class="pager">{% for p in range(1,pages+1) %}{% if p==page %}<span class="cur">{{p}}</span>
{% elif p==1 or p==pages or (p-page)|abs<=2 %}<a href="{{url_for('stations',page=p,**qs)}}">{{p}}</a>
{% elif (p-page)|abs==3 %}<span class="dots">…</span>{% endif %}{% endfor %}
<span class="dots muted">หน้า {{page}}/{{pages}}</span></div></div>{% endblock %}"""

FORM = r"""{% extends 'base' %}{% block body %}
<div class="page-head">
<h2>{{'เพิ่มปั๊มใหม่' if mode=='new' else 'แก้ไขข้อมูลปั๊ม'}}</h2>
<a class="btn sec" href="{{url_for('stations')}}">← กลับรายการ</a>
</div>
<form method="post" class="form-stack" autocomplete="off">
<section class="card">
<h3>⛽ ข้อมูลหลัก</h3>
<div class="form-grid">
<label class="field"><span>รหัส <em>*</em></span><input name="code" value="{{s.code}}" required autofocus placeholder="00626"></label>
<label class="field"><span>ชื่อปั๊ม-สาขา <em>*</em></span><input name="name" value="{{s.name}}" required></label>
<label class="field"><span>ชีต/กลุ่ม</span><input name="sheet" value="{{s.sheet}}" list="dl-sheet"></label>
<label class="field"><span>เครดิต</span><input name="credit" value="{{s.credit}}"></label>
<label class="field check"><input type="checkbox" name="fleetcard" {{'checked' if s.fleetcard}}><span>รับฟลีทการ์ด</span></label>
</div>
</section>
<section class="card">
<h3>📍 ที่อยู่</h3>
<div class="form-grid">
<label class="field full"><span>ที่อยู่</span><input name="address" value="{{s.address}}"></label>
<label class="field"><span>ตำบล/แขวง</span><input name="subdistrict" value="{{s.subdistrict}}"></label>
<label class="field"><span>อำเภอ/เขต</span><input name="district" value="{{s.district}}" list="dl-dist"></label>
<label class="field"><span>จังหวัด</span><input name="province" value="{{s.province}}" list="dl-prov"></label>
<label class="field"><span>รหัสไปรษณีย์ (5 หลัก)</span><input name="postcode" value="{{s.postcode}}" pattern="[0-9]{5}" maxlength="5" inputmode="numeric" title="ตัวเลข 5 หลัก"></label>
<label class="field"><span>เบอร์โทร</span><input name="phone" value="{{s.phone}}"></label>
</div>
</section>
<div class="qa-actions" style="background:none;border:0;padding:0">
<button class="btn">บันทึก</button>
<a class="btn sec" href="{{url_for('stations')}}">ยกเลิก</a>
<span class="hint">เคล็ดลับ: กดปุ่ม + บันทึกด่วน ที่มุมขวาล่างเพื่อเพิ่มปั๊มได้เร็วขึ้น</span>
</div>
</form>
<datalist id="dl-prov">{% for p in all_provinces %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="dl-dist">{% for p in districts %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="dl-sheet">{% for p in sheets %}<option value="{{p}}">{% endfor %}</datalist>
{% endblock %}"""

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

TPL = {"dashboard": DASH, "list": LIST, "form": FORM, "import": IMPORT}
app.jinja_loader = DictLoader({"base": BASE, **TPL})
app.jinja_env.loader = app.jinja_loader
import fuel  # noqa: E402
fuel.init_app(app, DB_PATH)

if __name__ == "__main__":
    init_db()
    app.run(host=os.environ.get("HOST", "127.0.0.1"),
            port=to_int(os.environ.get("PORT"), 5000),
            debug=os.environ.get("FLASK_DEBUG") == "1")