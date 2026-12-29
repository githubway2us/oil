#!/usr/bin/env python3
"""
fuel.py — โมดูล "รายการเติมก๊าซ" สำหรับ app.py
- บันทึก/แก้ไข/ลบ รายการเติม (เติมคนขับ ชื่อปั๊ม ประเภทชำระ จำนวนเงิน งวดเดือน เลขตั๋ว อัตโนมัติ)
- นำเข้าจาก Excel เดิม (ข้ามรายการซ้ำ) / ส่งออก Excel รูปแบบเดียวกับไฟล์เดิม
- สรุปยอดรายเดือน รายทะเบียนรถ รายปั๊ม / จัดการทะเบียนรถ-คนขับ
"""
import io
import re
import sqlite3
from datetime import date, datetime, time, timedelta

from flask import (Blueprint, current_app, flash, g, redirect,
                   render_template_string, request, send_file, url_for)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

bp = Blueprint("fuel", __name__, url_prefix="/fuel")

TH_MONTHS = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.",
             "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
PAY_LABEL = {1: "เงินสด", 2: "เครดิต"}
EXCEL_EPOCH = date(1899, 12, 30)
ERRORS = {"#N/A", "#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", "N/A", "-"}
CHECK_VALUES = {"ü", "✓", "✔", "√", "/", "p", "1", "true", "yes", "y", "x", "มี", "✅"}

FILL_FIELDS = ["period", "ticket_key", "ticket_date", "plate", "driver", "fill_date", "fill_time",
               "pump_code", "pump_name", "paytype", "order_no", "liters", "price", "amount",
               "tax_invoice", "company", "checked", "note", "source"]
# คำที่เจาะจงกว่าต้องมาก่อน (เช่น "วันที่คิดตั๋วทะเบียน" ก่อน "วันที่คิดตั๋ว")
FILL_HEADERS = [
    ("งวด", "period"), ("วันที่คิดตั๋วทะเบียน", "ticket_key"), ("วันที่คิดตั๋ว", "ticket_date"),
    ("ทะเบียน", "plate"), ("ชื่อคนขับ", "driver"), ("คนขับ", "driver"),
    ("วันที่เติม", "fill_date"), ("เวลา", "fill_time"), ("รหัสปั๊ม", "pump_code"),
    ("ชื่อปั๊ม", "pump_name"), ("เงินสด", "paytype"), ("เลขที่ใบสั่ง", "order_no"),
    ("จำนวนลิตร", "liters"), ("ราคา", "price"), ("จำนวนเงิน", "amount"),
    ("เลขที่ใบกำกับ", "tax_invoice"), ("บริษัท", "company"),
]
CAR_HEADERS = [("ทะเบียน", "plate"), ("ชื่อคนขับ", "driver"), ("คนขับ", "driver"),
               ("ลักษณะเชื้อเพลิง", "fuel"), ("เชื้อเพลิง", "fuel"),
               ("ชื่อบริษัท", "company"), ("บริษัท", "company"), ("จังหวัด", "province")]
PUMP_HEADERS = [("รหัส", "code"), ("ชื่อ", "name"), ("สถานะ", "paytype")]
EXPORT_HEADERS = ["งวดเดือน", "วันที่คิดตั๋วทะเบียนรถ", "วันที่คิดตั๋ว", "ทะเบียนรถ", "ชื่อคนขับรถ",
                  "วันที่เติม", "เวลา", "รหัสปั๊มก๊าซ", "ชื่อปั๊มก๊าซ", "เงินสด/1 เครดิต/2",
                  "เลขที่ใบสั่งเติมก๊าซ", "จำนวนลิตร", "ราคา:ลิตร", "จำนวนเงิน",
                  "เลขที่ใบกำกับภาษี", "บริษัท", "ตรวจ", "หมายเหตุ"]
SORTS = {"date": "fill_date", "ticket": "ticket_date", "plate": "plate",
         "pump": "pump_name", "liters": "liters", "amount": "amount"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS fills(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    period TEXT DEFAULT '', ticket_key TEXT DEFAULT '', ticket_date TEXT DEFAULT '',
    plate TEXT NOT NULL, driver TEXT DEFAULT '', fill_date TEXT NOT NULL, fill_time TEXT DEFAULT '',
    pump_code TEXT DEFAULT '', pump_name TEXT DEFAULT '', paytype INTEGER DEFAULT 0,
    order_no TEXT DEFAULT '', liters REAL DEFAULT 0, price REAL DEFAULT 0, amount REAL DEFAULT 0,
    tax_invoice TEXT DEFAULT '', company TEXT DEFAULT '', checked INTEGER DEFAULT 0,
    note TEXT DEFAULT '', source TEXT DEFAULT '',
    created_at TEXT DEFAULT CURRENT_TIMESTAMP, updated_at TEXT DEFAULT CURRENT_TIMESTAMP);
CREATE INDEX IF NOT EXISTS ix_fills_date ON fills(fill_date);
CREATE INDEX IF NOT EXISTS ix_fills_plate ON fills(plate);
CREATE INDEX IF NOT EXISTS ix_fills_period ON fills(period);
CREATE TABLE IF NOT EXISTS vehicles(
    plate TEXT PRIMARY KEY, driver TEXT DEFAULT '', fuel TEXT DEFAULT '',
    company TEXT DEFAULT '', province TEXT DEFAULT '');
CREATE TABLE IF NOT EXISTS pump_paytype(
    code TEXT PRIMARY KEY, name TEXT DEFAULT '', paytype INTEGER DEFAULT 0);
"""


# ----------------------------------------------------------------------------
# ตั้งค่า / ฐานข้อมูล
# ----------------------------------------------------------------------------
def init_app(app, db_path):
    app.config["DB_PATH"] = db_path
    con = sqlite3.connect(db_path)
    con.executescript(SCHEMA)
    con.commit()
    con.close()
    app.add_template_filter(th_date, "thdate")
    app.add_template_filter(th_period, "thperiod")
    app.add_template_filter(money, "money")
    app.jinja_env.globals["PAY_LABEL"] = PAY_LABEL
    app.register_blueprint(bp)


def db():
    if "db" not in g:  # ใช้การเชื่อมต่อเดียวกับ app.py (ปิดให้อัตโนมัติตอนจบ request)
        g.db = sqlite3.connect(current_app.config["DB_PATH"])
        g.db.row_factory = sqlite3.Row
    return g.db


# ----------------------------------------------------------------------------
# แปลงค่า
# ----------------------------------------------------------------------------
def to_int(v, default):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def blank(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return "" if s.upper() in ERRORS else s


def to_float(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = blank(v).replace(",", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return None


def to_date(v):
    """คืน date (ค.ศ.) จาก datetime / serial Excel / 'd/m/yyyy' (พ.ศ.หรือ ค.ศ.) / ISO"""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        if v.year > 2400:  # ไฟล์เดิมเก็บปี พ.ศ. ตรง ๆ เช่น 2569
            try:
                return v.replace(year=v.year - 543)
            except ValueError:
                return v.replace(year=v.year - 543, day=28)
        return v
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return to_date(EXCEL_EPOCH + timedelta(days=int(v))) if 1 < v < 2958466 else None
    s = blank(v)
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        y, mo, d = map(int, m.groups())
    else:
        m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", s)
        if not m:
            return None
        d, mo, y = map(int, m.groups())
        if y < 100:
            y += 2500
    if y > 2400:
        y -= 543
    try:
        return date(y, mo, d)
    except ValueError:
        return None


def iso(d):
    return d.isoformat() if d else ""


def to_time(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        v = v.time()
    if isinstance(v, time):
        return v.strftime("%H.%M")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return f"{float(v):05.2f}"
    s = blank(v).replace(":", ".")
    m = re.fullmatch(r"(\d{1,2})\.(\d{1,2})", s)
    return f"{int(m.group(1)):02d}.{m.group(2).ljust(2, '0')}" if m else s


def to_pay(v):
    f = to_float(v)
    return int(f) if f in (1.0, 2.0) else 0


def to_check(v):
    return 1 if blank(v).lower() in CHECK_VALUES else 0


def norm_code(v):
    s = blank(v)
    return s.zfill(5) if s.isdigit() else s


def ticket_key(ticket_iso, plate):
    """เลขตั๋วแบบไฟล์เดิม = serial วันที่ (ปี พ.ศ.) ต่อด้วยทะเบียน เช่น 24451370-8347"""
    if not ticket_iso or not plate:
        return ""
    try:
        y, m, d = map(int, ticket_iso.split("-"))
        return f"{(date(y + 543, m, d) - EXCEL_EPOCH).days}{plate}"
    except ValueError:
        return ""


def th_date(s):
    if not s:
        return ""
    try:
        y, m, d = map(int, str(s)[:10].split("-"))
    except ValueError:
        return s
    return f"{d}/{m}/{y + 543}"


def th_period(p):
    if not p or len(p) < 7:
        return p or ""
    y, m = int(p[:4]), int(p[5:7])
    return f"{TH_MONTHS[m - 1]}-{(y + 543) % 100:02d}"


def money(v, n=2):
    try:
        return f"{float(v):,.{n}f}"
    except (TypeError, ValueError):
        return ""


def be_dt(s):
    """วันที่สำหรับ Excel แบบไฟล์เดิม (ปี พ.ศ.)"""
    if not s:
        return None
    try:
        y, m, d = map(int, s[:10].split("-"))
        return datetime(y + 543, m, d)
    except ValueError:
        return th_date(s)


# ----------------------------------------------------------------------------
# ข้อมูลอ้างอิง / เติมค่าอัตโนมัติ
# ----------------------------------------------------------------------------
def lookups():
    c = db()
    cars = {r["plate"]: dict(r) for r in c.execute("SELECT * FROM vehicles")}
    pumps = {}
    try:
        for r in c.execute("SELECT code, name FROM stations"):
            pumps[r["code"]] = {"name": r["name"], "pay": 0}
    except sqlite3.OperationalError:
        pass
    for r in c.execute("SELECT code, name, paytype FROM pump_paytype"):
        p = pumps.setdefault(r["code"], {"name": r["name"], "pay": 0})
        p["pay"] = r["paytype"] or 0
        p["name"] = p["name"] or r["name"]
    return cars, pumps


def complete(rec, cars, pumps):
    car = cars.get(rec["plate"], {})
    rec["driver"] = rec["driver"] or car.get("driver", "")
    rec["company"] = rec["company"] or car.get("company", "")
    p = pumps.get(rec["pump_code"], {})
    rec["pump_name"] = rec["pump_name"] or p.get("name", "")
    rec["paytype"] = rec["paytype"] or p.get("pay", 0)
    rec["liters"], rec["price"] = rec["liters"] or 0, rec["price"] or 0
    if not rec["amount"] and rec["liters"] and rec["price"]:
        rec["amount"] = round(rec["liters"] * rec["price"], 2)
    rec["amount"] = rec["amount"] or 0
    rec["period"] = rec["fill_date"][:7] if rec["fill_date"] else ""
    rec["ticket_key"] = rec["ticket_key"] or ticket_key(rec["ticket_date"], rec["plate"])
    return rec


def dup_key(plate, fill_date, fill_time, liters):
    return (plate, fill_date, fill_time or "", round(float(liters or 0), 3))


def build_where(a):
    w, args = [], []
    q = (a.get("q") or "").strip()
    if q:
        w.append("(plate LIKE ? OR driver LIKE ? OR pump_code LIKE ? OR pump_name LIKE ? "
                 "OR order_no LIKE ? OR tax_invoice LIKE ? OR note LIKE ? OR ticket_key LIKE ?)")
        args += [f"%{q}%"] * 8
    for key, col in (("month", "period"), ("plate", "plate"), ("pump_code", "pump_code"),
                     ("company", "company")):
        if a.get(key):
            w.append(f"{col}=?"); args.append(a[key])
    if a.get("year"):
        w.append("substr(fill_date,1,4)=?"); args.append(a["year"])
    if a.get("dfrom"):
        w.append("fill_date>=?"); args.append(a["dfrom"])
    if a.get("dto"):
        w.append("fill_date<=?"); args.append(a["dto"])
    if a.get("pay") in ("0", "1", "2"):
        w.append("paytype=?"); args.append(int(a["pay"]))
    if a.get("checked") in ("0", "1"):
        w.append("checked=?"); args.append(int(a["checked"]))
    if a.get("mismatch"):
        w.append("ABS(amount-ROUND(liters*price,2))>1")
    return (("WHERE " + " AND ".join(w)) if w else ""), args


# ----------------------------------------------------------------------------
# รายการเติมก๊าซ
# ----------------------------------------------------------------------------
@bp.route("/")
def fills():
    a = request.args
    page = max(to_int(a.get("page"), 1), 1)
    per = to_int(a.get("per"), 50)
    per = per if per in (25, 50, 100, 200) else 50
    sort = a.get("sort", "date") if a.get("sort", "date") in SORTS else "date"
    d = "ASC" if a.get("dir") == "asc" else "DESC"
    w, args = build_where(a)
    c = db()
    tot = dict(c.execute(f"SELECT COUNT(*) n, COALESCE(SUM(liters),0) l, COALESCE(SUM(amount),0) m "
                         f"FROM fills {w}", args).fetchone())
    rows = c.execute(
        f"SELECT *, (ABS(amount-ROUND(liters*price,2))>1) AS bad FROM fills {w} "
        f"ORDER BY {SORTS[sort]} {d}, fill_date DESC, fill_time DESC, id DESC LIMIT ? OFFSET ?",
        args + [per, (page - 1) * per]).fetchall()
    months = [r[0] for r in c.execute(
        "SELECT DISTINCT period FROM fills WHERE period<>'' ORDER BY period DESC")]
    plates = [r[0] for r in c.execute("SELECT DISTINCT plate FROM fills ORDER BY plate")]
    pump_opts = [tuple(r) for r in c.execute(
        "SELECT pump_code, MAX(pump_name) FROM fills WHERE pump_code<>'' "
        "GROUP BY pump_code ORDER BY 2")]
    pages = max((tot["n"] + per - 1) // per, 1)
    base_qs = {k: v for k, v in a.items() if k != "page" and v}

    def sort_url(col):
        nd = "asc" if (sort == col and d == "DESC") else "desc"
        return url_for("fuel.fills", **{**base_qs, "sort": col, "dir": nd})

    arrow = lambda col: (" ▲" if d == "ASC" else " ▼") if sort == col else ""
    return render_template_string(
        T_LIST, rows=rows, tot=tot, f=a.to_dict(), months=months, plates=plates,
        pump_opts=pump_opts, page=page, pages=pages, per=per, qs=base_qs, sort=sort,
        dir=d.lower(), sort_url=sort_url, arrow=arrow, active="fuel")


def form_record(cars, pumps, source="บันทึกเอง"):
    f = request.form
    rec = {
        "period": "", "ticket_key": "",
        "ticket_date": iso(to_date(f.get("ticket_date"))),
        "plate": blank(f.get("plate")), "driver": blank(f.get("driver")),
        "fill_date": iso(to_date(f.get("fill_date"))), "fill_time": to_time(f.get("fill_time")),
        "pump_code": norm_code(f.get("pump_code")), "pump_name": blank(f.get("pump_name")),
        "paytype": to_pay(f.get("paytype")), "order_no": blank(f.get("order_no")),
        "liters": to_float(f.get("liters")), "price": to_float(f.get("price")),
        "amount": to_float(f.get("amount")), "tax_invoice": blank(f.get("tax_invoice")),
        "company": blank(f.get("company")), "checked": 1 if f.get("checked") else 0,
        "note": blank(f.get("note")), "source": source,
    }
    errors = []
    if not rec["plate"]:
        errors.append("กรุณากรอกทะเบียนรถ")
    if not rec["fill_date"]:
        errors.append("กรุณาระบุวันที่เติม")
    if not rec["liters"] or rec["liters"] <= 0:
        errors.append("จำนวนลิตรต้องมากกว่า 0")
    if not rec["price"] or rec["price"] <= 0:
        errors.append("ราคา/ลิตรต้องมากกว่า 0")
    return complete(rec, cars, pumps), errors


def save(rec, fid=None):
    c = db()
    vals = [rec[k] for k in FILL_FIELDS]
    if fid:
        sets = ",".join(f"{k}=?" for k in FILL_FIELDS)
        c.execute(f"UPDATE fills SET {sets}, updated_at=CURRENT_TIMESTAMP WHERE id=?", vals + [fid])
        return fid
    cur = c.execute(f"INSERT INTO fills({','.join(FILL_FIELDS)}) "
                    f"VALUES({','.join('?' * len(FILL_FIELDS))})", vals)
    return cur.lastrowid


def warn(rec, fid):
    calc = round(rec["liters"] * rec["price"], 2)
    if abs(rec["amount"] - calc) > 1:
        flash(f"⚠ จำนวนเงิน {money(rec['amount'])} ไม่ตรงกับ ลิตร × ราคา = {money(calc)}", "err")
    n = db().execute("SELECT COUNT(*) FROM fills WHERE plate=? AND fill_date=? AND fill_time=? "
                     "AND ABS(liters-?)<0.001 AND id<>?",
                     (rec["plate"], rec["fill_date"], rec["fill_time"], rec["liters"], fid)).fetchone()[0]
    if n:
        flash(f"⚠ พบรายการที่ ทะเบียน/วันที่/เวลา/ลิตร ตรงกันอีก {n} รายการ — ตรวจสอบว่าบันทึกซ้ำหรือไม่", "err")


def render_form(s, mode, cars, pumps, fid=None, back=""):
    s = {k: ("" if v is None else v) for k, v in s.items()}
    c = db()
    plates = sorted(set(cars) | {r[0] for r in c.execute("SELECT DISTINCT plate FROM fills")})
    companies = sorted({v["company"] for v in cars.values() if v.get("company")} |
                       {r[0] for r in c.execute("SELECT DISTINCT company FROM fills WHERE company<>''")})
    return render_template_string(T_FORM, s=s, mode=mode, fid=fid, cars=cars, pumps=pumps,
                                  plates=plates, companies=companies, back=back, active="fuel")


def safe_back(url):
    return url if url and url.startswith(request.host_url) else url_for("fuel.fills")


@bp.route("/new", methods=["GET", "POST"])
def fill_new():
    cars, pumps = lookups()
    if request.method == "POST":
        rec, errors = form_record(cars, pumps)
        if errors:
            for e in errors:
                flash(e, "err")
            return render_form(rec, "new", cars, pumps)
        fid = save(rec)
        warn(rec, fid)
        db().commit()
        flash(f"บันทึกการเติม {rec['plate']} {money(rec['liters'], 3)} ลิตร "
              f"{money(rec['amount'])} บาท แล้ว", "ok")
        if request.form.get("again"):
            return redirect(url_for("fuel.fill_new", plate=rec["plate"], fill_date=rec["fill_date"],
                                    ticket_date=rec["ticket_date"], price=rec["price"]))
        return redirect(url_for("fuel.fills"))
    a = request.args
    s = {k: "" for k in FILL_FIELDS}
    s.update(paytype=0, checked=0, plate=a.get("plate", ""), price=a.get("price", ""),
             ticket_date=a.get("ticket_date", ""),
             fill_date=a.get("fill_date") or date.today().isoformat())
    car = cars.get(s["plate"])
    if car:
        s["driver"], s["company"] = car["driver"], car["company"]
    return render_form(s, "new", cars, pumps)


@bp.route("/batch", methods=["GET", "POST"])
def fill_batch():
    cars, pumps = lookups()
    plates = sorted(set(cars) | {r[0] for r in db().execute("SELECT DISTINCT plate FROM fills")})
    keys = ("plate", "driver", "fill_date", "fill_time", "pump_code", "pump_name", "paytype",
            "order_no", "liters", "price", "amount", "tax_invoice", "company", "ticket_date", "note")
    rows, saved = [], False
    if request.method == "POST":
        cols = {k: request.form.getlist(k) for k in keys}
        rows = [{k: (cols[k][i] if i < len(cols[k]) else "") for k in keys}
                for i in range(len(cols["plate"]))]
        errors, records = [], []
        for i, r in enumerate(rows, 1):
            if not any(r[k].strip() for k in ("plate", "liters", "amount")):
                continue
            rec = {k: blank(r[k]) for k in keys}
            rec.update(period="", ticket_key="", source="บันทึกหลายรายการ",
                       checked=1 if request.form.get("checked") else 0,
                       fill_date=iso(to_date(r["fill_date"])), ticket_date=iso(to_date(r["ticket_date"])),
                       fill_time=to_time(r["fill_time"]), pump_code=norm_code(r["pump_code"]),
                       paytype=to_pay(r["paytype"]), liters=to_float(r["liters"]),
                       price=to_float(r["price"]), amount=to_float(r["amount"]))
            bad = [t for t, ok in (("ทะเบียน", rec["plate"]), ("วันที่เติม", rec["fill_date"]),
                                   ("ลิตร", (rec["liters"] or 0) > 0), ("ราคา/ลิตร", (rec["price"] or 0) > 0))
                   if not ok]
            if r["ticket_date"].strip() and not rec["ticket_date"]:
                bad.append("วันที่คิดตั๋ว")
            if bad:
                errors.append(f"บิลแถวที่ {i}: ตรวจสอบช่อง {', '.join(bad)}")
            else:
                records.append(complete(rec, cars, pumps))
        if not records and not errors:
            errors.append("กรุณากรอกอย่างน้อย 1 บิล")
        if errors:
            for e in errors:
                flash(e, "err")
        else:
            for rec in records:
                warn(rec, save(rec))
            db().commit()
            flash(f"บันทึกแล้ว {len(records)} บิล รวม {money(sum(r['amount'] for r in records))} บาท", "ok")
            return redirect(url_for("fuel.fill_batch", saved=1))
    else:
        saved = bool(request.args.get("saved"))
    return render_template_string(T_BATCH, cars=cars, pumps=pumps, plates=plates, rows=rows,
                                  saved=saved, active="fuel")


@bp.route("/<int:fid>/edit", methods=["GET", "POST"])
def fill_edit(fid):
    old = db().execute("SELECT * FROM fills WHERE id=?", (fid,)).fetchone()
    if not old:
        flash("ไม่พบรายการ", "err")
        return redirect(url_for("fuel.fills"))
    cars, pumps = lookups()
    if request.method == "POST":
        rec, errors = form_record(cars, pumps, source=old["source"])
        if errors:
            for e in errors:
                flash(e, "err")
            return render_form(rec, "edit", cars, pumps, fid, request.form.get("back", ""))
        save(rec, fid)
        warn(rec, fid)
        db().commit()
        flash("บันทึกการแก้ไขแล้ว", "ok")
        return redirect(safe_back(request.form.get("back")))
    return render_form(dict(old), "edit", cars, pumps, fid, request.referrer or "")


@bp.route("/<int:fid>/delete", methods=["POST"])
def fill_delete(fid):
    db().execute("DELETE FROM fills WHERE id=?", (fid,))
    db().commit()
    flash("ลบรายการแล้ว", "ok")
    return redirect(request.referrer or url_for("fuel.fills"))


@bp.route("/<int:fid>/toggle-check", methods=["POST"])
def toggle_check(fid):
    db().execute("UPDATE fills SET checked=1-checked, updated_at=CURRENT_TIMESTAMP WHERE id=?", (fid,))
    db().commit()
    return redirect(request.referrer or url_for("fuel.fills"))


@bp.route("/bulk", methods=["POST"])
def bulk():
    ids = [int(i) for i in request.form.getlist("ids") if i.isdigit()]
    action = request.form.get("action", "")
    if not ids:
        flash("ยังไม่ได้เลือกรายการ", "err")
        return redirect(request.referrer or url_for("fuel.fills"))
    c, ph = db(), ",".join("?" * len(ids))
    if action == "delete":
        c.execute(f"DELETE FROM fills WHERE id IN ({ph})", ids)
        flash(f"ลบ {len(ids)} รายการแล้ว", "ok")
    elif action in ("check_on", "check_off"):
        c.execute(f"UPDATE fills SET checked=?, updated_at=CURRENT_TIMESTAMP WHERE id IN ({ph})",
                  [1 if action == "check_on" else 0] + ids)
        note = request.form.get("bulk_note", "").strip()
        if note:
            c.execute(f"UPDATE fills SET note=? WHERE id IN ({ph})", [note] + ids)
        flash(f"อัปเดตสถานะตรวจ {len(ids)} รายการแล้ว", "ok")
    c.commit()
    return redirect(request.referrer or url_for("fuel.fills"))


# ----------------------------------------------------------------------------
# นำเข้า / ส่งออก
# ----------------------------------------------------------------------------
def norm_h(c):
    return re.sub(r"\s+", "", str(c or "")).lower()


def classify(rows):
    for i, row in enumerate(rows[:30]):
        hs = [norm_h(c) for c in row]
        if any("จำนวนลิตร" in h for h in hs) and any(h.startswith("ทะเบียน") for h in hs):
            return "fills", i, hs
        if any(h.startswith("ทะเบียน") for h in hs) and any("คนขับ" in h for h in hs):
            return "cars", i, hs
        if "รหัส" in hs and "สถานะ" in hs:
            return "pumps", i, hs
    return None, None, None


def map_headers(hs, table):
    m = {}
    for j, h in enumerate(hs):
        if not h:
            continue
        for key, field in table:
            if h.startswith(key) and field not in m.values():
                m[j] = field
                break
    return m


def note_columns(hs, mapped):
    """คอลัมน์ 'หมายเหตุ' + คอลัมน์หัวว่างข้าง ๆ (ช่องติ๊ก ✓ / วันที่ตรวจ)"""
    out = set()
    for j, h in enumerate(hs):
        if h.startswith("หมายเหตุ"):
            out.add(j)
            if j > 0 and not hs[j - 1] and (j - 1) not in mapped:
                out.add(j - 1)
            k = j + 1
            while k < len(hs) and not hs[k] and k - j <= 2:
                out.add(k); k += 1
    return sorted(out)


def pick(row, m):
    return {f: (row[j] if j < len(row) else None) for j, f in m.items()}


def do_import(file, replace=False):
    wb = load_workbook(file, data_only=True, read_only=True)
    sheets = []
    for ws in wb.worksheets:
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        sheets.append((ws.title, *classify(rows), rows))
    wb.close()
    if not any(s[1] for s in sheets):
        raise ValueError("ไม่พบชีตรายการเติมก๊าซ / ทะเบียนรถ / รหัสปั๊ม ในไฟล์นี้")
    c, report = db(), []

    # 1) ทะเบียนรถ/คนขับ และสถานะปั๊ม (ต้องนำเข้าก่อน เพื่อใช้เติมค่าอัตโนมัติ)
    for title, kind, i, hs, rows in sheets:
        if kind == "cars":
            m, n = map_headers(hs, CAR_HEADERS), 0
            for row in rows[i + 1:]:
                d = pick(row, m)
                plate = blank(d.get("plate"))
                if not plate:
                    continue
                c.execute("""INSERT INTO vehicles(plate,driver,fuel,company,province) VALUES(?,?,?,?,?)
                    ON CONFLICT(plate) DO UPDATE SET driver=excluded.driver, fuel=excluded.fuel,
                    company=excluded.company, province=excluded.province""",
                          (plate, blank(d.get("driver")), blank(d.get("fuel")),
                           blank(d.get("company")), blank(d.get("province"))))
                n += 1
            report.append({"sheet": title, "kind": "ทะเบียนรถ/คนขับ", "added": n, "dup": 0, "skipped": 0})
        elif kind == "pumps":
            m, n = map_headers(hs, PUMP_HEADERS), 0
            for row in rows[i + 1:]:
                d = pick(row, m)
                code = norm_code(d.get("code"))
                if not code:
                    continue
                c.execute("""INSERT INTO pump_paytype(code,name,paytype) VALUES(?,?,?)
                    ON CONFLICT(code) DO UPDATE SET name=excluded.name, paytype=excluded.paytype""",
                          (code, blank(d.get("name")), to_pay(d.get("paytype"))))
                n += 1
            report.append({"sheet": title, "kind": "สถานะปั๊ม (เงินสด/เครดิต)", "added": n, "dup": 0, "skipped": 0})

    # 2) รายการเติมก๊าซ
    if replace:
        c.execute("DELETE FROM fills")
    cars, pumps = lookups()
    keys = {dup_key(*r) for r in c.execute("SELECT plate, fill_date, fill_time, liters FROM fills")}
    sql = f"INSERT INTO fills({','.join(FILL_FIELDS)}) VALUES({','.join('?' * len(FILL_FIELDS))})"
    for title, kind, i, hs, rows in sheets:
        if kind != "fills":
            if kind is None:
                report.append({"sheet": title, "kind": "ข้าม (ไม่รู้จักรูปแบบชีต)", "added": 0, "dup": 0, "skipped": 0})
            continue
        m = map_headers(hs, FILL_HEADERS)
        ncols = note_columns(hs, m)
        batch, dup, skipped = [], 0, 0
        for row in rows[i + 1:]:
            d = pick(row, m)
            rec = {
                "period": "", "ticket_key": blank(d.get("ticket_key")),
                "ticket_date": iso(to_date(d.get("ticket_date"))),
                "plate": blank(d.get("plate")), "driver": blank(d.get("driver")),
                "fill_date": iso(to_date(d.get("fill_date"))), "fill_time": to_time(d.get("fill_time")),
                "pump_code": norm_code(d.get("pump_code")), "pump_name": blank(d.get("pump_name")),
                "paytype": to_pay(d.get("paytype")), "order_no": blank(d.get("order_no")),
                "liters": to_float(d.get("liters")), "price": to_float(d.get("price")),
                "amount": to_float(d.get("amount")), "tax_invoice": blank(d.get("tax_invoice")),
                "company": blank(d.get("company")), "checked": 0, "note": "", "source": title,
            }
            notes = []
            for j in ncols:
                v = row[j] if j < len(row) else None
                if v is None:
                    continue
                if isinstance(v, (datetime, date)):
                    notes.append(th_date(iso(to_date(v))))
                elif to_check(v):
                    rec["checked"] = 1
                elif blank(v):
                    notes.append(blank(v))
            rec["note"] = " ".join(notes)
            if not rec["plate"] or not rec["fill_date"] or not rec["liters"]:
                if rec["plate"] or rec["liters"]:
                    skipped += 1
                continue
            complete(rec, cars, pumps)
            k = dup_key(rec["plate"], rec["fill_date"], rec["fill_time"], rec["liters"])
            if k in keys:
                dup += 1
                continue
            keys.add(k)
            batch.append([rec[f] for f in FILL_FIELDS])
        c.executemany(sql, batch)
        report.append({"sheet": title, "kind": "รายการเติมก๊าซ", "added": len(batch), "dup": dup, "skipped": skipped})
    c.commit()
    added = sum(r["added"] for r in report if r["kind"] == "รายการเติมก๊าซ")
    dups = sum(r["dup"] for r in report)
    flash(f"นำเข้ารายการเติมใหม่ {added:,} รายการ / ซ้ำ (ข้าม) {dups:,} รายการ", "ok")
    return report


@bp.route("/import", methods=["GET", "POST"])
def import_fills():
    report = None
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename.lower().endswith(".xlsx"):
            flash("กรุณาเลือกไฟล์ .xlsx", "err")
        else:
            try:
                report = do_import(f, replace=bool(request.form.get("replace")))
            except Exception as e:  # noqa
                db().rollback()
                flash(f"นำเข้าไม่สำเร็จ: {e}", "err")
    return render_template_string(T_IMPORT, report=report, active="fuel")


@bp.route("/export")
def export_fills():
    w, args = build_where(request.args)
    rows = db().execute(f"SELECT * FROM fills {w} ORDER BY fill_date, fill_time, id", args).fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "ก๊าซเติมจริง"
    ws.append(EXPORT_HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    colors = {1: PatternFill("solid", fgColor="9BDCF5"), 2: PatternFill("solid", fgColor="F8CBAD")}
    for r in rows:
        ws.append([th_period(r["period"]), r["ticket_key"], be_dt(r["ticket_date"]), r["plate"],
                   r["driver"], be_dt(r["fill_date"]), r["fill_time"], r["pump_code"], r["pump_name"],
                   r["paytype"] or "", r["order_no"], r["liters"], r["price"], r["amount"],
                   r["tax_invoice"], r["company"], "✓" if r["checked"] else "", r["note"]])
        n = ws.max_row
        ws.cell(n, 3).number_format = ws.cell(n, 6).number_format = "d/m/yyyy"
        ws.cell(n, 12).number_format = "#,##0.000"
        ws.cell(n, 13).number_format = "0.00"
        ws.cell(n, 14).number_format = "#,##0.00"
        if r["paytype"] in colors:
            ws.cell(n, 16).fill = colors[r["paytype"]]
    last = ws.max_row
    if rows:
        ws.append(["รวม"] + [""] * 10 + [f"=SUM(L2:L{last})", "", f"=SUM(N2:N{last})"])
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True)
        ws.cell(ws.max_row, 12).number_format = "#,##0.000"
        ws.cell(ws.max_row, 14).number_format = "#,##0.00"
    for col, wd in zip("ABCDEFGHIJKLMNOPQR", (10, 18, 12, 11, 14, 12, 8, 10, 28, 10, 14, 12, 10, 13, 16, 28, 6, 18)):
        ws.column_dimensions[col].width = wd
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:R{last}"
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"fills_{datetime.now():%Y%m%d_%H%M}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ----------------------------------------------------------------------------
# สรุปยอด
# ----------------------------------------------------------------------------
@bp.route("/summary")
def summary():
    a = request.args
    w, args = build_where(a)
    c = db()
    k = dict(c.execute(f"""SELECT COUNT(*) n, COALESCE(SUM(liters),0) l, COALESCE(SUM(amount),0) m,
        COALESCE(SUM(CASE WHEN paytype=1 THEN amount END),0) cash,
        COALESCE(SUM(CASE WHEN paytype=2 THEN amount END),0) credit,
        COALESCE(SUM(checked=0),0) unchecked,
        COALESCE(SUM(ABS(amount-ROUND(liters*price,2))>1),0) bad,
        COUNT(DISTINCT plate) cars, COUNT(DISTINCT pump_code) pumps FROM fills {w}""", args).fetchone())
    months = [dict(r) for r in c.execute(f"""SELECT period, COUNT(*) n, COALESCE(SUM(liters),0) l,
        COALESCE(SUM(amount),0) m, COALESCE(SUM(CASE WHEN paytype=1 THEN amount END),0) cash,
        COALESCE(SUM(CASE WHEN paytype=2 THEN amount END),0) credit
        FROM fills {w} GROUP BY period ORDER BY period""", args)]
    by_plate = [dict(r) for r in c.execute(f"""SELECT plate, MAX(driver) driver, MAX(company) company,
        COUNT(*) n, COALESCE(SUM(liters),0) l, COALESCE(SUM(amount),0) m, MAX(fill_date) last
        FROM fills {w} GROUP BY plate ORDER BY m DESC""", args)]
    by_pump = [dict(r) for r in c.execute(f"""SELECT pump_code, MAX(pump_name) name, COUNT(*) n,
        COALESCE(SUM(liters),0) l, COALESCE(SUM(amount),0) m
        FROM fills {w} GROUP BY pump_code ORDER BY m DESC LIMIT 15""", args)]
    return render_template_string(
        T_SUMMARY, k=k, months=months, by_plate=by_plate, by_pump=by_pump,
        mx_m=max([r["m"] for r in months] + [1]), mx_p=max([r["m"] for r in by_pump] + [1]),
        years=[r[0] for r in c.execute(
            "SELECT DISTINCT substr(fill_date,1,4) FROM fills WHERE fill_date<>'' ORDER BY 1 DESC")],
        plates=[r[0] for r in c.execute("SELECT DISTINCT plate FROM fills ORDER BY plate")],
        companies=[r[0] for r in c.execute(
            "SELECT DISTINCT company FROM fills WHERE company<>'' ORDER BY company")],
        f=a.to_dict(), qs={x: v for x, v in a.items() if v},
        now=datetime.now().strftime("%d/%m/%Y %H:%M"), active="fuelsum")


# ----------------------------------------------------------------------------
# ทะเบียนรถ / คนขับ
# ----------------------------------------------------------------------------
@bp.route("/cars", methods=["GET", "POST"])
def cars():
    c = db()
    if request.method == "POST":
        v = {k: blank(request.form.get(k)) for k in ("plate", "driver", "fuel", "company", "province")}
        if not v["plate"]:
            flash("กรุณากรอกทะเบียนรถ", "err")
        else:
            c.execute("""INSERT INTO vehicles(plate,driver,fuel,company,province) VALUES(?,?,?,?,?)
                ON CONFLICT(plate) DO UPDATE SET driver=excluded.driver, fuel=excluded.fuel,
                company=excluded.company, province=excluded.province""",
                      (v["plate"], v["driver"], v["fuel"], v["company"], v["province"]))
            c.execute("UPDATE fills SET driver=? WHERE plate=? AND driver=''", (v["driver"], v["plate"]))
            c.execute("UPDATE fills SET company=? WHERE plate=? AND company=''", (v["company"], v["plate"]))
            c.commit()
            flash(f"บันทึกทะเบียน {v['plate']} แล้ว", "ok")
        return redirect(url_for("fuel.cars"))
    a = request.args
    s = c.execute("SELECT * FROM vehicles WHERE plate=?", (a.get("plate", ""),)).fetchone()
    s = dict(s) if s else {"plate": a.get("plate", ""), "driver": a.get("driver", ""),
                           "fuel": "ก๊าซ", "company": a.get("company", ""), "province": ""}
    rows = [dict(r) for r in c.execute("""SELECT v.*, COUNT(f.id) n, COALESCE(SUM(f.liters),0) l,
        COALESCE(SUM(f.amount),0) m, MAX(f.fill_date) last
        FROM vehicles v LEFT JOIN fills f ON f.plate=v.plate GROUP BY v.plate ORDER BY v.plate""")]
    orphans = [dict(r) for r in c.execute("""SELECT plate, MAX(driver) driver, MAX(company) company,
        COUNT(*) n FROM fills WHERE plate NOT IN (SELECT plate FROM vehicles)
        GROUP BY plate ORDER BY plate""")]
    return render_template_string(T_CARS, s=s, rows=rows, orphans=orphans, active="cars")


@bp.route("/cars/delete", methods=["POST"])
def car_delete():
    plate = request.form.get("plate", "")
    db().execute("DELETE FROM vehicles WHERE plate=?", (plate,))
    db().commit()
    flash(f"ลบทะเบียน {plate} แล้ว (รายการเติมเดิมยังอยู่)", "ok")
    return redirect(url_for("fuel.cars"))


# ----------------------------------------------------------------------------
# Templates (ใช้ CSS/JS จาก base ของ app.py)
# ----------------------------------------------------------------------------
STYLE = r"""<style>
.co{display:inline-block;padding:2px 8px;border-radius:6px;color:#1f2937;white-space:nowrap}
.co1{background:#9bdcf5}.co2{background:#f8cbad}
table.fills th,table.fills td{padding:6px 8px;font-size:14px;white-space:nowrap}
</style>"""

T_LIST = r"""{% extends 'base' %}{% block body %}""" + STYLE + r"""
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;flex-wrap:wrap;gap:8px">
<h2 style="margin:0">รายการเติมก๊าซ <span class="muted" style="font-size:15px">({{'{:,}'.format(tot.n)}} รายการ)</span></h2>
<div><a class="btn" href="{{url_for('fuel.fill_batch')}}">＋ ลงบิลหลายใบ</a> <a class="btn sec" href="{{url_for('fuel.import_fills')}}">⬆ นำเข้า Excel</a>
<a class="btn sec" href="{{url_for('fuel.export_fills', **qs)}}">⬇ ส่งออก (ตามตัวกรอง)</a>
<a class="btn" href="{{url_for('fuel.fill_new')}}">+ บันทึกการเติม</a></div></div>

<div class="grid g4" style="margin-bottom:16px">
 <div class="card kpi"><div class="l">จำนวนครั้ง</div><div class="v">{{'{:,}'.format(tot.n)}}</div></div>
 <div class="card kpi"><div class="l">ลิตรรวม</div><div class="v">{{tot.l|money}}</div></div>
 <div class="card kpi"><div class="l">จำนวนเงินรวม (บาท)</div><div class="v" style="color:var(--pri)">{{tot.m|money}}</div></div>
 <div class="card kpi"><div class="l">ราคาเฉลี่ย/ลิตร</div><div class="v">{{(tot.m/tot.l)|money if tot.l else '0.00'}}</div></div>
</div>

<div class="card"><form class="filters" method="get">
<input type="search" name="q" value="{{f.q}}" placeholder="ค้นหา ทะเบียน / คนขับ / ปั๊ม / ใบสั่ง / ใบกำกับ" style="min-width:250px">
<select name="month"><option value="">ทุกงวด</option>{% for m in months %}<option value="{{m}}" {{'selected' if m==f.month}}>{{m|thperiod}}</option>{% endfor %}</select>
<select name="plate"><option value="">ทุกทะเบียน</option>{% for p in plates %}<option {{'selected' if p==f.plate}}>{{p}}</option>{% endfor %}</select>
<select name="pump_code" style="max-width:220px"><option value="">ทุกปั๊ม</option>{% for c,n in pump_opts %}<option value="{{c}}" {{'selected' if c==f.pump_code}}>{{c}} {{n}}</option>{% endfor %}</select>
<select name="pay"><option value="">ชำระ: ทั้งหมด</option><option value="1" {{'selected' if f.pay=='1'}}>เงินสด</option><option value="2" {{'selected' if f.pay=='2'}}>เครดิต</option><option value="0" {{'selected' if f.pay=='0'}}>ไม่ระบุ</option></select>
<select name="checked"><option value="">ตรวจ: ทั้งหมด</option><option value="1" {{'selected' if f.checked=='1'}}>ตรวจแล้ว ✓</option><option value="0" {{'selected' if f.checked=='0'}}>ยังไม่ตรวจ</option></select>
<label class="muted">จาก <input type="date" name="dfrom" value="{{f.dfrom}}"></label>
<label class="muted">ถึง <input type="date" name="dto" value="{{f.dto}}"></label>
<label><input type="checkbox" name="mismatch" value="1" {{'checked' if f.mismatch}}> เงินไม่ตรง ลิตร×ราคา</label>
<select name="per">{% for n in (25,50,100,200) %}<option value="{{n}}" {{'selected' if n==per}}>{{n}} แถว/หน้า</option>{% endfor %}</select>
{% if f.year %}<input type="hidden" name="year" value="{{f.year}}">{% endif %}
{% if f.company %}<input type="hidden" name="company" value="{{f.company}}">{% endif %}
<input type="hidden" name="sort" value="{{sort}}"><input type="hidden" name="dir" value="{{dir}}">
<button class="btn">ค้นหา</button><a class="btn sec" href="{{url_for('fuel.fills')}}">ล้างตัวกรอง</a></form>

<form id="bulk" method="post" action="{{url_for('fuel.bulk')}}"></form>
<div class="bulk noprint"><b>ที่เลือก:</b>
<input form="bulk" name="bulk_note" placeholder="หมายเหตุ (ไม่บังคับ) เช่น 20/7/2569" style="padding:4px 8px">
<button class="btn sm sec" form="bulk" name="action" value="check_on">✓ ตรวจแล้ว</button>
<button class="btn sm sec" form="bulk" name="action" value="check_off">– ยังไม่ตรวจ</button>
<button class="btn sm red" form="bulk" name="action" value="delete" onclick="return confirm('ลบรายการที่เลือกทั้งหมด?')">ลบ</button></div>

<div class="scroll"><table class="fills"><thead><tr><th><input type="checkbox" id="selall"></th>
<th>งวดเดือน</th><th><a href="{{sort_url('ticket')}}">วันที่คิดตั๋ว{{arrow('ticket')}}</a></th>
<th><a href="{{sort_url('plate')}}">ทะเบียนรถ{{arrow('plate')}}</a></th><th>คนขับ</th>
<th><a href="{{sort_url('date')}}">วันที่เติม{{arrow('date')}}</a></th><th>เวลา</th><th>รหัสปั๊ม</th>
<th><a href="{{sort_url('pump')}}">ชื่อปั๊มก๊าซ{{arrow('pump')}}</a></th><th>ชำระ</th><th>ใบสั่งเติม</th>
<th class="num"><a href="{{sort_url('liters')}}">ลิตร{{arrow('liters')}}</a></th><th class="num">ราคา/ลิตร</th>
<th class="num"><a href="{{sort_url('amount')}}">จำนวนเงิน{{arrow('amount')}}</a></th>
<th>ใบกำกับภาษี</th><th>บริษัท</th><th>ตรวจ</th><th>หมายเหตุ</th><th class="noprint"></th></tr></thead><tbody>
{% for r in rows %}<tr>
<td><input type="checkbox" class="rowchk" form="bulk" name="ids" value="{{r.id}}"></td>
<td>{{r.period|thperiod}}</td>
<td>{{r.ticket_date|thdate}}<div class="muted" style="font-size:11px">{{r.ticket_key}}</div></td>
<td><a href="{{url_for('fuel.fills', plate=r.plate)}}">{{r.plate}}</a></td><td>{{r.driver}}</td>
<td>{{r.fill_date|thdate}}</td><td>{{r.fill_time}}</td><td>{{r.pump_code}}</td><td>{{r.pump_name}}</td>
<td>{{r.paytype or '-'}} <span class="muted">{{PAY_LABEL.get(r.paytype, '')}}</span></td><td>{{r.order_no}}</td>
<td class="num">{{r.liters|money(3)}}</td><td class="num">{{r.price|money}}</td>
<td class="num">{{r.amount|money}}{% if r.bad %} <span class="tag" title="ลิตร × ราคา = {{(r.liters*r.price)|money}}">≠</span>{% endif %}</td>
<td>{{r.tax_invoice}}</td><td>{% if r.company %}<span class="co co{{r.paytype}}">{{r.company}}</span>{% endif %}</td>
<td><form method="post" action="{{url_for('fuel.toggle_check', fid=r.id)}}"><button class="fleet" title="คลิกเพื่อสลับ">{{'✓' if r.checked else '–'}}</button></form></td>
<td>{{r.note}}</td>
<td class="noprint"><a class="btn sm sec" href="{{url_for('fuel.fill_edit', fid=r.id)}}">แก้ไข</a>
<form method="post" action="{{url_for('fuel.fill_delete', fid=r.id)}}" style="display:inline" onsubmit="return confirm('ลบรายการนี้?')"><button class="btn sm red">ลบ</button></form></td></tr>
{% else %}<tr><td colspan="19" class="empty">ยังไม่มีรายการ — <a href="{{url_for('fuel.fill_new')}}">บันทึกการเติม</a> หรือ <a href="{{url_for('fuel.import_fills')}}">นำเข้าจาก Excel</a></td></tr>{% endfor %}</tbody>
<tfoot><tr><td colspan="11">รวมตามตัวกรอง ({{'{:,}'.format(tot.n)}} รายการ)</td><td class="num">{{tot.l|money(3)}}</td><td></td><td class="num">{{tot.m|money}}</td><td colspan="5"></td></tr></tfoot></table></div>
<div class="pager">{% for p in range(1,pages+1) %}{% if p==page %}<span class="cur">{{p}}</span>
{% elif p==1 or p==pages or (p-page)|abs<=2 %}<a href="{{url_for('fuel.fills',page=p,**qs)}}">{{p}}</a>
{% elif (p-page)|abs==3 %}<span class="dots">…</span>{% endif %}{% endfor %}
<span class="dots muted">หน้า {{page}}/{{pages}}</span></div></div>{% endblock %}"""


T_BATCH = r"""{% extends 'base' %}{% block body %}
<style>#grid{min-width:1650px}#grid td,#grid th{padding:3px}#grid input,#grid select{width:100%;padding:6px;border-radius:4px}
#grid tbody tr{animation:open .2s}#grid input.bad{border-color:var(--bad);background:#dc262622}#grid tr:focus-within td{background:var(--soft)}
#tool{position:sticky;top:0;z-index:5;background:var(--bg);display:flex;gap:8px;flex-wrap:wrap;align-items:center;padding:8px 0}#tot{margin-left:auto;font-size:18px;font-weight:700}</style>
<h2 style="margin:0">ลงบิลเติมก๊าซหลายใบ</h2>
<form method="post" id="bf" autocomplete="off">
<div id="tool"><button class="btn">บันทึกทั้งหมด (Ctrl+S)</button><button type="button" class="btn sec" id="add">เพิ่มบิล (Ctrl+Enter)</button>
<button type="button" class="btn sec" id="dup">คัดลอกบิล (Ctrl+D)</button><label><input type="checkbox" name="checked"> ตรวจแล้ว</label><span id="tot"></span></div>
<div class="card scroll" style="padding:8px"><table id="grid"><thead><tr></tr></thead><tbody></tbody></table></div></form>
<p class="muted">Enter = ช่องถัดไป, ↑↓ = เปลี่ยนแถว, วางข้อมูลจาก Excel ได้หลายแถว วันที่พิมพ์แค่ “5” หรือ “5/12” ได้ (ระบบเติมเดือน/ปีให้) มีจำนวนเงินกับราคาแต่ไม่มีลิตร ระบบคำนวณลิตรให้</p>
<datalist id="pl">{% for p in plates %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="pu">{% for c,p in pumps|dictsort %}<option value="{{c}}">{{p.name}}</option>{% endfor %}</datalist>
<script>(()=>{const CARS={{cars|tojson}},PUMPS={{pumps|tojson}},OLD={{rows|tojson}},SAVED={{saved|tojson}},KEY='fuelDraft';
const C=[['plate','ทะเบียน *',120],['fill_date','วันที่เติม *',105],['fill_time','เวลา',70],['pump_code','รหัสปั๊ม',85],['pump_name','ชื่อปั๊ม',190],['paytype','ชำระ',90],['order_no','ใบสั่งเติม',100],['liters','ลิตร *',90],['price','ราคา/ลิตร *',80],['amount','จำนวนเงิน',100],['tax_invoice','ใบกำกับ',110],['ticket_date','วันที่คิดตั๋ว',105],['driver','คนขับ',140],['company','บริษัท',140],['note','หมายเหตุ',150]];
const F=document.getElementById('bf'),B=F.querySelector('tbody'),H=F.querySelector('thead tr');
H.innerHTML='<th>#</th>'+C.map(c=>'<th style="width:'+c[2]+'px">'+c[1]+'</th>').join('');
const el=(r,k)=>r.querySelector('[name="'+k+'"]'),n=v=>parseFloat(String(v).replace(/,/g,''))||0,rows=()=>[...B.rows];
const data=r=>Object.fromEntries(C.map(c=>[c[0],el(r,c[0]).value]));
const now=new Date(),today=now.getDate()+'/'+(now.getMonth()+1)+'/'+(now.getFullYear()+543);
function make(d,after){const r=document.createElement('tr');r.innerHTML='<td class="no muted"></td>'+C.map(([k])=>'<td>'+(k==='paytype'?'<select name="paytype"><option value="0">-</option><option value="1">เงินสด</option><option value="2">เครดิต</option></select>':'<input name="'+k+'"'+(k==='plate'?' list="pl"':k==='pump_code'?' list="pu"':'')+'>')+'</td>').join('');
 C.forEach(([k])=>{if(d[k])el(r,k).value=d[k]});el(r,'amount').dataset.auto=d.amount?'':'1';B.insertBefore(r,after?after.nextSibling:null);return r}
function total(){let l=0,m=0,k=0;rows().forEach((r,i)=>{r.cells[0].textContent=i+1;const a=n(el(r,'amount').value),q=n(el(r,'liters').value);if(q||a){k++;l+=q;m+=a}});
 document.getElementById('tot').textContent=k+' บิล  '+l.toLocaleString('th-TH',{maximumFractionDigits:3})+' ลิตร  '+m.toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:2})+' บาท';
 try{localStorage.setItem(KEY,JSON.stringify(rows().map(data).filter(d=>d.plate||d.liters||d.amount)))}catch(e){}}
function next(after,full){const s=after||B.lastElementChild,d=s?data(s):{};const r=make(full?d:{fill_date:d.fill_date||today,ticket_date:d.ticket_date,price:d.price},s);total();el(r,'plate').focus();return r}
function calc(r,k){const a=el(r,'amount'),l=el(r,'liters'),p=n(el(r,'price').value);if(k==='amount')a.dataset.auto=a.value?'':'1';
 if(k==='amount'&&p&&!l.value&&n(a.value)){l.value=(n(a.value)/p).toFixed(3)}else if(k!=='amount'&&a.dataset.auto&&p&&n(l.value))a.value=(n(l.value)*p).toFixed(2);
 a.classList.toggle('bad',!!(p&&n(l.value)&&Math.abs(n(a.value)-n(l.value)*p)>1))}
F.addEventListener('input',e=>{const r=e.target.closest('#grid tbody tr');if(!r)return;e.target.classList.remove('bad');if(['liters','price','amount'].includes(e.target.name))calc(r,e.target.name);total()});
F.addEventListener('change',e=>{const t=e.target,r=t.closest('#grid tbody tr');if(!r)return;let v=t.value.trim();
 if(t.name==='plate'&&CARS[v]){el(r,'driver').value=CARS[v].driver||'';el(r,'company').value=CARS[v].company||''}
 if(t.name==='pump_code'){if(/^\d+$/.test(v))v=t.value=v.padStart(5,'0');const p=PUMPS[v];if(p){el(r,'pump_name').value=p.name||'';if(p.pay)el(r,'paytype').value=p.pay}}
 if(t.name.endsWith('_date')&&/^\d{1,2}(\/\d{1,2})?$/.test(v)){const p=v.split('/');t.value=p[0]+'/'+(p[1]||now.getMonth()+1)+'/'+(now.getFullYear()+543)}
 if((t.name==='paytype'||t.name==='pump_code')&&el(r,'paytype').value==='1'&&!el(r,'order_no').value)el(r,'order_no').value='fleet card';total()});
F.addEventListener('keydown',e=>{const t=e.target,r=t.closest('#grid tbody tr');if(!r)return;const k=t.name;
 if(e.key==='Enter'){e.preventDefault();if(e.ctrlKey)return next(r);const a=[...r.querySelectorAll('input,select')],j=a.indexOf(t)+1;
  if(j<a.length)a[j].focus();else r.nextElementSibling?el(r.nextElementSibling,'plate').focus():next(r)}
 else if((e.key==='ArrowUp'||e.key==='ArrowDown')&&t.tagName==='INPUT'&&!t.list){e.preventDefault();const o=e.key==='ArrowUp'?r.previousElementSibling:r.nextElementSibling;if(o)el(o,k).focus()}});
document.addEventListener('keydown',e=>{if(!(e.ctrlKey||e.metaKey))return;const r=document.activeElement.closest('#grid tbody tr');
 if(e.code==='KeyS'){e.preventDefault();F.requestSubmit()}if(e.code==='KeyD'&&r){e.preventDefault();next(r,true)}});
F.addEventListener('paste',e=>{const t=e.target,txt=e.clipboardData.getData('text').replace(/\r/g,'').replace(/\n+$/,'');let r=t.closest('#grid tbody tr');if(!r||!/[\t\n]/.test(txt))return;e.preventDefault();
 const s=C.findIndex(c=>c[0]===t.name);txt.split('\n').forEach((line,i)=>{if(i)r=r.nextElementSibling||make({},r);line.split('\t').forEach((v,j)=>{const c=C[s+j];if(!c)return;const x=el(r,c[0]);
  x.value=c[0]==='paytype'?(/1|สด/.test(v)?'1':/2|เครดิต/.test(v)?'2':'0'):v.trim();x.dispatchEvent(new Event('input',{bubbles:true}));x.dispatchEvent(new Event('change',{bubbles:true}))})})});
B.addEventListener('contextmenu',e=>{if(e.shiftKey)return;const r=e.target.closest('tr');e.preventDefault();showMenu(e.clientX,e.clientY,[
 ['แทรกบิลใหม่ด้านล่าง',()=>next(r)],['คัดลอกบิลนี้',()=>next(r,true)],
 ['ใช้ค่าจากแถวบน (ช่องนี้)',()=>{const p=r.previousElementSibling,k=e.target.name;if(p&&k){e.target.value=el(p,k).value;['input','change'].forEach(v=>e.target.dispatchEvent(new Event(v,{bubbles:true})))}}],
 ['ล้างแถวนี้',()=>{r.querySelectorAll('input').forEach(i=>i.value='');el(r,'amount').dataset.auto='1';total()}],
 ['ลบแถวนี้',()=>{r.remove();if(!B.rows.length)make({fill_date:today});total()}]])});
document.getElementById('add').onclick=()=>next();
document.getElementById('dup').onclick=()=>next(B.lastElementChild,true);
F.addEventListener('submit',e=>{let first;rows().forEach(r=>{if(!['plate','liters','amount'].some(k=>el(r,k).value))return;
 ['plate','fill_date','liters','price'].forEach(k=>{const x=el(r,k);if(!x.value.trim()){x.classList.add('bad');first=first||x}})});if(first){e.preventDefault();first.focus()}});
let d=OLD;try{if(SAVED)localStorage.removeItem(KEY);else if(!d.length)d=JSON.parse(localStorage.getItem(KEY))||[]}catch(e){}
(d.length?d:[{fill_date:today},{fill_date:today},{fill_date:today}]).forEach(x=>make(x));total();el(B.rows[0],'plate').focus()})();</script>{% endblock %}"""


T_FORM = r"""{% extends 'base' %}{% block body %}
<h2>{{'บันทึกการเติมก๊าซ' if mode=='new' else 'แก้ไขรายการเติมก๊าซ'}}</h2>
<div class="card"><form method="post" class="form" id="fillform" autocomplete="off">
<input type="hidden" name="back" value="{{back}}">
<label>ทะเบียนรถ *<input name="plate" value="{{s.plate}}" list="dl-plate" required autofocus></label>
<label>ชื่อคนขับรถ<input name="driver" value="{{s.driver}}"></label>
<label>วันที่เติม *<input type="date" name="fill_date" value="{{s.fill_date}}" required></label>
<label>เวลา (ชม.นาที เช่น 12.32)<input name="fill_time" value="{{s.fill_time}}" placeholder="12.32"></label>
<label>วันที่คิดตั๋ว<input type="date" name="ticket_date" value="{{s.ticket_date}}"></label>
<label>บริษัท<input name="company" value="{{s.company}}" list="dl-company"></label>
<label>รหัสปั๊มก๊าซ<input name="pump_code" value="{{s.pump_code}}" list="dl-pump" placeholder="เช่น 00377 หรือ 377"></label>
<label>ชื่อปั๊มก๊าซ<input name="pump_name" value="{{s.pump_name}}"></label>
<label>เงินสด/1 เครดิต/2<select name="paytype"><option value="0">- ไม่ระบุ -</option>
<option value="1" {{'selected' if s.paytype==1}}>1 = เงินสด</option><option value="2" {{'selected' if s.paytype==2}}>2 = เครดิต</option></select></label>
<label>เลขที่ใบสั่งเติมก๊าซ<input name="order_no" value="{{s.order_no}}" placeholder="เช่น 042/4128 หรือ fleet card"></label>
<label>จำนวนลิตร *<input type="number" step="0.001" min="0" name="liters" value="{{s.liters}}" required></label>
<label>ราคา/ลิตร *<input type="number" step="0.01" min="0" name="price" value="{{s.price}}" required></label>
<label>จำนวนเงิน (คำนวณให้อัตโนมัติ แก้ไขได้)<input type="number" step="0.01" name="amount" value="{{s.amount}}"><span id="calc" class="muted"></span></label>
<label>เลขที่ใบกำกับภาษี<input name="tax_invoice" value="{{s.tax_invoice}}"></label>
<label class="full">หมายเหตุ<input name="note" value="{{s.note}}" placeholder="เช่น วันที่ตรวจ 20/7/2569"></label>
<label class="full" style="flex-direction:row;align-items:center;gap:8px;color:var(--ink)"><input type="checkbox" name="checked" {{'checked' if s.checked}}> ตรวจสอบแล้ว (✓)</label>
{% if mode=='edit' and s.ticket_key %}<p class="full muted" style="margin:0">เลขตั๋ว: {{s.ticket_key}} · งวด {{s.period|thperiod}} · ที่มา: {{s.source}}</p>{% endif %}
<datalist id="dl-plate">{% for p in plates %}<option value="{{p}}">{{cars[p].driver if p in cars else ''}}</option>{% endfor %}</datalist>
<datalist id="dl-company">{% for p in companies %}<option value="{{p}}">{% endfor %}</datalist>
<datalist id="dl-pump">{% for c,p in pumps|dictsort %}<option value="{{c}}">{{p.name}}</option>{% endfor %}</datalist>
<div class="full"><button class="btn">บันทึก</button>
{% if mode=='new' %}<button class="btn sec" name="again" value="1">บันทึกและเพิ่มรายการต่อ</button>{% endif %}
<a class="btn sec" href="{{url_for('fuel.fills')}}">ยกเลิก</a></div></form></div>
<script>
(()=>{const CARS={{cars|tojson}},PUMPS={{pumps|tojson}};
const F=document.getElementById('fillform'),E=n=>F.elements[n];
let touched={{'true' if mode=='edit' else 'false'}};
function calc(){const l=parseFloat(E('liters').value),p=parseFloat(E('price').value),out=document.getElementById('calc');
  if(isNaN(l)||isNaN(p)){out.textContent='';return}
  const v=l*p;if(!touched||!E('amount').value)E('amount').value=v.toFixed(2);
  const diff=Math.abs(parseFloat(E('amount').value)-v);
  out.textContent='ลิตร × ราคา = '+v.toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:2})+(diff>1?'  ⚠ ไม่ตรงกับจำนวนเงิน':'')}
function pay(){if(E('paytype').value==='1'&&!E('order_no').value)E('order_no').value='fleet card'}
['liters','price'].forEach(n=>E(n).addEventListener('input',calc));
E('amount').addEventListener('input',()=>{touched=true;calc()});
E('plate').addEventListener('change',()=>{const c=CARS[E('plate').value.trim()];
  if(c){if(c.driver)E('driver').value=c.driver;if(c.company)E('company').value=c.company}});
E('pump_code').addEventListener('change',()=>{let v=E('pump_code').value.trim();
  if(/^\d+$/.test(v)){v=v.padStart(5,'0');E('pump_code').value=v}
  const p=PUMPS[v];if(p){E('pump_name').value=p.name||'';if(p.pay){E('paytype').value=String(p.pay);pay()}}});
E('paytype').addEventListener('change',pay);calc();})();
</script>{% endblock %}"""

T_IMPORT = r"""{% extends 'base' %}{% block body %}
<h2>นำเข้ารายการเติมก๊าซจาก Excel</h2>
<div class="card"><p>อัปโหลดไฟล์ <b>รายการเติมก๊าซ ปี 2569.xlsx</b> ได้ทั้งไฟล์ ระบบจะแยกชีตให้อัตโนมัติ</p>
<ul><li><b>ชีตรายการเติม</b> (มีคอลัมน์ ทะเบียนรถ + จำนวนลิตร) เช่น "ก๊าซเติมจริง 69", "70-8364", "บม.8778"</li>
<li><b>ชีตทะเบียนรถและชื่อคนขับ</b>: ใช้เติมชื่อคนขับและบริษัทให้อัตโนมัติ</li>
<li><b>ชีตรหัสปั๊ม</b> (คอลัมน์ สถานะ): ประเภทชำระเริ่มต้นของปั๊ม 1 = เงินสด / 2 = เครดิต</li></ul>
<p class="muted">รายการที่ทะเบียน + วันที่เติม + เวลา + ลิตร ตรงกับที่มีอยู่แล้วจะถูกข้าม จึงนำเข้าไฟล์เดิมซ้ำได้โดยข้อมูลไม่เบิ้ล ·
แถว #N/A หรือแถวที่ไม่มีลิตรจะถูกข้าม · ช่องติ๊ก ✓ ข้างหมายเหตุจะนำเข้าเป็น "ตรวจแล้ว"</p>
<form method="post" enctype="multipart/form-data">
<label class="drop" id="drop"><input type="file" name="file" accept=".xlsx" required style="display:none">
<div style="font-size:34px">📥</div><div>ลากไฟล์มาวางที่นี่ หรือคลิกเพื่อเลือกไฟล์ (.xlsx)</div>
<div id="fname" style="margin-top:8px;font-weight:600"></div></label>
<div class="filters" style="margin-top:14px"><label><input type="checkbox" name="replace"> ลบรายการเติมก๊าซเดิมทั้งหมดก่อนนำเข้า</label>
<button class="btn">นำเข้า</button></div></form></div>
{% if report %}<div class="card" style="margin-top:16px"><h3>ผลการนำเข้าแต่ละชีต</h3>
<table><thead><tr><th>ชีต</th><th>ประเภท</th><th class="num">นำเข้า</th><th class="num">ซ้ำ (ข้าม)</th><th class="num">ข้อมูลไม่ครบ (ข้าม)</th></tr></thead><tbody>
{% for x in report %}<tr><td>{{x.sheet}}</td><td>{{x.kind}}</td><td class="num">{{'{:,}'.format(x.added)}}</td><td class="num">{{'{:,}'.format(x.dup)}}</td><td class="num">{{'{:,}'.format(x.skipped)}}</td></tr>{% endfor %}</tbody></table>
<p><a class="btn" href="{{url_for('fuel.fills')}}">ดูรายการเติม →</a> <a class="btn sec" href="{{url_for('fuel.summary')}}">ดูสรุปยอด →</a></p></div>{% endif %}
{% endblock %}"""

T_SUMMARY = r"""{% extends 'base' %}{% block body %}
<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;flex-wrap:wrap;gap:8px">
<h2 style="margin:0">สรุปยอดเติมก๊าซ</h2><span class="muted">ข้อมูล ณ {{now}}</span></div>
<form class="filters card" method="get" style="padding:12px 16px"><b>ตัวกรอง:</b>
<select name="year" onchange="this.form.submit()"><option value="">ทุกปี</option>{% for y in years %}<option value="{{y}}" {{'selected' if y==f.year}}>{{y|int + 543}}</option>{% endfor %}</select>
<select name="plate" onchange="this.form.submit()"><option value="">ทุกทะเบียน</option>{% for p in plates %}<option {{'selected' if p==f.plate}}>{{p}}</option>{% endfor %}</select>
<select name="company" onchange="this.form.submit()"><option value="">ทุกบริษัท</option>{% for p in companies %}<option {{'selected' if p==f.company}}>{{p}}</option>{% endfor %}</select>
<select name="pay" onchange="this.form.submit()"><option value="">ชำระ: ทั้งหมด</option><option value="1" {{'selected' if f.pay=='1'}}>เงินสด</option><option value="2" {{'selected' if f.pay=='2'}}>เครดิต</option></select>
{% if qs %}<a class="btn sec" href="{{url_for('fuel.summary')}}">ล้างตัวกรอง</a>{% endif %}
<span style="flex:1"></span>
<a class="btn sec" href="{{url_for('fuel.export_fills', **qs)}}">⬇ ส่งออก Excel</a>
<button type="button" class="btn sec" onclick="window.print()">🖨 พิมพ์ / PDF</button></form>

{% if not k.n %}<div class="card empty" style="margin-top:16px">ยังไม่มีข้อมูล — <a href="{{url_for('fuel.import_fills')}}">นำเข้าจาก Excel</a></div>{% else %}
<div class="grid g4" style="margin-top:16px">
 <div class="card kpi"><div class="l">จำนวนเงินรวม (บาท)</div><div class="v" style="color:var(--pri)">{{k.m|money}}</div><div class="s">{{'{:,}'.format(k.n)}} ครั้ง</div></div>
 <div class="card kpi"><div class="l">ลิตรรวม</div><div class="v">{{k.l|money}}</div><div class="s">เฉลี่ย {{(k.l/k.n)|money}} ลิตร/ครั้ง</div></div>
 <div class="card kpi"><div class="l">ราคาเฉลี่ย/ลิตร</div><div class="v">{{(k.m/k.l)|money if k.l else '0.00'}}</div><div class="s">{{k.cars}} คัน · {{k.pumps}} ปั๊ม</div></div>
 <div class="card kpi"><div class="l">เฉลี่ยต่อคัน (บาท)</div><div class="v">{{(k.m/k.cars)|money if k.cars else '0.00'}}</div><div class="s">ตามตัวกรอง</div></div>
 <div class="card kpi"><div class="l">เงินสด (1)</div><div class="v" style="color:var(--ok)">{{k.cash|money}}</div><div class="s">{{(100*k.cash/k.m)|round(1) if k.m else 0}}%</div></div>
 <div class="card kpi"><div class="l">เครดิต (2)</div><div class="v" style="color:var(--warn)">{{k.credit|money}}</div><div class="s">{{(100*k.credit/k.m)|round(1) if k.m else 0}}%</div></div>
 <div class="card kpi"><div class="l">ยังไม่ตรวจ</div><div class="v">{{'{:,}'.format(k.unchecked)}}</div><div class="s"><a href="{{url_for('fuel.fills', checked='0', **qs)}}">ดูรายการ →</a></div></div>
 <div class="card kpi"><div class="l">เงินไม่ตรง ลิตร×ราคา</div><div class="v" style="color:var(--bad)">{{k.bad}}</div><div class="s"><a href="{{url_for('fuel.fills', mismatch=1, **qs)}}">ดูรายการ →</a></div></div>
</div>

<div class="card" style="margin-top:16px"><h3>ยอดเงินรายเดือน</h3>
<p class="muted" style="margin:-6px 0 8px;font-size:13px"><span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:var(--ok)"></span> เงินสด &nbsp;<span style="display:inline-block;width:10px;height:10px;border-radius:3px;background:var(--pri)"></span> เครดิต/อื่น ๆ</p>
{% for r in months %}<div class="bar" title="{{r.period|thperiod}}: {{r.m|money}} บาท"><div class="n">{{r.period|thperiod}}</div>
<div class="t"><i style="width:{{100*r.m/mx_m}}%"><b style="width:{{100*r.cash/r.m if r.m else 0}}%"></b></i></div><div class="c" style="width:120px">{{r.m|money}}</div></div>{% endfor %}
<div class="scroll" style="margin-top:12px"><table class="sortable"><thead><tr><th>งวด</th><th class="num">ครั้ง</th><th class="num">ลิตร</th><th class="num">เงินสด</th><th class="num">เครดิต</th><th class="num">รวมเงิน</th><th class="num">เฉลี่ย/ลิตร</th></tr></thead><tbody>
{% for r in months %}<tr><td><a href="{{url_for('fuel.fills', month=r.period, **qs)}}">{{r.period|thperiod}}</a></td><td class="num">{{r.n}}</td><td class="num">{{r.l|money}}</td><td class="num">{{r.cash|money}}</td><td class="num">{{r.credit|money}}</td><td class="num">{{r.m|money}}</td><td class="num">{{(r.m/r.l)|money if r.l else ''}}</td></tr>{% endfor %}</tbody>
<tfoot><tr><td>รวม</td><td class="num">{{'{:,}'.format(k.n)}}</td><td class="num">{{k.l|money}}</td><td class="num">{{k.cash|money}}</td><td class="num">{{k.credit|money}}</td><td class="num">{{k.m|money}}</td><td class="num">{{(k.m/k.l)|money if k.l else ''}}</td></tr></tfoot></table></div></div>

<div class="grid g2" style="margin-top:16px">
 <div class="card"><h3>สรุปรายทะเบียนรถ</h3><div class="scroll"><table class="sortable"><thead><tr><th>ทะเบียน</th><th>คนขับ</th><th class="num">ครั้ง</th><th class="num">ลิตร</th><th class="num">เงิน</th><th>เติมล่าสุด</th></tr></thead><tbody>
 {% for r in by_plate %}<tr><td><a href="{{url_for('fuel.fills', plate=r.plate)}}">{{r.plate}}</a></td><td>{{r.driver}}</td><td class="num">{{r.n}}</td><td class="num">{{r.l|money}}</td><td class="num">{{r.m|money}}</td><td class="muted">{{r.last|thdate}}</td></tr>{% endfor %}</tbody></table></div></div>
 <div class="card"><h3>ปั๊มที่ยอดสูงสุด (Top 15)</h3>
 {% for r in by_pump %}<div class="bar" title="{{r.pump_code}} {{r.name}}: {{r.n}} ครั้ง {{r.l|money}} ลิตร"><div class="n">{{r.name or r.pump_code or '(ไม่ระบุ)'}}</div>
 <div class="t"><i style="width:{{100*r.m/mx_p}}%;background:#8b5cf6"></i></div><div class="c" style="width:120px">{{r.m|money}}</div></div>{% endfor %}</div>
</div>{% endif %}{% endblock %}"""

T_CARS = r"""{% extends 'base' %}{% block body %}
<h2>ทะเบียนรถ / คนขับ</h2>
<div class="card"><h3>เพิ่ม / แก้ไขรถ</h3><form method="post" class="form">
<label>ทะเบียนรถ *<input name="plate" value="{{s.plate}}" required></label>
<label>ชื่อคนขับ<input name="driver" value="{{s.driver}}"></label>
<label>ลักษณะเชื้อเพลิง<input name="fuel" value="{{s.fuel}}"></label>
<label>ชื่อบริษัท<input name="company" value="{{s.company}}"></label>
<label>จังหวัด<input name="province" value="{{s.province}}"></label>
<div class="full"><button class="btn">บันทึก</button> <a class="btn sec" href="{{url_for('fuel.cars')}}">ล้างฟอร์ม</a>
<span class="muted">ถ้าทะเบียนซ้ำจะอัปเดตข้อมูลเดิม และเติมชื่อคนขับ/บริษัทให้รายการเติมที่ยังว่าง</span></div></form></div>

{% if orphans %}<div class="card" style="margin-top:16px"><h3>ทะเบียนในรายการเติมที่ยังไม่ได้ลงทะเบียน ({{orphans|length}})</h3>
{% for o in orphans %}<a class="tag b" href="{{url_for('fuel.cars', plate=o.plate, driver=o.driver, company=o.company)}}">+ {{o.plate}} {{o.driver}} ({{o.n}})</a> {% endfor %}</div>{% endif %}

<div class="card" style="margin-top:16px"><div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px">
<h3 style="margin:0">รถทั้งหมด ({{rows|length}} คัน)</h3><input type="search" placeholder="ค้นหา..." data-filter="#cartbl"></div>
<div class="scroll" style="margin-top:10px"><table class="sortable" id="cartbl"><thead><tr><th>ทะเบียน</th><th>คนขับ</th><th>เชื้อเพลิง</th><th>บริษัท</th><th>จังหวัด</th><th class="num">ครั้ง</th><th class="num">ลิตร</th><th class="num">เงิน</th><th>เติมล่าสุด</th><th class="noprint"></th></tr></thead><tbody>
{% for r in rows %}<tr><td><a href="{{url_for('fuel.fills', plate=r.plate)}}">{{r.plate}}</a></td><td>{{r.driver}}</td><td>{{r.fuel}}</td><td>{{r.company}}</td><td>{{r.province}}</td>
<td class="num">{{r.n}}</td><td class="num">{{r.l|money}}</td><td class="num">{{r.m|money}}</td><td class="muted">{{r.last|thdate}}</td>
<td class="noprint" style="white-space:nowrap"><a class="btn sm sec" href="{{url_for('fuel.cars', plate=r.plate)}}">แก้ไข</a>
<a class="btn sm sec" href="{{url_for('fuel.fill_new', plate=r.plate)}}">+ เติม</a>
<form method="post" action="{{url_for('fuel.car_delete')}}" style="display:inline" onsubmit="return confirm('ลบทะเบียน {{r.plate}} ?')"><input type="hidden" name="plate" value="{{r.plate}}"><button class="btn sm red">ลบ</button></form></td></tr>
{% else %}<tr><td colspan="10" class="empty">ยังไม่มีข้อมูลรถ — นำเข้าไฟล์ Excel ที่เมนูรายการเติมก๊าซ</td></tr>{% endfor %}</tbody></table></div></div>
{% endblock %}"""