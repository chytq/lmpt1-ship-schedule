"""
LNG Vessel Schedule — Web App
รัน:  python app.py   แล้วเปิด  http://localhost:5000
เครื่องอื่นในวงเดียวกันเปิดได้ที่  http://<IP เครื่องนี้>:5000
"""
import io
import json
import os
import secrets
from calendar import month_name, Calendar
from datetime import date, datetime
from functools import wraps
from pathlib import Path

from flask import (Flask, render_template, request, redirect,
                   url_for, send_file, flash, session, abort, jsonify)

import core

BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
UPLOAD_DIR.mkdir(exist_ok=True)

# ─── ไฟล์ Excel ต้นทาง ───────────────────────────────────────────────────────
# ไฟล์เป้าหมายอยู่บน SharePoint ของทีม OneOps:
#   https://pttgrp.sharepoint.com/sites/LNGOperation-OneOps-MO/
#       Shared%20Documents/Work%20plan%20for%20LO%20OneOps.xlsm
#
# openpyxl อ่านจาก URL https:// ตรง ๆ ไม่ได้ ต้องให้ OneDrive sync ไลบรารีลงเครื่อง
# ก่อน แล้วอ่านจาก path ในเครื่องแทน โค้ดข้างล่างจะไล่หาไฟล์ในโฟลเดอร์ sync ให้เอง
# พอ sync เสร็จก็ใช้งานได้ทันทีโดยไม่ต้องแก้โค้ด
SHAREPOINT_URL = ("https://pttgrp.sharepoint.com/sites/LNGOperation-OneOps-MO/"
                  "Shared%20Documents/Work%20plan%20for%20LO%20OneOps.xlsm")
ONEOPS_FILENAME = "Work plan for LO OneOps.xlsm"

# ไฟล์เดิม ใช้ต่อไปก่อนจนกว่าไฟล์ OneOps จะ sync ลงเครื่อง
LEGACY_EXCEL = Path(r"C:\Users\lng660008\OneDrive - PTT GROUP\Work plan for LO.xlsm")

# โฟลเดอร์ที่ OneDrive เอาไลบรารี SharePoint มาวาง (ชื่อโฟลเดอร์ต่างกันไปตามวิธี sync)
SYNC_ROOTS = [Path.home() / "PTT GROUP", Path.home() / "OneDrive - PTT GROUP"]

DEFAULT_SHEET = os.environ.get("DEFAULT_SHEET", "Sheet1")
ALLOWED_EXT = {".xlsx", ".xlsm", ".xls"}

_oneops_cache: dict = {}


def find_oneops_excel():
    """หาไฟล์ OneOps ที่ OneDrive sync ลงเครื่อง (None ถ้ายังไม่ได้ sync)

    ไม่ฟันธง path ตายตัว เพราะชื่อโฟลเดอร์ขึ้นกับว่ากด "Sync" หรือ
    "Add shortcut to OneDrive" จึงค้นหาจากชื่อไฟล์แทน
    """
    hit = _oneops_cache.get("path")
    if hit is not None and Path(hit).exists():
        return Path(hit)
    for root in SYNC_ROOTS:
        if not root.is_dir():
            continue
        for pattern in (ONEOPS_FILENAME,
                        f"*/{ONEOPS_FILENAME}",
                        f"*/*/{ONEOPS_FILENAME}"):
            try:
                for p in root.glob(pattern):
                    if p.is_file():
                        _oneops_cache["path"] = str(p)
                        return p
            except OSError:
                continue
    _oneops_cache.pop("path", None)
    return None


def resolve_default_excel():
    """ลำดับ: env var -> ไฟล์ OneOps ที่ sync แล้ว -> ไฟล์เดิม"""
    env = os.environ.get("DEFAULT_EXCEL")
    if env:
        return Path(env)
    found = find_oneops_excel()
    if found is not None:
        return found
    return LEGACY_EXCEL


# ค่า ณ ตอนเริ่มโปรแกรม — excel_source() จะเรียก resolve ใหม่ทุกครั้ง
# เผื่อ sync เสร็จระหว่างที่โปรแกรมกำลังทำงานอยู่
DEFAULT_EXCEL = resolve_default_excel()

# ─── โหมดข้อมูลตัวอย่าง (สำหรับ dev เท่านั้น) ──────────────────────────────
# ข้อมูลสมมติอยู่แยกโฟลเดอร์ sample/ และจะถูกใช้ก็ต่อเมื่อตั้ง USE_SAMPLE=1
# เท่านั้น — ห้าม fallback มาเองเด็ดขาด ไม่งั้นถ้าไฟล์จริงหายไปชั่วคราว
# ระบบอาจเผลอเอาข้อมูลปลอมขึ้นเว็บสาธารณะ
SAMPLE_DIR = BASE_DIR / "sample"
SAMPLE_EXCEL = SAMPLE_DIR / "sample_work_plan.xlsx"
USE_SAMPLE = os.environ.get("USE_SAMPLE", "").strip().lower() in ("1", "true", "yes", "on")

# ─── CO Card.xlsm — ต้นทางจริงของตัวเลขขนถ่าย/เวลา ──────────────────────────
# Work plan ดึงคอลัมน์ M, Q, R, Y, Z, AF-AJ มาด้วยสูตรลิงก์ข้ามไฟล์ ซึ่งรีเฟรช
# เฉพาะตอนเปิดด้วย Excel บนเครื่องแล้วเซฟ เราจึงอ่านจาก CO Card ตรง ๆ แทน
# (รายละเอียดคอลัมน์อยู่ที่ core.COCARD_COLS)
COCARD_FILENAME = "CO Card.xlsm"

_cocard_cache: dict = {}


def find_cocard():
    """หา CO Card.xlsm ที่ OneDrive sync ลงเครื่อง (None ถ้ายังไม่เจอ)"""
    hit = _cocard_cache.get("path")
    if hit is not None and Path(hit).exists():
        return Path(hit)
    for root in SYNC_ROOTS:
        if not root.is_dir():
            continue
        for pattern in (COCARD_FILENAME,
                        f"*/{COCARD_FILENAME}",
                        f"*/*/{COCARD_FILENAME}"):
            try:
                for q in root.glob(pattern):
                    if q.is_file():
                        _cocard_cache["path"] = str(q)
                        return q
            except OSError:
                continue
    _cocard_cache.pop("path", None)
    return None


def cocard_source():
    """path ของ CO Card ที่จะเอามาทับ — None แปลว่าไม่ต้องทับ

    โหมดข้อมูลตัวอย่างไม่ใช้ CO Card เพราะเลข cargo คนละชุดกัน
    """
    if USE_SAMPLE:
        return None
    env = os.environ.get("DEFAULT_COCARD")
    if env:
        q = Path(env)
        return q if q.exists() else None
    return find_cocard()

# รหัสผ่านหน้า admin (สำหรับอัปโหลด Excel)
# ลำดับ: env var ADMIN_PASSWORD -> ไฟล์ .admin_password -> สุ่มใหม่แล้วเก็บไว้
# ไฟล์ .admin_password อยู่ใน .gitignore จึงไม่หลุดขึ้น GitHub
PASSWORD_FILE = BASE_DIR / ".admin_password"


def _load_admin_password():
    env = os.environ.get("ADMIN_PASSWORD")
    if env:
        return env
    if PASSWORD_FILE.exists():
        pw = PASSWORD_FILE.read_text(encoding="utf-8").strip()
        if pw:
            return pw
    pw = secrets.token_urlsafe(9)
    PASSWORD_FILE.write_text(pw, encoding="utf-8")
    return pw


ADMIN_PASSWORD = _load_admin_password()
MAX_UPLOAD_MB = 25

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "lng-vessel-schedule")
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024


def admin_required(view):
    """หน้าไหนใส่ decorator นี้ ต้อง login ก่อนถึงเข้าได้"""
    @wraps(view)
    def wrapper(*args, **kwargs):
        if not session.get("is_admin"):
            return redirect(url_for("admin_login", next=request.path))
        return view(*args, **kwargs)
    return wrapper


# ─── โหมด snapshot (build โดยไม่ต้องมีไฟล์ Excel) ───────────────────────────
# ตั้ง USE_SNAPSHOT=1 แล้วเว็บจะอ่านเรือจาก data/vessels.json แทน Excel
# ใช้ตอนรันบน GitHub ซึ่งแตะไฟล์บน SharePoint ไม่ได้ (ดู core.save_snapshot)
SNAPSHOT_FILE = BASE_DIR / "data" / "vessels.json"
USE_SNAPSHOT = os.environ.get("USE_SNAPSHOT", "").strip().lower() in ("1", "true", "yes", "on")

_snap_cache: dict = {}


def snapshot_source():
    """ไฟล์ snapshot ที่จะใช้แทน Excel — None ถ้าไม่ได้อยู่ในโหมดนี้"""
    if not USE_SNAPSHOT:
        return None
    return SNAPSHOT_FILE if SNAPSHOT_FILE.exists() else None


def snapshot_data():
    """(by_year, meta) จาก snapshot — None ถ้าไม่ได้อยู่ในโหมดนี้"""
    p = snapshot_source()
    if p is None:
        return None
    st = p.stat()
    key = (str(p), st.st_mtime_ns, st.st_size)
    hit = _snap_cache.get(key)
    if hit is None:
        _snap_cache.clear()
        hit = _snap_cache[key] = core.load_snapshot(p)
    return hit


def get_vessels(excel, sheet, year, months):
    """เรือของปี `year` เฉพาะเดือนใน `months` — อ่านจาก snapshot ถ้าเปิดโหมดนั้น

    คืนรูปแบบเดียวกับ core.load_vessels คือ (vessels, skipped)
    """
    snap = snapshot_data()
    if snap is None:
        return core.load_vessels(excel, sheet, year, months,
                                 cocard_path=cocard_source())
    want = set(months)
    rows = [dict(v) for v in snap[0].get(year, []) if v.get("month") in want]
    rows.sort(key=lambda v: (v["month"], v["day"]))
    return rows, []


def excel_source():
    """คืน (path, kind) โดย kind เป็นหนึ่งใน 'sample' | 'upload' | 'real' | None

    ถ้า USE_SAMPLE=1 จะใช้ข้อมูลตัวอย่างเท่านั้น ไม่แตะข้อมูลจริงเลย
    ถ้าไม่ตั้ง จะไม่มีทางหยิบข้อมูลตัวอย่างมาใช้โดยบังเอิญ
    """
    if USE_SAMPLE:
        if SAMPLE_EXCEL.exists():
            return SAMPLE_EXCEL, "sample"
        return None, None
    uploads = sorted(UPLOAD_DIR.glob("latest.*"))
    if uploads:
        return uploads[0], "upload"
    path = resolve_default_excel()          # resolve ใหม่ทุกครั้ง เผื่อเพิ่ง sync เสร็จ
    if path.exists():
        return path, "real"
    return None, None


def find_excel():
    return excel_source()[0]


_years_cache: dict = {}


def year_choices(excel, sheet):
    """ปีที่มีข้อมูลจริงในไฟล์ + ปีปัจจุบันเสมอ
    (cache ไว้ตาม mtime ของไฟล์ จะได้ไม่ต้องเปิด workbook ใหม่ทุก request)"""
    now_year = datetime.now().year
    snap = snapshot_data()
    if snap is not None:
        return sorted(set(snap[0]) | {now_year})
    if excel is None:
        return [now_year]
    key = (str(excel), excel.stat().st_mtime, sheet)
    if key not in _years_cache:
        try:
            years = core.available_years(excel, sheet)
        except Exception:
            years = []
        _years_cache.clear()
        _years_cache[key] = sorted(set(years) | {now_year})
    return _years_cache[key]


HOLIDAY_FILE = BASE_DIR / "holidays.json"
_holiday_cache: dict = {}


def holidays_for(year, month):
    """{วันที่: ชื่อวันหยุด} ของเดือนนั้น — ว่างถ้าไม่มีข้อมูลปีนั้น

    อ่านจาก holidays.json และ cache ตาม mtime จะได้แก้ไฟล์แล้วเห็นผลทันที
    โดยไม่ต้องรีสตาร์ท
    """
    try:
        key = HOLIDAY_FILE.stat().st_mtime
    except OSError:
        return {}
    if _holiday_cache.get("key") != key:
        try:
            raw = json.loads(HOLIDAY_FILE.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            raw = {}
        _holiday_cache.clear()
        _holiday_cache["key"] = key
        _holiday_cache["data"] = raw

    year_map = (_holiday_cache.get("data") or {}).get(str(year)) or {}
    out = {}
    for k, name in year_map.items():
        try:
            m, d = (int(x) for x in str(k).split("-"))
        except ValueError:
            continue
        if m == month:
            out[d] = name
    return out


def next_vessel_period():
    """(ปี, เดือน) ของเรือลำถัดไปที่ยังไม่ถึงวัน

    ใช้เป็นเดือนตั้งต้นของหน้าเว็บ พอเรือลำสุดท้ายของเดือนผ่านไปแล้ว
    หน้าแรกจะข้ามไปเดือนถัดไปเอง ถ้าไม่เหลือเรือข้างหน้าคืน None
    """
    now = datetime.now()
    today = now.date()
    excel = find_excel()
    if excel is None:
        return None
    for y in [y for y in year_choices(excel, DEFAULT_SHEET) if y >= now.year]:
        try:
            vessels, _ = get_vessels(excel, DEFAULT_SHEET, y, range(1, 13))
        except Exception:
            return None
        for v in vessels:                      # เรียงตาม (เดือน, วัน) มาแล้ว
            try:
                d = date(y, v["month"], v["day"])
            except ValueError:
                continue
            if d >= today:
                return y, v["month"]
    return None


def get_period():
    now = datetime.now()
    # ไม่ได้ระบุเดือน/ปีมา -> ใช้เดือนของเรือลำถัดไป ไม่ใช่เดือนปัจจุบันตรง ๆ
    nxt = None
    if "month" not in request.args and "year" not in request.args:
        nxt = next_vessel_period()
    dy, dm = nxt if nxt else (now.year, now.month)

    try: month = int(request.args.get("month", dm))
    except ValueError: month = dm
    try: year = int(request.args.get("year", dy))
    except ValueError: year = dy
    month = min(max(month, 1), 12)
    sheet = (request.args.get("sheet") or DEFAULT_SHEET).strip() or DEFAULT_SHEET
    return month, year, sheet


@app.route("/")
def index():
    return _calendar_page(pub=True)


@app.route("/staff")
def staff():
    # หน้าเต็ม (มี shipper/ปริมาณ) ล็อกด้วยรหัสผ่านฝั่งเบราว์เซอร์
    return _calendar_page(pub=False)


def _calendar_page(pub):
    month, year, sheet = get_period()
    excel, source_kind = excel_source()
    ytd_vessels, skipped_all, error = [], [], None
    snap = snapshot_data()
    if excel is None and snap is None:
        error = ("ยังไม่มีไฟล์ตารางเรือ — ผู้ดูแลระบบกรุณาอัปโหลดที่หน้า /admin")
    else:
        try:
            # อ่านรอบเดียวตั้งแต่ Jan ถึงเดือนที่เลือก แล้วแยกใช้ทั้งรายเดือนและสะสม
            ytd_vessels, skipped_all = get_vessels(excel, sheet, year, range(1, month + 1))
        except Exception as e:
            error = str(e)

    vessels = [v for v in ytd_vessels if v["month"] == month]
    skipped = [name for m, name in skipped_all if m == month]

    def summarize(vs):
        shippers, lt, spot = {}, 0, 0
        for v in vs:
            shippers[v["shipper"]] = shippers.get(v["shipper"], 0) + 1
            nom = v["nom"].strip().lower()
            if nom == "lt":     lt += 1
            elif nom == "spot": spot += 1
        # เรียง shipper ตามจำนวนมาก→น้อย
        shippers = dict(sorted(shippers.items(), key=lambda kv: -kv[1]))
        return shippers, lt, spot

    vbd = {}
    for v in ytd_vessels:
        v["logo"] = core.resolve_logo_key(v["shipper"])
    for v in vessels:
        vbd.setdefault(v["day"], []).append(v)

    shipper_counts, lt_count, spot_count = summarize(vessels)
    ytd_shippers, ytd_lt, ytd_spot = summarize(ytd_vessels)
    all_shippers = set(shipper_counts) | set(ytd_shippers)
    shipper_logos = {s: core.resolve_logo_key(s) for s in all_shippers}
    weeks = Calendar(firstweekday=6).monthdayscalendar(year, month)

    # โหมด snapshot ไม่มีไฟล์ Excel ให้ดู mtime จึงใช้ค่าที่ snapshot จดไว้ตอนสร้าง
    file_mtime = src_name = None
    if snap is not None:
        src = snap[1].get("sources", {})
        file_mtime = src.get("workplan_mtime")
        src_name = src.get("workplan_name")
    elif excel is not None:
        file_mtime = datetime.fromtimestamp(excel.stat().st_mtime).strftime("%d/%m/%Y %H:%M")

    return render_template(
        "index.html",
        month=month, year=year, sheet=sheet,
        month_label=month_name[month].upper(),
        month_names=[month_name[i] for i in range(1, 13)],
        years=year_choices(excel, sheet),
        weeks=weeks, vbd=vbd,
        vessels=vessels, skipped=skipped, error=error,
        shipper_counts=shipper_counts, shipper_logos=shipper_logos,
        lt_count=lt_count, spot_count=spot_count,
        ytd_total=len(ytd_vessels), ytd_shippers=ytd_shippers,
        ytd_lt=ytd_lt, ytd_spot=ytd_spot,
        ytd_label=("%s – %s %d" % (month_name[1][:3].upper(),
                                   month_name[month][:3].upper(), year)),
        excel_name=src_name or (excel.name if excel else None),
        is_sample=(source_kind == "sample"),
        dashboard_href=url_for("dashboard"),
        ims_href=url_for("ims"),
        staff_href=url_for("staff"),
        public_href=url_for("index"),
        holidays=holidays_for(year, month),
        pub=pub,
        vessels_json=("vessels.json" if pub else "vessels-staff.json"),
        file_mtime=file_mtime,
        today=datetime.now(),
    )


# ─── ADMIN: อัปเดตไฟล์ Excel ────────────────────────────────────────────────
def vessels_payload(years, public=False):
    """ข้อมูลเรือทุกลำทุกเดือนของปีที่ระบุ สำหรับหน้าค้นหาเรือ

    public=True ตัดข้อมูล shipper และเชิงพาณิชย์ออกหมด รวมรหัส Customer
    Cargo No. ที่ขึ้นต้นด้วยชื่อ shipper (เช่น PTT921-66/2026)
    ใช้ key สั้น ๆ เพราะไฟล์นี้ถูกโหลดลงเบราว์เซอร์ทั้งก้อน
    """
    excel = find_excel()
    if excel is None and snapshot_data() is None:
        return []
    out = []
    for y in sorted(years):
        try:
            vessels, _ = get_vessels(excel, DEFAULT_SHEET, y, range(1, 13))
        except Exception:
            continue
        for v in vessels:
            row = {
                "y": y, "m": v["month"], "d": v["day"],
                "v": v["vessel"], "b": v["berth"], "eta": v["eta"],
                "t1": v["cargo_t1"],
                "lm": f"{v['lm1']}/{v['lm2']}",
                "ag": v["agent"], "sv": v["surveyor"],
            }
            if not public:
                row.update({
                    "sh": v["shipper"], "nom": v["nom"], "cust": v["cargo_cust"],
                    "qty": v["qty"], "act": v["qty_actual"], "den": v["density"],
                    # เวลาขนถ่าย (ชม.) สำหรับหน้า Plan time for IMS
                    "tua": v["tua"], "pla": v["plan_lay"], "ala": v["act_lay"],
                    "ru": v["t_rampup"], "rd": v["t_rampdn"],
                })
            out.append(row)
    return out


@app.route("/dashboard")
def dashboard():
    # หน้านี้ล็อกด้วยรหัสผ่านฝั่งเบราว์เซอร์ (ดู dashboard.html)
    return render_template("dashboard.html",
                           home_href=url_for("index"),
                           staff_href=url_for("staff"),
                           ims_href=url_for("ims"))


@app.route("/ims")
def ims():
    # ใช้รหัสผ่านชุดเดียวกับ Calendar for Staff / Dashboard (static/unlock.js)
    return render_template("ims.html",
                           home_href=url_for("index"),
                           staff_href=url_for("staff"),
                           dashboard_href=url_for("dashboard"))


@app.route("/vessels.json")
def vessels_json():
    """ชุดสาธารณะ — ไม่มี shipper / ปริมาณ / density"""
    excel = find_excel()
    return jsonify(vessels_payload(year_choices(excel, DEFAULT_SHEET), public=True))


@app.route("/vessels-staff.json")
def vessels_staff_json():
    excel = find_excel()
    return jsonify(vessels_payload(year_choices(excel, DEFAULT_SHEET)))


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        if request.form.get("password") == ADMIN_PASSWORD:
            session["is_admin"] = True
            return redirect(request.args.get("next") or url_for("admin"))
        flash("รหัสผ่านไม่ถูกต้อง")
    return render_template("admin_login.html")


@app.route("/admin/logout")
def admin_logout():
    session.pop("is_admin", None)
    return redirect(url_for("index"))


@app.route("/admin")
@admin_required
def admin():
    excel = find_excel()
    info = None
    if excel is not None:
        st = excel.stat()
        info = {
            "name": excel.name,
            "size_kb": round(st.st_size / 1024),
            "mtime": datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M"),
            "is_upload": excel.parent == UPLOAD_DIR,
        }
    return render_template("admin.html", info=info, today=datetime.now())


@app.route("/upload", methods=["POST"])
@admin_required
def upload():
    f = request.files.get("file")
    if not f or not f.filename:
        flash("ยังไม่ได้เลือกไฟล์")
        return redirect(url_for("admin"))
    ext = Path(f.filename).suffix.lower()
    if ext not in ALLOWED_EXT:
        flash(f"ไฟล์ต้องเป็น Excel ({', '.join(sorted(ALLOWED_EXT))})")
        return redirect(url_for("admin"))
    # เขียนไฟล์ใหม่ก่อน ค่อยลบของเก่า เพื่อไม่ให้เว็บว่างเปล่าถ้าอัปโหลดพัง
    tmp = UPLOAD_DIR / f"_incoming{ext}"
    f.save(tmp)
    try:
        core.load_vessels(tmp, DEFAULT_SHEET, datetime.now().year, [1])
    except Exception as e:
        tmp.unlink(missing_ok=True)
        flash(f"ไฟล์นี้อ่านไม่ได้ ({e}) — ยังใช้ไฟล์เดิมอยู่")
        return redirect(url_for("admin"))
    for old in UPLOAD_DIR.glob("latest.*"):
        old.unlink()
    tmp.rename(UPLOAD_DIR / f"latest{ext}")
    flash(f"อัปเดตไฟล์ {f.filename} เรียบร้อย — เว็บแสดงข้อมูลใหม่แล้ว")
    return redirect(url_for("admin"))


@app.route("/reset-upload", methods=["POST"])
@admin_required
def reset_upload():
    for old in UPLOAD_DIR.glob("latest.*"):
        old.unlink()
    flash("ลบไฟล์ที่อัปโหลดแล้ว กลับไปใช้ไฟล์หลัก")
    return redirect(url_for("admin"))


@app.route("/png")
def download_png():
    month, year, sheet = get_period()
    excel = find_excel()
    if excel is None:
        return "ยังไม่มีไฟล์ Excel", 404
    vessels, _ = get_vessels(excel, sheet, year, [month])
    upd = datetime.now().strftime("%d/%m/%y")
    img = core.build_calendar(vessels, month, year, upd)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return send_file(buf, mimetype="image/png", as_attachment=True,
                     download_name=f"{month_name[month]}_{year}.png")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
