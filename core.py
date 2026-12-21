"""
Core logic — อ่าน Excel ตารางเรือ + วาดปฏิทิน PNG
(ย้ายมาจาก Ship_Schedule.py เวอร์ชัน tkinter — logic เดิมทุกอย่าง
 ต่างแค่รูปเรือ/โลโก้อ่านจาก static/img แทน base64 ที่ฝังในไฟล์)
"""
import re
from calendar import month_name, Calendar
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from PIL import Image, ImageDraw, ImageFont

IMG_DIR = Path(__file__).parent / "static" / "img"

# ─── PARSE EXCEL ──────────────────────────────────────────────────────────────
MONTHS = {m[:3].lower(): i for i, m in enumerate(month_name) if m}
HEADER_ROW, DATA_START = 2, 3
COL = {
    'vessel':  'Vessel Name',
    'arrival': 'Estimated Arrival Date',
    'berth':   'Berth',
    'lm1':     'Loading Master 1',
    'lm2':     'Loading Master 2',
    'yy':      'YY',
    'mm':      'MM',
    'shipper': 'Shipper',
}

def parse_arrival(val):
    """คืน (day, year) จาก cell — year อาจเป็น None ถ้าดึงไม่ได้"""
    if isinstance(val, datetime): return val.day, val.year
    if isinstance(val, date):     return val.day, val.year
    if isinstance(val, (int, float)):
        try:
            d = datetime(1899, 12, 30) + timedelta(days=float(val))
            return d.day, d.year
        except Exception: return None, None
    if isinstance(val, str):
        s = val.strip()
        m = re.match(r'^(\d{1,2})\s*-\s*\d{1,2}\s+[A-Za-z]{3}[\s\-]+(\d{2,4})', s)
        if m:
            ys = m.group(2)
            return int(m.group(1)), int(ys)+2000 if len(ys) == 2 else int(ys)
        m = re.match(r'^(\d{1,2})[\-/][A-Za-z]{3}[\-\s]+(\d{2,4})', s)
        if m:
            ys = m.group(2)
            return int(m.group(1)), int(ys)+2000 if len(ys) == 2 else int(ys)
        m = re.match(r'^(\d{1,2})', s)
        if m: return int(m.group(1)), None
    return None, None

def parse_lm(raw):
    s = raw.strip()
    m = re.search(r'\(([^)]+)\)', s)
    return m.group(1).strip() if m else s

def resolve_logo_key(shipper):
    # เช็ค PTT ท้ายสุด เพื่อให้ shipper ผสมอย่าง PTT&PGL ได้โลโก้ PGL ก่อน
    s = shipper.upper()
    for key in ('HKH', 'GLNG', 'BGM', 'PGL', 'EGT', 'PTT'):
        if key in s: return key.lower()
    return None

def _first_number(row, cols):
    """ค่าตัวเลขแรกที่ไม่ใช่ 0 จากรายการ index คอลัมน์ (ไม่มีคืน None)

    ปัด 3 ตำแหน่งให้ตรงกับที่มาโครปิดงานส่งมา — ค่าที่เป็นผลของสูตรมีเศษ
    floating point ต่อท้าย (157832.05800000002) ถ้าไม่ปัด ค่าเดียวกันจะถูก
    นับว่า "เปลี่ยน" สลับไปมาทุกครั้งที่ build ทำให้มี commit เปล่า ๆ
    """
    for i in cols:
        try:
            f = float(row[i])
            if f: return round(f, 3)
        except (TypeError, ValueError):
            pass
    return None

def _marked(val):
    return bool(str(val or '').strip())

def parse_eta(val, day=None, month=None):
    """คืนข้อความ ETA เช่น '06:00' — ถ้าไม่มีข้อมูลคืน ''

    ในไฟล์ ETA เป็น datetime ของเรือที่ยืนยันแล้ว ส่วนเรือที่ยังไม่ยืนยัน
    จะเป็น time(0,0) ซึ่งถือว่าไม่มีข้อมูล
    ถ้าวันของ ETA ไม่ตรงกับวันที่เรือเข้า จะแสดงวันกำกับด้วยกันสับสน
    """
    if val is None:
        return ''
    if isinstance(val, datetime):
        s = val.strftime('%H:%M')
        if day is not None and (val.day != day or (month is not None and val.month != month)):
            return f"{val.day} {month_name[val.month][:3]} {s}"
        return s
    if isinstance(val, time):
        return '' if (val.hour == 0 and val.minute == 0) else val.strftime('%H:%M')
    s = str(val).strip()
    return '' if s.lower() in ('', 'none', '0') else s

def _cell(row, i):
    """อ่านค่าจาก row แบบไม่พังถ้าแถวนั้นสั้นกว่าที่คิด"""
    if i is None or i >= len(row):
        return None
    return row[i]

def _as_name(val):
    """ชื่อบริษัท/หน่วยงาน — ในไฟล์ช่องที่ยังไม่ระบุจะเป็นเลข 0 ให้ถือว่าว่าง"""
    if val is None:
        return ''
    if isinstance(val, (int, float)):
        return '' if not val else str(val)
    s = str(val).strip()
    return '' if s in ('', '0', '0.0', 'None', '-') else s

def _hours(val):
    """ชั่วโมงจากคอลัมน์เวลาขนถ่าย (AF-AJ) — ว่าง/0/ข้อความ ถือว่าไม่มีข้อมูล

    ปัดเป็นทศนิยม 3 ตำแหน่งพอ ค่าดิบใน Excel เป็นผลลบเวลาจึงมีทศนิยมยาวมาก
    """
    if val is None:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    if f <= 0:
        return None
    return round(f, 3)

def _as_text(val):
    """แปลงค่า cell เป็นข้อความ — เลขที่ลงท้าย .0 ให้ตัดทิ้ง (950.0 -> 950)"""
    if val is None:
        return ''
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()

def available_years(excel_path, sheet):
    """คืนรายการปีทั้งหมดที่มีข้อมูลในไฟล์ Excel (เรียงน้อยไปมาก)"""
    wb = _open_book(excel_path)
    if sheet not in wb.sheetnames:
        raise ValueError(f"ไม่พบ sheet '{sheet}' — มี: {wb.sheetnames}")
    ws = wb[sheet]
    hdrs = [(c.value or '').replace('\n', ' ').strip() for c in ws[HEADER_ROW]]
    low = [h.lower() for h in hdrs]
    try:
        ci_yy = low.index('yy')
        ci_vessel = low.index(COL['vessel'].lower())
    except ValueError:
        raise ValueError("ไม่พบคอลัมน์ 'YY' หรือ 'Vessel Name'")
    years = set()
    for row in ws.iter_rows(min_row=DATA_START, values_only=True):
        if not row[ci_vessel]:
            continue
        try:
            y = int(row[ci_yy])
        except (TypeError, ValueError):
            continue
        if 2000 <= y <= 2100:
            years.add(y)
    return sorted(years)

_WB_CACHE: dict = {}

def _open_book(excel_path):
    """เปิด workbook พร้อมแคชตาม (path, เวลาที่แก้ไขล่าสุด, ขนาดไฟล์)

    หน้า /vessels*.json อ่านทีละปี ถ้าไม่แคชจะต้องแกะไฟล์ใหม่ปีละครั้ง
    (ไฟล์จริง ~400 KB × 5 ปี ใช้เวลาเกือบ 10 วินาทีต่อ 1 request)
    แคชจะหมดอายุเองทันทีที่ไฟล์ Excel ถูกแก้
    """
    st = Path(excel_path).stat()
    key = (str(excel_path), st.st_mtime_ns, st.st_size)
    wb = _WB_CACHE.get(key)
    if wb is None:
        _WB_CACHE.clear()          # เก็บแค่ไฟล์เวอร์ชันล่าสุดพอ
        wb = _WB_CACHE[key] = load_workbook(excel_path, data_only=True)
    return wb


# ─── CO CARD (ต้นทางจริงของตัวเลขขนถ่าย/เวลา) ────────────────────────────────
# Work plan for LO.xlsm ดึงคอลัมน์ M, Q, R, Y, Z, AF-AJ มาจาก CO Card.xlsm ด้วย
# สูตรลิงก์ข้ามไฟล์ ('[1]Raw data'!...) ซึ่งรีเฟรช "เฉพาะตอนเปิดด้วย Excel บน
# เครื่องแล้วเซฟ" เท่านั้น openpyxl จึงอ่านได้แค่ค่าที่ค้างไว้ตอนเซฟครั้งสุดท้าย
# เราเลยอ่านจาก CO Card ตรง ๆ แทน — สูตรในไฟล์นั้นอ้างเซลล์ในไฟล์ตัวเอง จึง
# คำนวณใหม่ทุกครั้งที่เซฟ (รวมถึงเซฟผ่าน Excel Online) ทำให้ไม่ต้องพึ่งเครื่องใคร
COCARD_SHEET = "Raw data"
COCARD_DATA_START = 4          # แถว 1-3 เป็นหัวตาราง
# คอลัมน์ใน sheet 'Raw data' — ตรวจกับไฟล์จริงแล้วว่าแต่ละหัวตารางตรงคอลัมน์เดียว
COCARD_COLS = {
    'no':  'G',   # No. — เลข cargo ของ terminal เช่น "995th" (กุญแจจับคู่)
    'nm':  'H',   # Ship's Name — ไว้ตรวจว่าตรงกับ Work plan
    'qty': 'AL',  # Unloading Quantity
    'act': 'DY',  # Total Unloaded Quantity
    'pob': 'AN',  # POB (Work plan เอาคอลัมน์นี้ไปแสดงเป็น ETA)
    'pl':  'EP',  # Plan Laytime
    'al':  'EQ',  # Actual Laytime
    'tua': 'EU',  # TUA
    'ru':  'EV',  # All Fast - Start Ramp Up
    'rd':  'EW',  # Completed Ramp Down - Disconnect Arm
    'sv':  'FS',  # Surveyor
    'ag':  'FT',  # Agent
}


def _cargo_no(val):
    """เลข cargo จาก '995th' / 995 / '995' — อ่านไม่ได้คืน None"""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return int(val)
    m = re.match(r'\s*(\d+)', str(val))
    return int(m.group(1)) if m else None


def _num(val):
    """ตัวเลขจาก cell — ว่าง / 0 / ข้อความอย่าง '#N/A' ถือว่าไม่มีข้อมูล

    ปริมาณขนถ่ายในไฟล์ละเอียดถึงทศนิยม 3 ตำแหน่ง แต่ค่าที่เป็นผลของสูตรมักมี
    เศษ floating point ต่อท้าย (26982.906000000017) จึงปัดให้เท่าต้นฉบับ
    """
    if val is None:
        return None
    try:
        f = float(val)
    except (TypeError, ValueError):
        return None
    return round(f, 3) or None


_COCARD_CACHE: dict = {}
_COCARD_WARNED: set = set()


def load_cocard_index(cocard_path, sheet=COCARD_SHEET):
    """อ่าน CO Card คืน dict {เลข cargo: {ฟิลด์: ค่า}}

    ชีต Raw data ใหญ่มาก (~16,000 แถว x 16,000 คอลัมน์) เปิดทั้งไฟล์ใช้เวลา ~6
    วินาที จึงเปิดแบบ read_only แล้วดึงเฉพาะคอลัมน์ที่ใช้ (~5 วินาที) แล้วแคช
    ผลลัพธ์ที่เป็น dict เล็ก ๆ ไว้ตาม (path, เวลาแก้ไข, ขนาดไฟล์)
    """
    p = Path(cocard_path)
    st = p.stat()
    key = (str(p), st.st_mtime_ns, st.st_size)
    hit = _COCARD_CACHE.get(key)
    if hit is not None:
        return hit
    wb = load_workbook(p, data_only=True, read_only=True)
    try:
        if sheet not in wb.sheetnames:
            raise ValueError(f"ไม่พบ sheet '{sheet}' ใน {p.name} — มี: {wb.sheetnames}")
        ws = wb[sheet]
        cols = {k: column_index_from_string(c) - 1 for k, c in COCARD_COLS.items()}
        last = max(cols.values())
        idx = {}
        for row in ws.iter_rows(min_row=COCARD_DATA_START, values_only=True):
            if len(row) <= last:
                continue
            n = _cargo_no(row[cols['no']])
            if n is None:
                continue
            idx[n] = {k: row[i] for k, i in cols.items()}
    finally:
        wb.close()
    _COCARD_CACHE.clear()          # เก็บแค่ไฟล์เวอร์ชันล่าสุดพอ
    _COCARD_CACHE[key] = idx
    return idx


def _apply_cocard(vessels, idx):
    """เติมตัวเลขขนถ่าย/เวลาจาก CO Card ทับค่าที่ Work plan ลิงก์มา

    CO Card เป็นต้นทางจริงจึงให้ชนะเมื่อมีค่า ส่วนลำที่ยังไม่มีใน CO Card
    (เรือตามแผนล่วงหน้า) จะคงค่าเดิมจาก Work plan ไว้
    คืน (จำนวนลำที่จับคู่ได้, รายการชื่อเรือที่ไม่ตรงกัน)
    """
    hit, mismatch = 0, []
    for v in vessels:
        r = idx.get(_cargo_no(v.get('cargo_t1')))
        if r is None:
            continue
        hit += 1
        for field, src, conv in (
            ('qty',        'qty', _num),
            ('qty_actual', 'act', _num),
            ('tua',        'tua', _hours),
            ('plan_lay',   'pl',  _hours),
            ('act_lay',    'al',  _hours),
            ('t_rampup',   'ru',  _hours),
            ('t_rampdn',   'rd',  _hours),
        ):
            val = conv(r[src])
            if val is not None:
                v[field] = val
        for field, src in (('surveyor', 'sv'), ('agent', 'ag')):
            val = _as_name(r[src])
            if val:
                v[field] = val
        eta = parse_eta(r['pob'], v['day'], v['month'])
        if eta:
            v['eta'] = eta
        co_nm = ' '.join(str(r['nm'] or '').split()).upper()
        if co_nm and co_nm != v['vessel'].upper():
            mismatch.append((v['cargo_t1'], v['vessel'], co_nm))
    return hit, mismatch


def load_vessels(excel_path, sheet, year, months, cocard_path=None):
    """อ่านเรือของปี `year` เฉพาะเดือนใน `months` (iterable ของเลขเดือน 1-12)
    คืน (vessels, skipped) — แต่ละลำมี key 'month', skipped เป็น (month, ชื่อเรือ)

    ถ้าส่ง `cocard_path` มาด้วย จะเอาตัวเลขขนถ่าย/เวลาจาก CO Card.xlsm มาทับ
    ค่าที่ Work plan ลิงก์ข้ามไฟล์มา (ดูเหตุผลที่บล็อก CO CARD ข้างบน)"""
    months = set(months)
    wb = _open_book(excel_path)
    if sheet not in wb.sheetnames:
        raise ValueError(f"ไม่พบ sheet '{sheet}' — มี: {wb.sheetnames}")
    ws = wb[sheet]
    hdrs = [(c.value or '').replace('\n', ' ').strip() for c in ws[HEADER_ROW]]
    ci = {}
    for k, label in COL.items():
        for i, h in enumerate(hdrs):
            if h.lower() == label.lower():
                ci[k] = i; break
        if k not in ci:
            raise ValueError(f"ไม่พบ column '{label}'")
    # คอลัมน์เสริม (ไม่มีในไฟล์ก็ไม่ error) — ใน Excel มี Unloading Quantity /
    # Density อย่างละ 2 คอลัมน์ จึงเก็บมาทุกคอลัมน์แล้วใช้ค่าแรกที่ไม่ใช่ 0
    low = [h.lower() for h in hdrs]
    # ปริมาณตามแผน (คอลัมน์ Q สะกดผิดในไฟล์ว่า "Qunatity") — ต้องไม่รวมของ actual
    qty_cols  = [i for i, h in enumerate(low)
                 if h.startswith('unloading q') and 'actual' not in h]
    dens_cols = [i for i, h in enumerate(low) if h == 'density']
    # ปริมาณที่ขนถ่ายจริง (คอลัมน์ R)
    actual_cols = [i for i, h in enumerate(low) if 'actual' in h and 'unloading' in h]
    ci_eta  = next((i for i, h in enumerate(low) if h == 'eta'), None)
    ci_surveyor = next((i for i, h in enumerate(low) if h == 'surveyor'), None)
    ci_agent    = next((i for i, h in enumerate(low) if h == 'agent'), None)
    ci_nom  = next((i for i, h in enumerate(low) if h == 'nom type'), None)
    ci_lt   = next((i for i, h in enumerate(low) if h == 'lt'), None)
    ci_spot = next((i for i, h in enumerate(low) if h == 'spot'), None)
    # เลข cargo — หัวคอลัมน์มีขึ้นบรรทัดใหม่คั่น (แปลงเป็นช่องว่างไปแล้วตอนอ่าน hdrs)
    ci_t1   = next((i for i, h in enumerate(low) if h.startswith('t1') and 'cargo' in h), None)
    ci_cust = next((i for i, h in enumerate(low) if h.startswith('customer') and 'cargo' in h), None)
    # เวลาขนถ่าย (คอลัมน์ AF-AJ) สำหรับหน้า Plan time for IMS — หน่วยเป็นชั่วโมง
    # หัวคอลัมน์ AI/AJ ใน Excel ใช้ en dash ที่บางเครื่องอ่านเพี้ยน จึงจับแบบหลวม ๆ
    ci_tua  = next((i for i, h in enumerate(low) if h.strip() == 'tua'), None)
    ci_plan_lay = next((i for i, h in enumerate(low) if 'plan' in h and 'laytime' in h), None)
    ci_act_lay  = next((i for i, h in enumerate(low) if 'actual' in h and 'laytime' in h), None)
    ci_rampup   = next((i for i, h in enumerate(low)
                        if 'all fast' in h and 'ramp up' in h), None)
    ci_rampdn   = next((i for i, h in enumerate(low)
                        if 'ramp down' in h and 'disconnect' in h), None)
    vessels, skipped = [], []
    for row in ws.iter_rows(min_row=DATA_START, values_only=True):
        if not row[ci['vessel']]: continue
        yy, mm = row[ci['yy']], row[ci['mm']]
        if yy is None or mm is None: continue
        try: yy = int(yy)
        except Exception: continue
        mm_n = MONTHS.get(str(mm).strip().lower()[:3])
        if yy != year or mm_n not in months: continue
        day, arr_year = parse_arrival(row[ci['arrival']])
        if day is None:
            skipped.append((mm_n, str(row[ci['vessel']]))); continue
        # ข้าม preliminary: arrival ไม่มีปี
        if arr_year is None:
            continue
        # ข้าม preliminary: ปีไม่ตรงกับที่เลือก
        if arr_year != year:
            skipped.append((mm_n, str(row[ci['vessel']]))); continue
        # ข้าม preliminary: ยังไม่มี shipper (เรือที่ confirm แล้วต้องมี shipper เสมอ)
        raw_shipper = str(row[ci['shipper']] or '').strip()
        if not raw_shipper or raw_shipper.lower() == 'none':
            continue
        try: berth = int(row[ci['berth']])
        except Exception: berth = 1
        # ประเภทสัญญา: ใช้คอลัมน์ Nom type ก่อน ถ้าว่างดูเครื่องหมายในช่อง LT/Spot
        nom = str(row[ci_nom] or '').strip() if ci_nom is not None else ''
        if not nom:
            if ci_lt is not None and _marked(row[ci_lt]):     nom = 'LT'
            elif ci_spot is not None and _marked(row[ci_spot]): nom = 'Spot'
        vessels.append({
            'month':   mm_n,
            'day':     day,
            'vessel':  str(row[ci['vessel']]).strip(),
            'berth':   berth,
            'lm1':     parse_lm(str(row[ci['lm1']] or '')),
            'lm2':     parse_lm(str(row[ci['lm2']] or '')),
            'shipper': raw_shipper.upper(),
            'nom':     nom,
            'eta':     parse_eta(_cell(row, ci_eta), day, mm_n),
            'qty':     _first_number(row, qty_cols),
            'qty_actual': _first_number(row, actual_cols),
            'density': _first_number(row, dens_cols),
            'cargo_t1':   _as_text(_cell(row, ci_t1)),
            'cargo_cust': _as_text(_cell(row, ci_cust)),
            'surveyor':   _as_name(_cell(row, ci_surveyor)),
            'agent':      _as_name(_cell(row, ci_agent)),
            'tua':        _hours(_cell(row, ci_tua)),
            'plan_lay':   _hours(_cell(row, ci_plan_lay)),
            'act_lay':    _hours(_cell(row, ci_act_lay)),
            't_rampup':   _hours(_cell(row, ci_rampup)),
            't_rampdn':   _hours(_cell(row, ci_rampdn)),
        })
    if cocard_path:
        try:
            _apply_cocard(vessels, load_cocard_index(cocard_path))
        except (OSError, ValueError, KeyError) as e:
            # อ่าน CO Card ไม่ได้ (ไฟล์ถูกล็อก / ยังไม่ sync) — ใช้ค่าจาก Work plan ต่อ
            # เตือนครั้งเดียวพอ ไม่งั้น build ทีนึงพ่นซ้ำทุกปีทุกหน้า
            if str(cocard_path) not in _COCARD_WARNED:
                _COCARD_WARNED.add(str(cocard_path))
                print(f"  เตือน: อ่าน CO Card ไม่ได้ ({e}) — ใช้ค่าเดิมจาก Work plan")
    return sorted(vessels, key=lambda v: (v['month'], v['day'])), skipped


# ─── DRAW PNG ─────────────────────────────────────────────────────────────────
_CACHE: dict = {}

def _get_img(key):
    if key in _CACHE: return _CACHE[key]
    p = IMG_DIR / f"{key}.png"
    if not p.exists():
        _CACHE[key] = None; return None
    img = Image.open(p).convert("RGBA")
    _CACHE[key] = img; return img

def get_font(size, bold=False):
    for p in [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]:
        try: return ImageFont.truetype(p, size)
        except Exception: pass
    return ImageFont.load_default()

def paste_ship(canvas, cx, top_y, target_w, berth):
    src = _get_img(f'ship_berth{berth}')
    if src is None: return 36
    ow, oh = src.size
    nh = int(oh * target_w / ow)
    ship = src.resize((target_w, nh), Image.LANCZOS)
    canvas.paste(ship, (int(cx - target_w/2), int(top_y)), mask=ship.split()[3])
    return nh

def paste_logo(canvas, cx, ship_top, ship_h, logo_key):
    src = _get_img(f'logo_{logo_key}')
    if src is None: return
    mh = max(int(ship_h * 0.55), 12)
    mw = max(int(ship_h * 1.6),  30)
    logo = src.copy()
    logo.thumbnail((mw, mh), Image.LANCZOS)
    lw, lh = logo.size
    canvas.paste(logo, (int(cx - lw/2), int(ship_top + ship_h * 0.25)),
                 mask=logo.split()[3])

def dtc(draw, cx, y, text, font, fill):
    bb = draw.textbbox((0, 0), text, font=font)
    draw.text((cx - (bb[2]-bb[0])/2, y), text, font=font, fill=fill)

def build_calendar(vessels, month, year, update_str, W=1500, H=950):
    img  = Image.new('RGB', (W, H), 'white')
    draw = ImageDraw.Draw(img)
    RED  = (200, 30, 30); LGRAY = (240, 240, 240)
    MGRAY= (180,180,180); BLK   = (20,  20,  20); NAVY = (20, 35, 100)
    mx   = 36
    f_title = get_font(52, True); f_year  = get_font(38, True)
    f_sub   = get_font(22);        f_wd    = get_font(18, True)
    f_day   = get_font(17, True);  f_code  = get_font(12.5)
    f_leg   = get_font(15, True);  f_upd   = get_font(19, True)
    f_updv  = get_font(18, True)

    draw.text((mx, 22), month_name[month].upper(), font=f_title, fill=RED)
    bb = draw.textbbox((0,0), str(year), font=f_year)
    draw.text((W-mx-(bb[2]-bb[0]), 22), str(year), font=f_year, fill=RED)
    bb = draw.textbbox((0,0), 'CALENDAR', font=f_sub)
    draw.text((W-mx-(bb[2]-bb[0]), 68), 'CALENDAR', font=f_sub, fill=(50,50,50))
    draw.line([(mx, 108),(W-mx, 108)], fill=MGRAY, width=1)

    WD = ['SUN','MON','TUE','WED','THU','FRI','SAT']
    gt, gb, gl, gr = 118, H-120, mx, W-mx
    cw = (gr-gl)/7; hh = 44
    weeks = Calendar(firstweekday=6).monthdayscalendar(year, month)
    rh = (gb-gt-hh) / len(weeks)

    for i, wd in enumerate(WD):
        x0 = gl + i*cw
        draw.rectangle([x0,gt,x0+cw,gt+hh], fill=(90,20,20) if i==0 else (55,55,55))
        dtc(draw, x0+cw/2, gt+hh/2-9, wd, f_wd, 'white')

    vbd = {}
    for v in vessels: vbd.setdefault(v['day'], []).append(v)

    for r, week in enumerate(weeks):
        for c, day in enumerate(week):
            x0=gl+c*cw; y0=gt+hh+r*rh; x1,y1=x0+cw,y0+rh
            if day == 0:
                draw.rectangle([x0,y0,x1,y1], fill=(158,158,158)); continue
            draw.rectangle([x0,y0,x1,y1],
                           fill=LGRAY if c%2==0 else 'white', outline=MGRAY)
            draw.text((x0+8, y0+6), str(day), font=f_day,
                      fill=RED if c==0 else BLK)
            dvs = vbd.get(day, [])
            if not dvs: continue

            cx = (x0+x1)/2

            if len(dvs) == 1:
                # ─── เรือ 1 ลำ ───────────────────────────────────
                v = dvs[0]
                itop = y0 + rh*0.22; sw = int((cw-18)*0.75)
                sh = paste_ship(img, cx, itop, sw, v['berth'])
                lk = resolve_logo_key(v['shipper'])
                if lk: paste_logo(img, cx, itop, sh, lk)
                name = v['vessel']; ny = itop + sh + 4
                for sz in (12.5, 11, 10, 9, 8, 7):
                    fn = get_font(sz, True)
                    bb = draw.textbbox((0,0), name, font=fn)
                    if bb[2]-bb[0] <= cw-8: break
                dtc(draw, cx, ny, name, fn, BLK)
                dtc(draw, cx, ny+16, f"{v['lm1']}/{v['lm2']}", f_code, (80,80,80))

            elif len(dvs) == 2:
                # ─── เรือ 2 ลำ: วางซ้ายขวา ─────────────────────
                sw2 = int((cw/2 - 14) * 0.85)
                fn2 = get_font(8, True)
                fc2 = get_font(8)
                for idx, v in enumerate(dvs):
                    vcx = x0 + cw*0.25 + idx*cw*0.5
                    itop = y0 + rh*0.22
                    sh = paste_ship(img, vcx, itop, sw2, v['berth'])
                    lk = resolve_logo_key(v['shipper'])
                    if lk: paste_logo(img, vcx, itop, sh, lk)
                    name = v['vessel']; ny = itop + sh + 3
                    half_w = cw/2 - 8
                    for sz in (9, 8, 7):
                        fn2 = get_font(sz, True)
                        bb = draw.textbbox((0,0), name, font=fn2)
                        if bb[2]-bb[0] <= half_w: break
                    dtc(draw, vcx, ny, name, fn2, BLK)
                    dtc(draw, vcx, ny+12, f"{v['lm1']}/{v['lm2']}", fc2, (80,80,80))
                mid = x0 + cw/2
                draw.line([(mid, y0+rh*0.15), (mid, y1-4)], fill=(210,210,210), width=1)

            else:
                # ─── เรือ 3+ ลำ: แสดงลำแรก + "+N more" ──────────
                v = dvs[0]
                itop = y0 + rh*0.22; sw = int((cw-18)*0.75)
                sh = paste_ship(img, cx, itop, sw, v['berth'])
                lk = resolve_logo_key(v['shipper'])
                if lk: paste_logo(img, cx, itop, sh, lk)
                name = v['vessel']; ny = itop + sh + 4
                for sz in (12.5, 11, 10, 9, 8, 7):
                    fn = get_font(sz, True)
                    bb = draw.textbbox((0,0), name, font=fn)
                    if bb[2]-bb[0] <= cw-8: break
                dtc(draw, cx, ny, name, fn, BLK)
                dtc(draw, cx, ny+16, f"{v['lm1']}/{v['lm2']}", f_code, (80,80,80))
                dtc(draw, cx, ny+30, f"+{len(dvs)-1} more", f_code, RED)

    draw.rectangle([gl,gt,gr,gb], outline=MGRAY, width=1)
    lx = W-mx-260; ly = H-108
    paste_ship(img, lx+55, ly,    110, 1)
    draw.text((lx+120, ly+10), 'Berth 1', font=f_leg, fill=NAVY)
    paste_ship(img, lx+55, ly+48, 110, 2)
    draw.text((lx+120, ly+58), 'Berth 2', font=f_leg, fill=NAVY)
    draw.text((mx, H-68), 'Update',     font=f_upd,  fill=RED)
    draw.text((mx, H-42), update_str,   font=f_updv, fill=NAVY)
    return img


# ─── SNAPSHOT (ข้อมูลเรือที่แกะจาก Excel แล้ว เก็บเป็น JSON ใน repo) ──────────
# แยกการอัปเดตเป็น 2 จังหวะ ตามที่ใช้งานจริง:
#   - ชั้นแผน (ชื่อเรือ/Berth/LM/วันที่) มาจาก Work plan ซึ่งอยู่ใน OneDrive ของ
#     คนเดียว อัปเดตช้าได้ จึงเก็บค่าล่าสุดไว้ใน snapshot
#   - ชั้นตัวเลขจริง (Actual volume/เวลา IMS) มาจาก CO Card ที่ทั้งทีมเปิดได้
#     ต้องสดเสมอ — macro ตอนปิดงานจะส่งเฉพาะตัวเลขพวกนี้มาแปะทับ snapshot
# ผลคือ build เว็บได้โดยไม่ต้องมีไฟล์ Excel สักไฟล์ จะรันบน GitHub ก็ได้
SNAPSHOT_VERSION = 1

# ฟิลด์ที่ macro ตอนปิดงานส่งมาทับได้ — นอกจากนี้ห้ามแตะ
FIGURE_FIELDS = ('qty', 'qty_actual', 'surveyor', 'agent',
                 'tua', 'plan_lay', 'act_lay', 't_rampup', 't_rampdn')


def save_snapshot(path, by_year, sources=None):
    """เขียน snapshot ของเรือทุกปีลงไฟล์ JSON

    by_year: {ปี: [vessel, ...]} ตามที่ load_vessels คืนมา
    """
    import json
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    data = {
        'version': SNAPSHOT_VERSION,
        'generated': datetime.now().isoformat(timespec='seconds'),
        'sources': sources or {},
        'years': {str(y): v for y, v in sorted(by_year.items())},
    }
    p.write_text(json.dumps(data, ensure_ascii=False, indent=1, sort_keys=True),
                 encoding='utf-8')
    return sum(len(v) for v in by_year.values())


def load_snapshot(path):
    """อ่าน snapshot คืน (by_year, meta) — by_year เป็น {ปี(int): [vessel, ...]}"""
    import json
    data = json.loads(Path(path).read_text(encoding='utf-8'))
    ver = data.get('version')
    if ver != SNAPSHOT_VERSION:
        raise ValueError(f"snapshot เวอร์ชัน {ver} ไม่ตรงกับที่โค้ดรองรับ ({SNAPSHOT_VERSION})")
    by_year = {int(y): v for y, v in data.get('years', {}).items()}
    meta = {k: data[k] for k in ('generated', 'sources') if k in data}
    return by_year, meta


def _parse_pob(val):
    """POB ที่ macro ส่งมา — ISO string หรือเลข serial ของ Excel"""
    if val in (None, '', 0):
        return None
    if isinstance(val, (int, float)):
        try:
            return datetime(1899, 12, 30) + timedelta(days=float(val))
        except (ValueError, OverflowError):
            return None
    try:
        return datetime.fromisoformat(str(val).strip().replace('Z', ''))
    except ValueError:
        return None


def apply_figures(by_year, figures):
    """แปะตัวเลขจาก CO Card ลง snapshot จับคู่ด้วยเลข cargo ของ terminal

    figures: [{'no': 995, 'qty': ..., 'act': ..., 'pob': '2026-12-17T06:00:00',
               'sv': 'SGS', 'ag': 'GAC', 'tua': ..., 'pl': ..., 'al': ...,
               'ru': ..., 'rd': ...}, ...]
    คืน (จำนวนลำที่อัปเดต, จำนวนฟิลด์ที่เปลี่ยนจริง, [เลข cargo ที่หาไม่เจอ])
    """
    by_no = {}
    for v in (x for lst in by_year.values() for x in lst):
        n = _cargo_no(v.get('cargo_t1'))
        if n is not None:
            by_no[n] = v
    MAP = (('qty', 'qty', _num), ('qty_actual', 'act', _num),
           ('tua', 'tua', _hours), ('plan_lay', 'pl', _hours),
           ('act_lay', 'al', _hours), ('t_rampup', 'ru', _hours),
           ('t_rampdn', 'rd', _hours))
    ships = fields = 0
    missing = []
    for row in figures:
        n = _cargo_no(row.get('no'))
        v = by_no.get(n) if n is not None else None
        if v is None:
            missing.append(row.get('no'))
            continue
        touched = False
        # คีย์ที่ไม่ได้ส่งมา = CO Card ยังบอกไม่ได้ (#N/A) ให้คงค่าเดิมไว้
        # คีย์ที่ส่งมาเป็น null = ช่องนั้นว่างจริง สั่งล้างค่าเดิมทิ้ง
        for dst, src, conv in MAP:
            if src not in row:
                continue
            val = conv(row[src])
            if v.get(dst) != val:
                v[dst] = val
                fields += 1
                touched = True
        for dst, src in (('surveyor', 'sv'), ('agent', 'ag')):
            if src not in row:
                continue
            val = _as_name(row[src]) or None
            # build จาก Work plan เก็บช่องว่างเป็น '' ส่วนมาโครส่ง null มา
            # ทั้งคู่แปลว่า "ไม่มีค่า" ถ้าไม่ปรับให้เท่ากันจะสลับกันทุกรอบ
            if (v.get(dst) or None) != val:
                v[dst] = val
                fields += 1
                touched = True
        pob = _parse_pob(row.get('pob'))
        if pob is not None:
            eta = parse_eta(pob, v.get('day'), v.get('month'))
            if eta and v.get('eta') != eta:
                v['eta'] = eta
                fields += 1
                touched = True
        ships += bool(touched)
    return ships, fields, missing
