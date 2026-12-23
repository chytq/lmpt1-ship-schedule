"""แปะชั้นแผนจาก Work plan ที่ macro PushToLO ส่งมา ลงใน data/vessels.json

    python tools/apply_plan.py --json '<json>'
    python tools/apply_plan.py --file plan.json

รูปแบบที่รับ: list ของ object อย่างละลำ
    [{"no":"996","cu":"PTT964-112/2026","sh":"PTT","vs":"PUTERI KEDAH",
      "bt":2,"l1":"CC","l2":"TJ","dt":"22-Dec-26","mm":"Dec","nm":"LT"}]

ชั้นแผน (ใคร/เมื่อไหร่/ท่าไหน) มาจาก Work plan คอลัมน์ A-K ที่พิมพ์มือ
ส่วนชั้นตัวเลข (ปริมาณ/เวลาขนถ่าย) มาจาก CO Card คนละเส้นทาง เวลาเขียนทับ
ทั้งปีจึงต้องยกค่าชั้นตัวเลขของเดิมมาด้วย ไม่งั้นตัวเลขที่มาโครปิดงานส่งไว้
จะหายทุกครั้งที่ตารางอัปเดต

ข้อมูลมาจากไฟล์ Excel ที่ทั้งทีมเปิดได้ และส่งมาด้วย token ที่ฝังในไฟล์นั้น
จึงถือว่า "ไม่น่าเชื่อถือเต็มร้อย" — ตรวจทุกค่าก่อนเขียน ค่าที่หลุดกรอบให้ทิ้ง
ทั้งก้อนแล้วจบด้วย exit code ไม่ใช่เขียนบางส่วนค้างไว้
"""
import argparse
import json
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE_DIR))

import core  # noqa: E402

SNAPSHOT = BASE_DIR / "data" / "vessels.json"

MAX_ROWS = 600            # 2 ปีเต็ม ๆ ราว 240 ลำ ถ้าเกินนี้ผิดปกติ
YEAR_MIN, YEAR_MAX = 2000, 2100
BERTH_MIN, BERTH_MAX = 1, 9
TEXT_MAX = 60

# ปีไหนส่งมาน้อยกว่าครึ่งของที่มีอยู่แล้ว = น่าจะอ่าน Excel ไม่ครบ ไม่ใช่เรือ
# ถูกยกเลิกจริง ๆ ยอมให้ลบทีละเยอะขนาดนั้นไม่ได้ เพราะเว็บจะโล่งไปทั้งปี
SHRINK_GUARD = 0.5

# ฟิลด์ที่ไม่ได้มาจาก Work plan — ต้องยกของเดิมมา ไม่งั้นเขียนทับแล้วหาย
FIGURE_KEYS = ('eta', 'qty', 'qty_actual', 'density', 'surveyor', 'agent',
               'tua', 'plan_lay', 'act_lay', 't_rampup', 't_rampdn')


def _text(val, field, no):
    s = core._as_text(val)
    if len(s) > TEXT_MAX:
        raise ValueError(f"cargo {no}: {field} ยาวเกิน {TEXT_MAX} ตัวอักษร")
    return s


def clean(rows):
    """ตรวจและแปลงข้อมูลที่รับมาเป็น vessel dict — ผิดรูปเมื่อไหร่ raise ทันที

    คืน [(ปี, vessel), ...] เรือที่ยังเป็น preliminary (ไม่มีปี / ไม่มี shipper)
    ถูกตัดทิ้งเงียบ ๆ เหมือนที่ load_vessels ทำ ไม่ถือว่าเป็น error
    """
    if not isinstance(rows, list):
        raise ValueError("ต้องเป็น JSON list")
    if len(rows) > MAX_ROWS:
        raise ValueError(f"ส่งมา {len(rows)} ลำ เกินเพดาน {MAX_ROWS}")

    out = []
    seen = set()
    for i, r in enumerate(rows):
        if not isinstance(r, dict):
            raise ValueError(f"แถวที่ {i} ไม่ใช่ object")

        no = core._cargo_no(r.get('no'))
        if no is None:
            raise ValueError(f"แถวที่ {i} เลข cargo ไม่ถูกต้อง: {r.get('no')!r}")
        if no in seen:
            raise ValueError(f"เลข cargo {no} ส่งมาซ้ำ")
        seen.add(no)

        vessel = _text(r.get('vs'), 'ชื่อเรือ', no)
        shipper = _text(r.get('sh'), 'shipper', no)
        # ไม่มีชื่อเรือ / ยังไม่ระบุ shipper = แถวแผนล่วงหน้า ข้ามเหมือน build ปกติ
        if not vessel or not shipper or shipper.lower() == 'none':
            continue

        day, year = core.parse_arrival(r.get('dt'))
        if day is None or year is None:
            continue                      # preliminary — ยังไม่มีวันที่แน่นอน
        if not (YEAR_MIN <= year <= YEAR_MAX):
            raise ValueError(f"cargo {no}: ปี {year} หลุดกรอบ")
        if not (1 <= day <= 31):
            raise ValueError(f"cargo {no}: วันที่ {day} หลุดกรอบ")

        month = core.MONTHS.get(str(r.get('mm') or '').strip().lower()[:3])
        if month is None:
            raise ValueError(f"cargo {no}: เดือนอ่านไม่ออก: {r.get('mm')!r}")

        try:
            berth = int(r.get('bt'))
        except (TypeError, ValueError):
            berth = 1
        if not (BERTH_MIN <= berth <= BERTH_MAX):
            raise ValueError(f"cargo {no}: berth {berth} หลุดกรอบ")

        nom = _text(r.get('nm'), 'nom type', no)
        if nom and nom not in ('LT', 'Spot'):
            raise ValueError(f"cargo {no}: nom type ต้องเป็น LT หรือ Spot: {nom!r}")

        out.append((year, {
            'month':      month,
            'day':        day,
            'vessel':     vessel,
            'berth':      berth,
            'lm1':        core.parse_lm(_text(r.get('l1'), 'LM1', no)),
            'lm2':        core.parse_lm(_text(r.get('l2'), 'LM2', no)),
            'shipper':    shipper.upper(),
            'nom':        nom,
            'cargo_t1':   core._as_text(no),
            'cargo_cust': _text(r.get('cu'), 'customer cargo no.', no),
        }))
    return out


def apply_plan(by_year, parsed):
    """เขียนชั้นแผนทับทีละปี โดยยกชั้นตัวเลขของเดิมมาด้วย

    คืน (ปีที่แตะ, จำนวนลำที่เปลี่ยน/เพิ่ม, จำนวนลำที่หายไป)
    """
    incoming = {}
    for year, v in parsed:
        incoming.setdefault(year, []).append(v)

    touched, changed, dropped = [], 0, 0
    for year, rows in sorted(incoming.items()):
        old = by_year.get(year, [])
        # เรือที่ยกเลิกไปจริง ๆ ควรหายจากเว็บ แต่ถ้าหายทีเดียวเกินครึ่งแปลว่า
        # อ่าน Excel มาไม่ครบ ไม่ใช่ตารางเปลี่ยน
        if old and len(rows) < len(old) * SHRINK_GUARD:
            raise ValueError(
                f"ปี {year} ส่งมา {len(rows)} ลำ แต่ของเดิมมี {len(old)} ลำ "
                f"— หายเกินครึ่ง ไม่ยอมเขียนทับ")

        old_by_no = {}
        for v in old:
            n = core._cargo_no(v.get('cargo_t1'))
            if n is not None:
                old_by_no[n] = v

        fresh = []
        for v in rows:
            n = core._cargo_no(v['cargo_t1'])
            prev = old_by_no.get(n)
            if prev:
                # ชั้นตัวเลขมาจาก CO Card คนละทาง ยกมาทั้งชุด
                for k in FIGURE_KEYS:
                    if k in prev:
                        v[k] = prev[k]
            fresh.append(v)
        fresh.sort(key=lambda v: (v['month'], v['day']))

        if fresh != old:
            new_nos = {core._cargo_no(v['cargo_t1']) for v in fresh}
            dropped += len([n for n in old_by_no if n not in new_nos])
            changed += sum(1 for v in fresh if v != old_by_no.get(
                core._cargo_no(v['cargo_t1'])))
            by_year[year] = fresh
            touched.append(year)
    return touched, changed, dropped


def main():
    ap = argparse.ArgumentParser()
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--json', help='ข้อมูลเป็นข้อความ JSON')
    g.add_argument('--file', help='อ่านจากไฟล์')
    ap.add_argument('--snapshot', default=str(SNAPSHOT))
    args = ap.parse_args()

    raw = (Path(args.file).read_text(encoding='utf-8') if args.file else args.json)
    try:
        parsed = clean(json.loads(raw))
    except (ValueError, json.JSONDecodeError) as e:
        print(f"[X] ข้อมูลที่ส่งมาใช้ไม่ได้: {e}")
        print("    ไม่แตะ snapshot เดิม")
        return 2

    by_year, meta = core.load_snapshot(args.snapshot)
    try:
        touched, changed, dropped = apply_plan(by_year, parsed)
    except ValueError as e:
        print(f"[X] เขียนไม่ได้: {e}")
        print("    ไม่แตะ snapshot เดิม")
        return 2

    print(f"รับมา {len(parsed)} ลำ -> แตะปี {touched or '-'}, "
          f"เปลี่ยน/เพิ่ม {changed} ลำ, หายไป {dropped} ลำ")
    if not touched:
        print("ไม่มีอะไรเปลี่ยน")
        return 1
    core.save_snapshot(args.snapshot, by_year, meta.get('sources'))
    print("เขียน snapshot แล้ว")
    return 0


if __name__ == '__main__':
    sys.exit(main())
