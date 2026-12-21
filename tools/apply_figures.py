"""แปะตัวเลขจาก CO Card ที่ macro ตอนปิดงานส่งมา ลงใน data/vessels.json

    python tools/apply_figures.py --json '<json>'
    python tools/apply_figures.py --file figures.json

รูปแบบที่รับ: list ของ object อย่างละลำ
    [{"no":995,"qty":212471,"act":211268.418,"pob":"2026-12-17T06:00:00",
      "sv":"SGS","ag":"GAC","tua":36,"pl":25,"al":22.733,"ru":3.45,"rd":1.933}]

ข้อมูลนี้มาจากไฟล์ Excel ที่ทั้งทีมเปิดได้ และส่งมาด้วย token ที่ฝังในไฟล์นั้น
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

MAX_ROWS = 300            # macro ส่งมาไม่กี่ลำ ถ้าเกินนี้ผิดปกติ
CARGO_MIN, CARGO_MAX = 1, 100000
# ขอบเขตที่เป็นไปได้จริงของแต่ละค่า (ปริมาณเป็น m3, เวลาเป็นชั่วโมง)
BOUNDS = {
    'qty': (0, 300000), 'act': (0, 300000),
    'tua': (0, 240), 'pl': (0, 240), 'al': (0, 240),
    'ru': (0, 48), 'rd': (0, 48),
}
TEXT_MAX = 60


def clean(rows):
    """ตรวจและล้างข้อมูลที่รับมา — ผิดรูปเมื่อไหร่ raise ทันที"""
    if not isinstance(rows, list):
        raise ValueError("ต้องเป็น JSON list")
    if len(rows) > MAX_ROWS:
        raise ValueError(f"ส่งมา {len(rows)} ลำ เกินเพดาน {MAX_ROWS}")
    out = []
    for i, r in enumerate(rows):
        if not isinstance(r, dict):
            raise ValueError(f"แถวที่ {i} ไม่ใช่ object")
        no = core._cargo_no(r.get('no'))
        if no is None or not (CARGO_MIN <= no <= CARGO_MAX):
            raise ValueError(f"แถวที่ {i} เลข cargo ไม่ถูกต้อง: {r.get('no')!r}")
        row = {'no': no}
        # คีย์ที่ไม่มีในก้อนที่ส่งมา = ยังบอกไม่ได้ ไม่ต้องแตะค่าเดิมบนเว็บ
        # คีย์ที่มีแต่เป็น null/ว่าง/0 = ช่องใน CO Card ว่างจริง สั่งล้างค่าเดิม
        for k, (lo, hi) in BOUNDS.items():
            if k not in r:
                continue
            v = r[k]
            if v is None or v == '' or v == 0:
                row[k] = None
                continue
            try:
                f = float(v)
            except (TypeError, ValueError):
                continue          # '#N/A' ฯลฯ ถือว่ายังบอกไม่ได้ ข้ามไป
            if not (lo <= f <= hi):
                raise ValueError(f"cargo {no}: {k}={f} หลุดกรอบ {lo}-{hi}")
            row[k] = f
        for k in ('sv', 'ag'):
            if k not in r:
                continue
            v = r[k]
            if v is None or (isinstance(v, str) and not v.strip()):
                row[k] = None
            elif isinstance(v, str):
                if len(v) > TEXT_MAX:
                    raise ValueError(f"cargo {no}: {k} ยาวเกิน {TEXT_MAX} ตัวอักษร")
                row[k] = v.strip()
        if r.get('pob') not in (None, '', 0):
            row['pob'] = r['pob']
        out.append(row)
    return out


def main():
    ap = argparse.ArgumentParser()
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument('--json', help='ข้อมูลเป็นข้อความ JSON')
    g.add_argument('--file', help='อ่านจากไฟล์')
    ap.add_argument('--snapshot', default=str(SNAPSHOT))
    args = ap.parse_args()

    raw = (Path(args.file).read_text(encoding='utf-8') if args.file else args.json)
    try:
        rows = clean(json.loads(raw))
    except (ValueError, json.JSONDecodeError) as e:
        print(f"[X] ข้อมูลที่ส่งมาใช้ไม่ได้: {e}")
        print("    ไม่แตะ snapshot เดิม")
        return 2

    by_year, meta = core.load_snapshot(args.snapshot)
    ships, fields, missing = core.apply_figures(by_year, rows)
    print(f"รับมา {len(rows)} ลำ -> อัปเดต {ships} ลำ, {fields} ค่า")
    if missing:
        # เรือที่ยังไม่มีใน Work plan snapshot — ไม่ใช่ error เดี๋ยวรอบหน้าก็เจอ
        print(f"    ยังไม่มีใน snapshot (ข้ามไป): {missing}")
    if not fields:
        print("ไม่มีอะไรเปลี่ยน")
        return 1
    core.save_snapshot(args.snapshot, by_year, meta.get('sources'))
    print("เขียน snapshot แล้ว")
    return 0


if __name__ == '__main__':
    sys.exit(main())
