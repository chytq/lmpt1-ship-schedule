"""
สร้างเว็บแบบ static (ไฟล์ HTML ล้วน ไม่ต้องมี server)

รัน:  python build_static.py            -> สร้างปีปัจจุบัน
      python build_static.py 2026       -> ระบุปี
      python build_static.py 2025 2026  -> หลายปี

ผลลัพธ์อยู่ในโฟลเดอร์ docs/ — คือโฟลเดอร์ที่ GitHub Pages ใช้เสิร์ฟเว็บ
พอ build เสร็จแค่ git commit + push เว็บก็อัปเดตเอง
"""
import json
import re
import shutil
import sys
from datetime import date, datetime
from pathlib import Path

from app import app

BASE_DIR = Path(__file__).parent
DIST = BASE_DIR / "docs"

# JS ที่ใช้แทนการ submit form (static ไม่มี server ให้ submit)
NAV_JS = """
<script>
function _go(){
  var m = document.querySelector('select[name=month]').value.padStart(2,'0');
  var y = document.querySelector('select[name=year]').value;
  location.href = '%PREFIX%' + y + '-' + m + '.html';
}
</script>
"""


def to_static(html, built_years, prefix=""):
    """แปลง HTML จาก Flask ให้ทำงานได้แบบไฟล์ล้วน

    prefix คือคำนำหน้าชื่อไฟล์ของชุดนั้น ("" = สาธารณะ, "staff-" = หน้าพนักงาน)
    """
    # 1) dropdown เปลี่ยนหน้าด้วย JS แทน form submit
    html = html.replace('onchange="this.form.submit()"', 'onchange="_go()"')
    # 2) path รูปภาพ: /static/img/x.png -> static/img/x.png (relative)
    html = html.replace('"/static/', '"static/')
    # 3) เอา auto-reload ทุก 5 นาทีออก (static ไม่มีอะไรให้ reload)
    html = re.sub(r"<script>\s*//[^\n]*\n\s*setTimeout.*?</script>", "", html, flags=re.S)
    # 4) route -> ชื่อไฟล์
    html = html.replace('href="/dashboard"', 'href="dashboard.html"')
    html = html.replace('href="/ims"', 'href="ims.html"')
    html = html.replace('href="/staff"', 'href="staff.html"')
    html = html.replace('href="/"', 'href="index.html"')
    # 5) ตัดปีที่ไม่ได้ build ออกจาก dropdown — ไม่งั้นเลือกแล้วเจอ 404
    ok = {str(y) for y in built_years}
    html = re.sub(
        r'\s*<option value="(\d{4})"[^>]*>\s*\d{4}\s*</option>',
        lambda m: m.group(0) if m.group(1) in ok else "",
        html)
    # 6) ใส่ JS นำทาง (ให้ไปไฟล์ชุดเดียวกับหน้าที่กำลังดูอยู่)
    html = html.replace("</body>", NAV_JS.replace("%PREFIX%", prefix) + "</body>")
    return html


class SampleDataRefused(RuntimeError):
    """กันไม่ให้เอาข้อมูลตัวอย่างขึ้นเว็บสาธารณะ"""


def assert_real_data():
    """ตรวจก่อนเสมอว่ากำลังใช้ข้อมูลจริง และ "อ่านได้จริง"

    นี่คือด่านสำคัญ: ถ้าไฟล์ Excel หายไปหรืออ่านไม่ได้ชั่วคราว (OneDrive กำลัง
    sync, Excel ล็อกไฟล์อยู่ตอนเซฟ) ต้องหยุด ไม่ใช่สร้างเว็บเปล่าทับของดี

    เช็คแค่ path.exists() ไม่พอ — เคยเกิดจริงมาแล้วว่าไฟล์มีอยู่แต่เปิดไม่ได้
    (Errno 13 Permission denied) แล้วเว็บสาธารณะกลายเป็นปฏิทินเปล่า
    """
    import app as _app
    import core
    # โหมด snapshot: ไม่มีไฟล์ Excel ให้ตรวจ แต่ยังต้องพิสูจน์ว่าอ่าน snapshot ได้จริง
    snap = _app.snapshot_data()
    if snap is not None:
        if not snap[0] or not any(snap[0].values()):
            raise SampleDataRefused(
                "snapshot อ่านได้แต่ไม่มีเรือสักลำ — ยังไม่แตะเว็บของเดิม")
        return _app.snapshot_source(), "snapshot"
    if _app.USE_SNAPSHOT:
        raise SampleDataRefused(
            f"ตั้ง USE_SNAPSHOT=1 ไว้แต่ไม่พบไฟล์ {_app.SNAPSHOT_FILE}")
    path, kind = _app.excel_source()
    if kind == "sample" or _app.USE_SAMPLE:
        raise SampleDataRefused(
            "กำลังอยู่ในโหมดข้อมูลตัวอย่าง (USE_SAMPLE=1) — ไม่สร้างเว็บให้\n"
            "     ข้อมูลสมมติห้ามขึ้นเว็บสาธารณะ ถ้าจะ build จริงให้ปิด USE_SAMPLE ก่อน")
    if path is None:
        raise SampleDataRefused(
            f"หาไฟล์ Excel จริงไม่เจอ: {_app.DEFAULT_EXCEL}\n"
            "     ตรวจว่าไฟล์ยังอยู่และ OneDrive sync เสร็จแล้ว — ยังไม่แตะเว็บของเดิม")
    # ต้องเปิดและ parse ได้จริง ไม่ใช่แค่มีไฟล์
    try:
        years = core.available_years(path, _app.DEFAULT_SHEET)
    except PermissionError as e:
        raise SampleDataRefused(
            f"เปิดไฟล์ Excel ไม่ได้ (ถูกล็อกอยู่): {e}\n"
            "     มักเกิดตอนเปิดไฟล์ค้างใน Excel หรือ OneDrive กำลัง sync\n"
            "     ยังไม่แตะเว็บของเดิม — จะลองใหม่รอบหน้า") from e
    except Exception as e:
        raise SampleDataRefused(
            f"อ่านไฟล์ Excel ไม่สำเร็จ: {type(e).__name__}: {e}\n"
            "     ยังไม่แตะเว็บของเดิม") from e
    if not years:
        raise SampleDataRefused(
            "อ่านไฟล์ได้แต่ไม่พบข้อมูลปีใด ๆ เลย — น่าจะผิดปกติ ยังไม่แตะเว็บของเดิม")
    return path, kind


def pick_landing(years):
    """เดือนที่จะให้เปิดเป็นหน้าแรก

    ใช้ "เดือนของเรือลำถัดไปที่ยังไม่ถึงวัน" ไม่ใช่เดือนปัจจุบันตรง ๆ
    พอเรือลำสุดท้ายของเดือนผ่านไปแล้ว หน้าแรกจะข้ามไปเดือนถัดไปให้เอง
    ถ้าไม่เหลือเรือข้างหน้าแล้ว ค่อยกลับไปใช้เดือนปัจจุบัน
    """
    import app as _app
    import core
    now = datetime.now()
    today = now.date()
    excel = _app.find_excel()

    if excel is not None:
        for y in [y for y in sorted(years) if y >= now.year]:
            try:
                vessels, _ = core.load_vessels(
                    excel, _app.DEFAULT_SHEET, y, range(1, 13),
                    cocard_path=_app.cocard_source())
            except Exception:
                break                      # อ่านไม่ได้ ใช้วิธีสำรองด้านล่าง
            for v in vessels:              # เรียงตาม (เดือน, วัน) มาแล้ว
                try:
                    d = date(y, v["month"], v["day"])
                except ValueError:
                    continue
                if d >= today:
                    return y, v["month"]

    # ไม่มีเรือข้างหน้าเลย -> เดือนปัจจุบัน (หรือปีล่าสุดที่ build ไว้)
    if now.year in years:
        return now.year, now.month
    newest = max(years)
    return newest, (now.month if newest >= now.year else 12)


def build(years):
    assert_real_data()
    now = datetime.now()

    # ── render ทุกหน้าเก็บในหน่วยความจำก่อน ยังไม่แตะไฟล์เดิมเลย ──
    # ถ้ามีหน้าไหนพัง จะ raise ออกไปโดยที่เว็บของเดิมยังอยู่ครบ
    # (เคยพลาดมาแล้ว: ลบไฟล์เก่าก่อน render พอ render พังเลยเหลือโฟลเดอร์ว่าง)
    # สร้างสองชุด: สาธารณะ (ไม่มี shipper) และ staff (เต็ม, ล็อกรหัส)
    rendered = {}
    with app.test_client() as c:
        for route, prefix, label in (("/", "", "สาธารณะ"), ("/staff", "staff-", "staff")):
            for year in years:
                for month in range(1, 13):
                    r = c.get(f"{route}?month={month}&year={year}")
                    name = f"{prefix}{year}-{month:02d}.html"
                    if r.status_code != 200:
                        raise SampleDataRefused(
                            f"หน้า {name} ตอบ HTTP {r.status_code} — ยกเลิกทั้งชุด")
                    html = r.get_data(as_text=True)
                    if '<div class="error">' in html:
                        raise SampleDataRefused(
                            f"หน้า {name} มี error อยู่ในหน้า — ยกเลิกทั้งชุด\n"
                            "     ไม่ปล่อยหน้าที่มี error ขึ้นเว็บสาธารณะ")
                    rendered[name] = to_static(html, years, prefix)
            print(f"  {label}: สร้าง {len(years) * 12} หน้า")

    # ── ถึงตรงนี้แปลว่าทุกหน้าดีหมดแล้ว ค่อยเขียนทับของเดิม ──
    DIST.mkdir(exist_ok=True)
    for old in DIST.glob("*.html"):
        old.unlink()
    shutil.copytree(BASE_DIR / "static", DIST / "static", dirs_exist_ok=True)

    pages = 0
    for name, html in rendered.items():
        (DIST / name).write_text(html, encoding="utf-8")
        pages += 1

    ly, lm = pick_landing(years)
    print(f"  หน้าแรกชี้ไปที่: {ly}-{lm:02d}")
    years_js = ",".join(str(y) for y in sorted(years))
    for fname, prefix in (("index.html", ""), ("staff.html", "staff-")):
        write_landing(fname, prefix, f"{prefix}{ly}-{lm:02d}.html", years_js)

    write_extras(years)
    write_snapshot(years)
    size_mb = sum(f.stat().st_size for f in DIST.rglob("*") if f.is_file()) / 1024 / 1024
    print()
    print(f"เสร็จ — {pages} หน้า, รวม {size_mb:.1f} MB")
    print(f"อยู่ที่: {DIST}")
    print()
    print("อัปเดตเว็บ:  git add -A  &&  git commit -m \"update schedule\"  &&  git push")


def write_snapshot(years):
    """เก็บเรือที่แกะจาก Excel แล้วลง data/vessels.json

    นี่คือไฟล์ที่ทำให้ build เว็บได้โดยไม่ต้องมี Excel — GitHub Actions ใช้ไฟล์นี้
    คู่กับตัวเลขที่ macro ตอนปิดงานส่งมา ถ้ากำลัง build จาก snapshot อยู่แล้ว
    ก็ไม่ต้องเขียนทับตัวเอง
    """
    import app as _app
    import core
    if _app.snapshot_data() is not None:
        return
    by_year, sources = {}, {}
    excel = _app.find_excel()
    co = _app.cocard_source()
    for y in sorted(years):
        v, _ = core.load_vessels(excel, _app.DEFAULT_SHEET, y, range(1, 13),
                                 cocard_path=co)
        if v:
            by_year[y] = v
    for key, f in (("workplan", excel), ("cocard", co)):
        if f:
            f = Path(f)
            sources[f"{key}_name"] = f.name
            sources[f"{key}_mtime"] = datetime.fromtimestamp(
                f.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
    n = core.save_snapshot(_app.SNAPSHOT_FILE, by_year, sources)
    print(f"  data/vessels.json: {n} รายการ  (ใช้ build โดยไม่ต้องมี Excel)")


def write_landing(fname, prefix, landing, years_js):
    """หน้าเปลี่ยนทางที่เลือกเดือนตอน "เปิดหน้า" ไม่ใช่ตอน build

    ถ้าฝังเดือนไว้ตายตัว พอไฟล์ Excel ไม่ถูกแก้หลายวันจนเรือหมดเดือน
    หน้าแรกจะค้างอยู่เดือนเก่า เพราะไม่มีการ build ใหม่
    ค่า landing ที่ build ไว้ใช้เป็นตัวสำรองกรณีโหลด vessels.json ไม่ได้
    """
    (DIST / fname).write_text(f"""<!doctype html>
<html lang="th"><head><meta charset="utf-8">
<title>LNG Vessel Schedule</title>
<link rel="icon" href="static/img/ship_berth1.png">
<link rel="stylesheet" href="static/fonts.css">
<noscript><meta http-equiv="refresh" content="0; url={landing}"></noscript>
<style>
  body {{ font-family: var(--font-ui); background:#F0F2F5; color:#555;
         display:flex; align-items:center; justify-content:center;
         height:100vh; margin:0; font-size:.95rem; }}
  a {{ color:#1A2340; }}
</style></head>
<body>
<p>กำลังเปิดตารางเรือ… <a id="fb" href="{landing}">คลิกที่นี่ถ้าไม่เด้งอัตโนมัติ</a></p>
<script>
(function () {{
  var BUILT = '{landing}';                 // เดือนที่คำนวณไว้ตอน build (ตัวสำรอง)
  var PREFIX = '{prefix}';
  var YEARS = [{years_js}];
  function go(href) {{ location.replace(href); }}
  function pad(n) {{ return (n < 10 ? '0' : '') + n; }}

  var done = false;
  var timer = setTimeout(function () {{ if (!done) {{ done = true; go(BUILT); }} }}, 2500);

  fetch('vessels.json', {{ cache: 'no-cache' }})
    .then(function (r) {{ if (!r.ok) throw 0; return r.json(); }})
    .then(function (rows) {{
      if (done) return;
      var t = new Date(); t.setHours(0, 0, 0, 0);
      var best = null;
      rows.forEach(function (v) {{
        if (YEARS.indexOf(v.y) < 0) return;
        var d = new Date(v.y, v.m - 1, v.d);
        if (d >= t && (!best || d < best.d)) best = {{ d: d, y: v.y, m: v.m }};
      }});
      done = true; clearTimeout(timer);
      go(best ? PREFIX + best.y + '-' + pad(best.m) + '.html' : BUILT);
    }})
    .catch(function () {{ if (!done) {{ done = true; clearTimeout(timer); go(BUILT); }} }});
}})();
</script>
</body></html>""", encoding="utf-8")


def write_extras(years):
    # หน้าที่ล็อกด้วยรหัสผ่านฝั่งเบราว์เซอร์ — โครงหน้าเหมือนกัน แปลง route เป็นชื่อไฟล์
    with app.test_client() as c:
        for route, fname in (("/dashboard", "dashboard.html"), ("/ims", "ims.html")):
            r = c.get(route)
            if r.status_code != 200:
                raise SampleDataRefused(
                    f"หน้า {route} ตอบ HTTP {r.status_code} — ยกเลิกทั้งชุด")
            page = r.get_data(as_text=True).replace('"/static/', '"static/')
            # ในเว็บ static เป็นไฟล์ ไม่ใช่ route
            page = page.replace('href="/dashboard"', 'href="dashboard.html"')
            page = page.replace('href="/ims"', 'href="ims.html"')
            page = page.replace('href="/staff"', 'href="staff.html"')
            page = page.replace('href="/"', 'href="index.html"')
            (DIST / fname).write_text(page, encoding="utf-8")
            print(f"  {fname}: สร้างแล้ว")

    # ข้อมูลเรือ 2 ชุด: สาธารณะ (ไม่มี shipper) และ staff (เต็ม)
    import app as _app
    for fname, is_pub in (("vessels.json", True), ("vessels-staff.json", False)):
        payload = _app.vessels_payload(years, public=is_pub)
        (DIST / fname).write_text(
            json.dumps(payload, ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8")
        print(f"  {fname}: {len(payload)} รายการ"
              + ("  (ตัด shipper/ปริมาณออก)" if is_pub else ""))

    # GitHub Pages จะข้ามไฟล์/โฟลเดอร์ที่ขึ้นต้นด้วย _ ถ้าไม่มีไฟล์นี้
    (DIST / ".nojekyll").write_text("", encoding="utf-8")


def default_years():
    """ไม่ระบุปีมา -> ทุกปีที่มีข้อมูลใน Excel + ปีปัจจุบันเสมอ

    - รวมปีเก่าไว้ด้วย ไม่งั้นหน้าเว็บของปีที่ผ่านมาจะหายไปตอน push
    - บวกปีปัจจุบันเข้าไปเสมอ เผื่อกรณีขึ้นปีใหม่แล้วยังไม่ได้ลงข้อมูลปีนั้น
      จะได้มีหน้าปฏิทินเปล่าของปีปัจจุบันให้เปิดดู ไม่ใช่ค้างอยู่ที่ปีเก่า
    """
    import app as _app
    import core
    now_year = datetime.now().year
    snap = _app.snapshot_data()
    if snap is not None:
        return sorted(set(snap[0]) | {now_year})
    excel = _app.find_excel()
    if excel is None:
        return [now_year]
    try:
        years = core.available_years(excel, _app.DEFAULT_SHEET)
    except Exception:
        years = []
    return sorted(set(years) | {now_year})


if __name__ == "__main__":
    try:
        path, _ = assert_real_data()
    except SampleDataRefused as e:
        print()
        print(f"  [X] {e}")
        sys.exit(2)
    print(f"ข้อมูลจาก: {path}")
    args = [int(a) for a in sys.argv[1:]] or default_years()
    print(f"สร้างเว็บ static ปี {', '.join(map(str, args))} ...")
    build(args)
