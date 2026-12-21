"""
อัปเดตเว็บบน GitHub Pages — build หน้าเว็บใหม่ แล้ว commit + push ให้อัตโนมัติ

ปกติเรียกผ่าน UPDATE_WEB.bat (ดับเบิลคลิก) แต่รันตรง ๆ ก็ได้:
    python update_web.py            -> ทุกปีที่มีข้อมูลใน Excel
    python update_web.py 2026 2027  -> ระบุปีเอง
"""
import subprocess
import sys
from datetime import datetime
from pathlib import Path

BASE_DIR = Path(__file__).parent


def git(*args, check=True):
    r = subprocess.run(["git", *args], cwd=BASE_DIR,
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace")
    if check and r.returncode != 0:
        raise RuntimeError((r.stderr or r.stdout).strip())
    return r


def main(year_args):
    print()
    print("=" * 56)
    print("  อัปเดตเว็บตารางเรือ")
    print("=" * 56)

    # ── 1. build ────────────────────────────────────────────────
    print()
    print("[1/4] สร้างหน้าเว็บใหม่จากไฟล์ Excel ...")
    r = subprocess.run([sys.executable, "build_static.py", *year_args],
                       cwd=BASE_DIR)
    if r.returncode != 0:
        raise RuntimeError("สร้างหน้าเว็บไม่สำเร็จ — อ่านข้อความด้านบน")

    # ── 2. ดึงงานที่ GitHub มีเพิ่ม ──────────────────────────────
    # มาโครปิดงานใน CO Card สั่งให้ GitHub Actions commit snapshot ได้เอง
    # ถ้าไม่จัดการก่อน push จะโดนปฏิเสธ ("fetch first") แล้วเว็บค้างอยู่ที่ของเก่า
    # เงียบ ๆ โดยที่เครื่องนี้ commit สะสมไปเรื่อย ๆ
    #
    # ยึดผลที่เพิ่ง build เป็นหลักเสมอ เพราะ build อ่าน Work plan กับ CO Card
    # สด ๆ ทั้งคู่ จึงมีข้อมูลครบกว่า snapshot ที่มาโครส่งไป reset --soft ย้าย
    # ฐานไปที่ origin/main โดยไม่แตะไฟล์ที่ build ไว้ แล้ว commit ทับเป็นก้อนเดียว
    print()
    print("[2/4] ตรวจงานที่ GitHub มีเพิ่ม ...")
    if git("remote", check=False).stdout.strip():
        git("fetch", "origin", check=False)
        behind = git("rev-list", "--count", "HEAD..origin/main",
                     check=False).stdout.strip()
        if behind.isdigit() and int(behind) > 0:
            print(f"      GitHub มี {behind} commit ที่เครื่องนี้ยังไม่มี")
            print("      (มาจากมาโครปิดงาน) — ยึดผลที่เพิ่ง build จาก Excel")
            git("reset", "--soft", "origin/main")
        else:
            print("      ไม่มี — ตรงกันอยู่แล้ว")

    # ── 3. commit ───────────────────────────────────────────────
    print()
    print("[3/4] บันทึกการเปลี่ยนแปลง ...")
    git("add", "-A")
    if git("diff", "--cached", "--quiet", check=False).returncode == 0:
        print("      ไม่มีอะไรเปลี่ยน — เว็บตรงกับ Excel อยู่แล้ว")
        return
    changed = git("diff", "--cached", "--name-only").stdout.strip().splitlines()
    print(f"      มี {len(changed)} ไฟล์เปลี่ยน")
    git("commit", "-m", f"update schedule {datetime.now():%Y-%m-%d %H:%M}")

    # ── 4. push ─────────────────────────────────────────────────
    print()
    print("[4/4] ส่งขึ้น GitHub ...")
    if not git("remote", check=False).stdout.strip():
        print("      ยังไม่ได้ตั้ง remote — ข้ามการ push")
        print("      ตั้งด้วย: git remote add origin <URL ของ repo>")
        return
    r = git("push", check=False)
    if r.returncode != 0:
        print()
        print("!" * 56)
        print("  ส่งขึ้น GitHub ไม่สำเร็จ - เว็บยังเป็นของเก่าอยู่")
        print("!" * 56)
        print((r.stderr or r.stdout).strip())
        raise RuntimeError("push ไม่สำเร็จ")

    url = git("remote", "get-url", "origin", check=False).stdout.strip()
    site = ""
    if "github.com" in url:
        part = url.split("github.com")[-1].lstrip(":/").removesuffix(".git")
        if "/" in part:
            user, repo = part.split("/", 1)
            site = f"https://{user}.github.io/{repo}/"

    print()
    print("-" * 56)
    print("  เสร็จแล้ว! เว็บจะอัปเดตภายใน 1-2 นาที")
    if site:
        print(f"  {site}")
    print("-" * 56)


if __name__ == "__main__":
    try:
        main(sys.argv[1:])
    except Exception as e:
        print()
        print("*" * 56)
        print(f"  ไม่สำเร็จ: {e}")
        print("*" * 56)
        sys.exit(1)
