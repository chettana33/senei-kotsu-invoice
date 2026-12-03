#!/usr/bin/env python3
"""taicho_pdf_auto.py — สร้าง PDF 台帳 อัตโนมัติหลัง cloud apply (เพิ่ม 8 ก.ย. 69)

Task Scheduler: PaTeaw-TaichoPdf (ทุก 10 นาที · ทำงาน จ-ศ 16:00-23:30) — cloud taicho-monitor ทำ apply+LINE แล้ว (16-19:00);
สคริปต์นี้สแกนใบขอรถใน Drive → ใบที่: (1) ยังไม่มี PDF หรือ PDF เก่ากว่าใบ (2) master มีข้อมูลวันนั้น
(apply เสร็จ) → สร้าง PDF (HTML+Edge) + QA (taicho_qa.py)

PDF = สร้างที่เครื่องเท่านั้น (HTML+Edge, rule taicho.md §2) — ไม่แทรก apply / ไม่แตะ cloud / ไม่แตะใบเก่า
ล้ม = exit 1 → task_health alert ผ่าน LastResult (log ลงไฟล์เท่านั้น — รันด้วย pythonw)
"""
import datetime as dt
import json
import os
import subprocess
import sys

TOOLS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TOOLS)
import taicho_gsheets as tg  # noqa: E402

LOG = os.path.join(TOOLS, "taicho_pdf_auto.log")
STATE = os.path.join(TOOLS, "taicho_pdf_auto_state.json")
BUILT = os.path.join(TOOLS, "taicho_pdf_auto_built.json")  # {mmdd: master modifiedTime ตอนสร้าง PDF}
FORM_BASE = tg.FORM_BASE


def log(msg):
    line = f"{dt.datetime.now().isoformat()} {msg}"
    with open(LOG, "a", encoding="utf-8") as fh:
        fh.write(line + "\n")


def load_baseline():
    """baseline_ts = เวลาติดตั้งรอบแรก (กัน rebuild ใบเก่าที่เคยทำ PDF ไว้แล้ว);
    ใบใหม่หลังติดตั้ง + ใบของวันนี้ = สร้างได้เสมอ"""
    try:
        with open(STATE, encoding="utf-8") as fh:
            return json.load(fh).get("baseline_ts", 0.0)
    except (OSError, ValueError):
        return 0.0


def save_baseline(ts):
    with open(STATE, "w", encoding="utf-8") as fh:
        json.dump({"baseline_ts": ts}, fh, ensure_ascii=False, indent=2)


def load_built():
    """{mmdd: master modifiedTime ตอนสร้าง PDF ล่าสุด} — เทียบเวลา server-vs-server
    (ไม่พึ่ง mtime เครื่อง → ไม่มีปัญหา clock skew ทำให้ rebuild วน)"""
    try:
        with open(BUILT, encoding="utf-8") as fh:
            d = json.load(fh)
            return {k: float(v) for k, v in d.items()} if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_built(d):
    with open(BUILT, "w", encoding="utf-8") as fh:
        json.dump(d, fh, ensure_ascii=False, indent=2)


def find_python_exe():
    """QA child รันด้วย python.exe (ไม่ใช่ pythonw — กัน stdout หาย)"""
    exe = sys.executable or "python"
    alt = exe.replace("pythonw.exe", "python.exe")
    return alt if os.path.exists(alt) else exe


WINDOW_START = dt.time(16, 0)
WINDOW_END = dt.time(23, 30)  # 10 ก.ย. 69: 19:40→20:00 · 22 ต.ค. 69: 20:00→23:30


def in_window(now=None):
    """จ-ศ ภายในหน้าต่างสร้าง PDF — แยกเป็นฟังก์ชันเพื่อเทสได้ (22 ต.ค. 69)

    ขยาย 20:00→23:30 เพราะเครื่องเข้า sleep 17:05-20:27 (ใบ 1022 เข้า 17:20) แล้วตื่นมา 20:33
    = เลยหน้าต่างไปแล้ว ⇒ คืนนั้นไม่มี PDF เลย · ถึง 23:30 = ตื่นเมื่อไรก็ยังสร้างทัน
    """
    now = now or dt.datetime.now()
    return now.weekday() < 5 and WINDOW_START <= now.time() <= WINDOW_END


def main():
    # Task รันทุก 10 นาที (24/7) — ทำงานเฉพาะใน `in_window()` (ใบ 千栄 มา 16-19 · cloud apply ถึง 19:55
    # → ต้องมีรอบหลัง 19:55 ไว้ rebuild PDF)
    # นอก window/วันหยุด = ออกเงียบ กันอ่าน master นอกเวลา (429) — 9 ก.ย. 69
    if not in_window():
        return 0
    baseline = load_baseline()
    if baseline <= 0:  # รอบแรก = ตั้ง baseline ตอนนี้ (ไม่ rebuild ใบเก่า)
        baseline = dt.datetime.now().timestamp()
        save_baseline(baseline)
        log(f"baseline ตั้งแล้ว: {dt.datetime.fromtimestamp(baseline).isoformat()}")
    today = dt.date.today().day
    now_mm = dt.date.today().month
    # master อ่านครั้งเดียว (กัน 429) — keys = เดือนที่ active ใน tab ปัจจุบัน (เลื่อน 4 เดือน)
    try:
        taicho = tg.read_taicho()
    except Exception as e:  # noqa: BLE001
        log(f"FAIL read master: {type(e).__name__}: {e}")
        return 1
    # modifiedTime ของ master (Drive) — ใบวันนี้ต้อง rebuild ถ้า master ถูกแก้หลัง PDF เกิด
    # (cloud apply รอบสุดท้าย 19:55 · เดิมเทียบแค่ mtime ของใบ → PDF ค้างเวอร์ชันเก่าทั้งคืน · 10 ก.ย. 69)
    try:
        master_mt = tg.master_modified_epoch()
    except Exception as e:  # noqa: BLE001
        master_mt = 0.0
        log(f"WARN read master modifiedTime: {type(e).__name__}: {e}")
    built = load_built()  # {mmdd: master modifiedTime ตอนสร้าง PDF ล่าสุด}
    made = []  # (mmdd, pdf_path)
    for mm in sorted(k for k in taicho.keys() if isinstance(k, int)):
        month_dir = os.path.join(FORM_BASE, f"{mm}月")
        if not os.path.isdir(month_dir):
            continue
        cells = (taicho.get(mm) or {}).get("cells", {})
        try:
            names = sorted(os.listdir(month_dir))
        except OSError:
            continue
        for fn in names:
            # ใบขอรถ: MMDD_千栄交通㈱_貸切バス手配依頼書.xlsx
            if not (fn.endswith(".xlsx") and len(fn) >= 4 and fn[:4].isdigit()
                    and "_千栄交通" in fn and int(fn[:2]) == mm):
                continue
            # 11 พ.ย. 69 (มติพี่เจ): ไฟล์ที่พี่เจ/千栄 ทิ้งไว้ (เช่น `1110_…❌.xlsx`) = ไม่ต้องสร้าง PDF
            if "❌" in fn:
                continue
            leaf = os.path.join(month_dir, fn)
            leaf_mtime = os.path.getmtime(leaf)
            # 🔴 11 พ.ย. 69 (มติพี่เจ): 千栄 ตั้งชื่อไฟล์ซ้ำ/ไม่ตรงวัน (ส่งใบ "1110" ทั้งวันที่ 10 และ 11 พ.ย.)
            #   ⇒ ยึด "วันเวลาที่เมล์เข้า" (mtime ของไฟล์ที่ลง Drive) เป็นตัวตัดสินชื่อ PDF
            #   ไฟล์ที่เข้าถึงวันนี้ = PDF ชื่อ "วันนี้" (1111) แม้ในชื่อไฟล์จะเขียน 1110
            leaf_dt = dt.datetime.fromtimestamp(leaf_mtime)
            arrived_today = leaf_dt.date() == dt.date.today()
            mmdd = dt.date.today().strftime("%m%d") if arrived_today else fn[:4]
            # ใบเก่าที่เคยทำ PDF ไว้แล้ว (ก่อนติดตั้ง) = ไม่แตะ — สร้างเฉพาะใบใหม่/ใบวันนี้
            is_today = arrived_today or (int(mmdd[2:]) == today and int(mmdd[:2]) == now_mm)
            if leaf_mtime < baseline and not is_today:
                continue
            pdf_name = tg.pdf_filename(mm, mmdd)
            pdf_path = os.path.join(month_dir, pdf_name)
            pdf_mtime = os.path.getmtime(pdf_path) if os.path.exists(pdf_path) else 0.0
            # ใบวันนี้: rebuild ถ้า (ก) ยังไม่มี PDF (ข) ใบใหม่กว่า PDF (ค) master ถูกแก้หลังสร้าง PDF
            #   (ค) ใช้ master modifiedTime เทียบกับค่าที่บันทึกตอนสร้าง → ไม่พึ่ง mtime เครื่อง
            # ใบเก่า: พฤติกรรมเดิม (PDF ใหม่กว่า/เท่าใบ = สร้างแล้ว)
            if is_today:
                need = (pdf_mtime == 0 or leaf_mtime > pdf_mtime
                        or master_mt > built.get(mmdd, 0.0) + 1)
            else:
                need = pdf_mtime == 0 or pdf_mtime < leaf_mtime
            if not need:
                continue
            if is_today and pdf_mtime:
                log(f"REBUILD {mmdd}: master ใหม่กว่า PDF (master={master_mt:.0f} "
                    f"built={built.get(mmdd, 0.0):.0f} pdf_mtime={pdf_mtime:.0f})")
            day = int(mmdd[2:])
            if day not in cells:
                if is_today:
                    # ใบวันนี้: 千栄 อาจยังไม่ลงรายการวันที่ตัวเอง (เช่น 9/9/69) แต่ master เปลี่ยน
                    # จากรายการวันอื่นในใบแล้ว → สร้าง PDF snapshot รายวันได้ (9 ก.ย. 69)
                    log(f"BUILD {mmdd} (snapshot ใบวันนี้ — ใบไม่มี cell {mm}月{day:02d})")
                else:
                    log(f"SKIP {mmdd}: ยังไม่ apply ลง master (ไม่มี cell {mm}月{day:02d}) — รอรอบหน้า")
                    continue
            log(f"BUILD {mmdd}: ใบ {fn} -> {pdf_name}")
            try:
                tg.export_pdf(pdf_name, month_dir)  # HTML+Edge primary (taicho_pdf.build_pdf)
            except Exception as e:  # noqa: BLE001
                log(f"BUILD FAIL {mmdd}: {type(e).__name__}: {e}")
                return 1
            made.append((mmdd, pdf_path))
    fails = 0
    py = find_python_exe()
    qa = os.path.join(TOOLS, "taicho_qa.py")
    for mmdd, pdf_path in made:
        try:
            r = subprocess.run([py, qa, pdf_path], capture_output=True, text=True,
                               timeout=240, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            out = r.stdout + r.stderr
        except Exception as e:  # noqa: BLE001
            log(f"QA ERROR {pdf_path}: {type(e).__name__}: {e}")
            fails += 1
            continue
        if r.returncode == 0 and "QA PASS" in out:
            log(f"QA PASS {pdf_path}")
            # จำ master **หลัง** QA ผ่าน (22 ต.ค. 69 — review มุมคนนอก) — เดิมบันทึกก่อน QA
            # ⇒ QA FAIL ค้าง: PDF เสีย + รอบหน้า need=False + LastResult 0 = ไม่มีใครรู้
            # ตอนนี้ QA FAIL = ไม่บันทึก ⇒ รอบถัดไป (master ใหม่กว่า built) สร้างซ้ำเอง
            built[mmdd] = master_mt
            save_built(built)
        else:
            fails += 1
            log(f"QA FAIL {pdf_path}: {out[-300:]}")
    if not made:
        log("ไม่มีใบใหม่ (PDF ล่าสุดครบทุกใบ) — exit 0")
    return 1 if fails else 0


def _parse_args(argv):
    """11 พ.ย. 69: เพิ่ม argparse (เดิมไม่มี ⇒ `--help` = รันงานจริงเหมือน taicho_auto)
    ที่นี่ default ยังต้อง "ทำงาน" เพราะ Task Scheduler เรียกเปล่า ๆ ทุก 10 นาที
    ⇒ ไม่ใส่ flag = ทำงาน · `--help` = ดูวิธีใช้ · flag แปลก = exit 2 (ไม่รัน)"""
    import argparse

    ap = argparse.ArgumentParser(description="สร้าง PDF 台帳 อัตโนมัติ (Task ทุก 10 นาที 16:00-23:30)")
    ap.add_argument("--run", action="store_true", help="ไม่จำเป็น — รันเปล่า ๆ ก็ทำงาน (มีไว้ให้เรียกชัดเจน)")
    return ap.parse_args(argv)


if __name__ == "__main__":
    _parse_args(sys.argv[1:])
    raise SystemExit(main())
