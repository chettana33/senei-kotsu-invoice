#!/usr/bin/env python3
"""king-bus-taicho — 台帳 workflow บน Google Sheets (ไฟล์หลัก).

Subcommands:
  status                 - โชว์台帳เดือน 8-10 จาก Google Sheets
  diff  --form <xlsx>    - เทียบใบขอรถล่าสุดกับ台帳 (แสดงสิ่งที่ต้องลง/แก้/ลบ)
  apply --form <xlsx>    - เขียนผล diff ลง Google Sheets จริง
  pdf   --date <MMDD>    - export PDF แนวนอน A4 ช่วง A14:AG59 (ชื่อตามแพตเทิร์น MMDD)

ตัวอย่าง:
  python tools/taicho_gsheets.py status
  python tools/taicho_gsheets.py diff --form "H:\\...\\8月\\0817_....xlsx"
  python tools/taicho_gsheets.py apply --form "H:\\...\\8月\\0817_....xlsx"
  python tools/taicho_gsheets.py pdf --date 0817
"""
import argparse
import datetime
import io
import json
import os
import re
import sys
import time
import unicodedata
import urllib.parse
import urllib.request

from collections import Counter

import openpyxl

SHEET_ID = "1H2WE2D8ZXrAI4jdOUm2N6DYGCWVD1SrYy9BqAfRFdC0"  # master จริง (พี่เจยืนยัน 29 ส.ค. 69) — เดิม 1LSQqblDx... ผิดไฟล์
SHEET_NAME = "千栄1568 9月-12月(2026)"  # ตาราง 4 เดือนเลื่อน (9-12, 10-1, ...) — rename จาก 7月-10月 31 ส.ค. 69; ใช้ find_main_tab() หา tab จริงอัตโนมัติ
GID = "1801459155"
CRED = r"C:\Users\chett\.google_workspace_mcp\credentials\kimonoland.jp1@gmail.com.sheets.json"
FORM_BASE = r"H:\My Drive\チェー（個人）\King BUS\台帳入力（配車時間入力）\2026"

# tab ของใบขอรถ -> เดือน (SOP: ตรวจ 26.8-26.12 และ 27.01-27.03)
TAB_MONTHS = {
    "26.8": 8, "26.9": 9, "26.10": 10, "26.11": 11, "26.12": 12,
    "27.01": 1, "27.02": 2, "27.03": 3,
}


# ---------------- Google API ----------------

def get_token():
    with open(CRED) as f:
        c = json.load(f)
    body = urllib.parse.urlencode({
        "client_id": c["client_id"],
        "client_secret": c["client_secret"],
        "refresh_token": c["refresh_token"],
        "grant_type": "refresh_token",
    }).encode()
    req = urllib.request.Request("https://oauth2.googleapis.com/token", data=body)
    return json.load(urllib.request.urlopen(req, timeout=20))["access_token"]


TAB_RE = re.compile(r"^千栄1568 (\d+)月-(\d+)月(?:\((\d{4})\))?\s*$")


def main_tab_key(title):
    """คีย์เรียงแท็บ台帳 หลัก = (ปีที่ "เดือนแรก" ของหน้าต่างเริ่ม, เดือนแรก) — คืน None = ไม่ใช่แท็บหลัก

    ทำไมต้องมีปี (review มุมคนนอก 1 ต.ค. 69): ชื่อ tab ลงท้ายด้วยปีของ "เดือนสุดท้าย" (มติพี่เจ 1 ต.ค. 69)
    ⇒ `10月-1月(2027)` เริ่ม ต.ค. 2026 · ถ้าเรียงด้วยเดือนแรกอย่างเดียว (เดิม = max M0)
    พอขึ้นปีใหม่ `1月-4月(2027)` (M0=1) จะแพ้ `12月-3月(2027)` (M0=12) → เลือกแท็บเก่า → rotate
    วนซ้ำ + `HTTP 400` ทั้งวัน แบบเดียวกับบั๊ก 1 ต.ค. 69"""
    m = TAB_RE.match(title)
    if not m:
        return None
    m0, m3 = int(m.group(1)), int(m.group(2))
    year = int(m.group(3)) if m.group(3) else 0
    start_year = year - 1 if (year and m0 > m3) else year
    return (start_year, m0)


def pick_main_tab(titles):
    """เลือกชื่อแท็บ台帳 หลักจากรายชื่อแท็บ (pure — test ได้) · คืน None ถ้าไม่พบ"""
    best = None
    for t in titles:
        k = main_tab_key(t)
        if k is not None and (best is None or k > best[0]):
            best = (k, t)
    return best[1] if best else None


def find_main_tab():
    """หาชื่อ tab 台帳 หลักแบบ dynamic: '千栄1568 <M0>月-<M3>月(<ปี>)' ตัวที่หน้าต่างใหม่สุด
    (tab เก่าเก็บไว้เป็นประวัติ) — TEST_TAICHO_TAB env = บังคับใช้ tab ที่ระบุ (ทดสอบ)
    คืน (title, gid) หรือ (None, None)"""
    tabs = list_tabs()
    test = os.environ.get("TEST_TAICHO_TAB")
    if test:
        return (test, tabs[test]) if test in tabs else (None, None)
    name = pick_main_tab(tabs.keys())
    return (name, tabs[name]) if name else (None, None)

TMP_TAB_TITLE = "千栄1568 tmp"  # ชื่อแท็บชั่วคราวของ rotate (ห้ามตั้งชื่ออื่น)


def list_tabs():
    """คืน {title: sheetId} ของทุกแท็บในไฟล์ master — ใช้หาแท็บชั่วคราวที่ค้าง"""
    tok = get_token()
    url = (f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}"
           "?fields=sheets(properties(title,sheetId))")
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}"})
    d = json.load(urllib.request.urlopen(req, timeout=30))
    return {s["properties"]["title"]: s["properties"]["sheetId"] for s in d["sheets"]}


def delete_stale_tmp_tab():
    """ลบแท็บชั่วคราว `千栄1568 tmp` ที่ค้างจาก rotate รอบที่ล้ม — คืน True ถ้าได้ลบ

    ปลอดภัยโดยออกแบบ: ลบได้เฉพาะชื่อนี้เท่านั้น (แท็บ台帳/ประวัติไม่ถูกแตะ) · จำเป็นเพราะ
    ชื่อซ้ำทำให้ `duplicateSheet` ตอบ 400 (เคสจริง 1 ต.ค. 69 ⇒ rotate พังทุก 5 นาทีทั้งวัน)"""
    sid = list_tabs().get(TMP_TAB_TITLE)
    if sid is None:
        return False
    print(f"ลบแท็บค้าง {TMP_TAB_TITLE!r} sheetId={sid} (ชื่อซ้ำทำให้ rotate duplicate ไม่ได้)")
    tok = get_token()
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}:batchUpdate"
    body = json.dumps({"requests": [{"deleteSheet": {"sheetId": sid}}]}).encode()
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Authorization": f"Bearer {tok}",
                                          "Content-Type": "application/json"})
    urllib.request.urlopen(req, timeout=30)
    return True


def sheets_get(values_range):
    tok = get_token()
    name, _ = find_main_tab()
    if not name:
        raise RuntimeError("ไม่พบ tab 台帳 หลัก (千栄1568 <M>月-<M>月)")
    rng = urllib.parse.quote(f"'{name}'!{values_range}")
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}/values/{rng}?majorDimension=ROWS"
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}"})
    return json.load(urllib.request.urlopen(req, timeout=30))


def sheets_update(values_range, values):
    tok = get_token()
    name, _ = find_main_tab()
    if not name:
        raise RuntimeError("ไม่พบ tab 台帳 หลัก (千栄1568 <M>月-<M>月)")
    rng = urllib.parse.quote(f"'{name}'!{values_range}")
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}/values/{rng}?valueInputOption=USER_ENTERED"
    body = json.dumps({"values": values}).encode()
    req = urllib.request.Request(url, data=body, method="PUT",
                                 headers={"Authorization": f"Bearer {tok}",
                                          "Content-Type": "application/json"})
    return json.load(urllib.request.urlopen(req, timeout=30))


def drive_upload(file_path):
    """อัปโหลดไฟล์ขึ้น Google Drive (multipart) — คืน file id หรือ None (29 ส.ค. 69)."""
    tok = get_token()
    name = os.path.basename(file_path)
    with open(file_path, "rb") as f:
        media = f.read()
    boundary = "----taicho" + str(int(time.time() * 1000))
    meta = json.dumps({"name": name}).encode("utf-8")
    body = (b"--" + boundary.encode() + b"\r\n"
            b"Content-Type: application/json; charset=UTF-8\r\n\r\n" + meta + b"\r\n"
            b"--" + boundary.encode() + b"\r\n"
            b"Content-Type: application/pdf\r\n\r\n" + media + b"\r\n"
            b"--" + boundary.encode() + b"--\r\n")
    url = "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart"
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Authorization": f"Bearer {tok}",
                                          "Content-Type": f"multipart/related; boundary={boundary}"})
    try:
        resp = json.load(urllib.request.urlopen(req, timeout=60))
        return resp.get("id")
    except Exception as e:
        print(f"drive_upload FAILED: {e}")
        return None


# ---------------- 台帳 layout ----------------

def month_sections(rows, base_row):
    """rows = ค่า A14 ลงมา; คืน dict {month: entry_row} (แถวจริงใน sheet)."""
    sections = {}
    for i, row in enumerate(rows):
        a = row[0] if row else None
        if a and isinstance(a, str):
            m = re.search(r"(\d+)月", a)
            if m:
                # header แถว = base_row + i; entry แถว = header + 3
                sections[int(m.group(1))] = base_row + i + 3
    return sections

MONTH_BLOCK = 16  # แถวต่อ 1 เดือนในตาราง台帳 (header 1 + ว่าง 2 + entry 1 + ว่าง 1 + sub 1 + ว่าง 1 + legend 3 + ว่าง 6)


def window_months(t):
    """เดือนของหน้าต่าง 4 เดือน เรียงตาม **ลำดับแถวในชีต** เช่น [10, 11, 12, 1]

    ห้ามใช้ `sorted(t.keys())` — 1 ต.ค. 69 (บั๊กจริง): หน้าต่าง 10月-1月 เรียงเป็น [1,10,11,12]
    ⇒ เดือนแรกกลายเป็น 1月 → ด่าน 'เดือนแรก == เดือนปัจจุบัน' ไม่จริง → rotate วนซ้ำไม่จบ
    (HTTP 400 ทุกรอบ 5 นาที + ทิ้งแท็บ `千栄1568 tmp` ค้างในไฟล์ master)"""
    return [m for m, _ in sorted(t.items(), key=lambda kv: kv[1]["row"])]


def rotate_plan(t, today):
    """pure logic ของ rotate รายเดือน (test ได้ ไม่แตะ network — mirror cloud main.py)

    t = {month: {"row": <entry row>, ...}} · today = datetime.date
    คืน None = ไม่ต้อง rotate (เดือนแรกของหน้าต่าง == เดือนปัจจุบัน)
    คืน dict = ต้อง rotate 1 รอบ (ใช้ค่าจาก plan แทนคำนวณซ้ำหน้างาน)"""
    months = window_months(t)
    if not months:
        return None
    first, last = months[0], months[-1]
    if first == today.month:
        return None
    first_header = t[first]["row"] - 3
    last_header = t[last]["row"] - 3
    new_month = (last % 12) + 1
    # ปีของ "เดือนใหม่" — ยึด **ปีจริงของเดือนสุดท้ายในชีต** (header '2026年 12月' = t[last]["year"])
    # แล้ว +1 เฉพาะตอนข้ามปี (ธ.ค. → ม.ค. เท่านั้น: new_month < last)
    # เดิมคิดจาก today → เพี้ยนเมื่อหน้าต่างตามหลัง ≥2 เดือน (1 ม.ค. 70 + หน้าต่าง [8,9,10,11]
    # เคยได้ 12月 = 2027 ที่จริง 2026) · fallback สูตรเดิมเมื่อชีตไม่มีปีให้อ่าน
    last_year = t[last].get("year")
    if last_year:
        new_year = last_year + (1 if new_month < last else 0)
    else:
        new_year = today.year if new_month >= today.month else today.year + 1
    second_header = (t[months[1]]["row"] - 3) if len(months) > 1 else first_header + MONTH_BLOCK
    prev_header = (t[months[-2]]["row"] - 3) if len(months) > 1 else last_header - MONTH_BLOCK
    m0 = (first % 12) + 1
    return {
        "months": months, "first": first, "last": last,
        "first_header": first_header, "last_header": last_header,
        "first_block": second_header - first_header,
        "last_block": last_header - prev_header,
        "new_month": new_month, "new_year": new_year,
        "title": f"千栄1568 {m0}月-{new_month}月({new_year})",
    }


def col_for_day(day):
    """คอลัมน์ Excel ของวันที่: B=1, C=2, ..., AF=31"""
    n = 1 + day  # day 1 -> col 2 (B)
    if n <= 26:
        return chr(ord("A") + n - 1)
    return "A" + chr(ord("A") + n - 27)


def read_taicho():
    # อ่านจาก A1 (ตาราง 4 เดือนเลื่อน: เดือนแรกอาจเริ่มแถว 3 หรือ 9 — ห้าม hardcode A14)
    res = sheets_get("A1:AG80")
    rows = res.get("values", [])
    sections = month_sections(rows, 1)
    taicho = {}
    for month, entry_row in sections.items():
        idx = entry_row - 1  # 1-based row -> 0-based index (base_row=1)
        entry = rows[idx] if idx < len(rows) else []
        cells = {}
        for day in range(1, 32):
            c = col_for_day(day)
            ci = ord(c[0]) - ord("A") if len(c) == 1 else (ord(c[0]) - ord("A")) * 26 + ord(c[1]) - ord("A") + 26
            v = entry[ci] if ci < len(entry) else None
            if v not in (None, ""):
                cells[day] = v
        # จำนวนวันจริง = คอลัมน์วันใน header row (เช่น ส.ค. ใน sheet มีแค่ 1-30)
        ndays = DAYS_IN_MONTH.get(month, 30)
        year = None
        hidx = idx - 3
        if hidx >= 0:
            hdr = rows[hidx] if hidx < len(rows) else []
            # ปีของเดือนนี้ (header col A = '2026年 10月') — ใช้พิมพ์หัวเดือนใน PDF/เว็บแอปให้ถูกปี
            # (เดิม PDF hardcode '2026年' ทุกเดือน ⇒ หน้าต่าง 10月-1月 พิมพ์ 1月 เป็น 2026 ผิด)
            ym = re.search(r"(\d{4})年", str(hdr[0])) if hdr else None
            if ym:
                year = int(ym.group(1))
            nums = []
            for v in hdr[1:]:
                try:
                    n = int(v)
                    if 1 <= n <= 31:
                        nums.append(n)
                except (TypeError, ValueError):
                    pass
            if nums:
                ndays = max(nums)
        taicho[month] = {"row": entry_row, "cells": cells, "ndays": ndays, "year": year}
    return taicho


# ---------------- ใบขอรถ ----------------

def serial_to_date(n):
    if isinstance(n, datetime.datetime):
        return n.date()
    if isinstance(n, (int, float)):
        return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=n)).date()
    return None


ARROW_DATE_RE = re.compile(r"(\d{1,2})\s*[月/]\s*(\d{1,2})")


def arrow_dates(n, month, year):
    """'10/25→10/26' / '10/30→10月31日' / '11月5日→11月6日' -> (วันปลายลูกศร, วันต้นลูกศร)

    พี่เจยืนยัน 19 ต.ค. 69: ลูกศรในช่อง 配車日 (col N) = **ย้ายวัน** — เที่ยวไปอยู่ที่วัน **ปลายลูกศร**
    (เหมือน `fmt_time` ที่ใช้เวลาหลังลูกศรอยู่แล้ว) · คืน (None, None) ถ้าไม่ใช่รูปแบบลูกศร/อ่านไม่ได้
    """
    if not isinstance(n, str) or "→" not in n:
        return None, None
    head, tail = n.split("→", 1)

    def to_date(part):
        m = ARROW_DATE_RE.search(part)
        if not m:
            return None
        try:
            # เดือนปลายทางเล็กกว่าเดือนของแท็บ = ข้ามปี (12/31→1/1)
            return datetime.date(year + (1 if int(m.group(1)) < month else 0),
                                 int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None

    head_d, tail_d = to_date(head), to_date(tail)
    # หัวลูกศรต้องไม่หลังท้าย: '12/31→1/1' ที่ month=1 (แท็บ ข้ามปี) จะได้หัวเป็นปีหน้า → ลดปีลง 1
    if head_d and tail_d and head_d > tail_d:
        try:
            head_d = head_d.replace(year=head_d.year - 1)
        except ValueError:
            head_d = None
    return tail_d, head_d


def mmdd_date(mmdd):
    """'1019' -> date(2026, 10, 19) — ปีตาม TAB_MONTHS (เดือน >= 8 = 2026, ที่เหลือ 2027)"""
    try:
        mm, dd = int(mmdd[:2]), int(mmdd[2:])
        return datetime.date(2026 if mm >= 8 else 2027, mm, dd)
    except (TypeError, ValueError):
        return None


def fmt_time(c):
    """คอลัมน์ C -> เวลาที่ใช้ลง台帳 (str 'HH:MM')."""
    if isinstance(c, datetime.time):
        return c.strftime("%H:%M")
    if isinstance(c, str):
        # รูปแบบ '7:45\n→08:00' -> ใช้ค่าหลังลูกศร (เวลาใหม่)
        if "→" in c:
            c = c.split("→")[-1].strip()
        c = re.sub(r"\s+", "", c)
        if re.match(r"^\d{1,2}[:：]\d{2}$", c):
            hh, mm = re.split(r"[:：]", c)
            return f"{int(hh):02d}:{mm}"
    return None


KEIYU_CANCEL_RE = re.compile(r"経由\s*(?:なし|無し)")


def hours_from(*keiyu):
    """'AEON(2H)' -> '2H' / '成田山(1H)' -> '1H' / None

    13 ต.ค. 69 (รอบ 152 · พี่เจสั่ง "แก้"): ใบขอรถเขียนยกเลิก経由地ว่า `成田山(1H)→経由なし`
    เดิมโค้ดอ่านแค่ `(1H)` ⇒ 台帳 ยังโชว์ 1H และ diff รายงาน "ไม่มีความต่าง" (คำสั่งถูกกลืนเงียบ)
    ⇒ เจอ marker 経由なし/経由無し = ถือว่ายกเลิก経由地 คืน None (ไม่เอา nH เข้า 台帳 · บรรทัดจะกลายเป็น 변경 🟡)
    """
    # 1 ธ.ค. 69 (มติพี่เจ · เคส 2月6): ใบเดียวมี 2 งานในเที่ยวเดียว — 経由地① `JAL FARM(1H)` +
    # 経由地② `AEON(3H)` · ของเดิมอ่านช่องแรกแล้วหยุด (call site `hours_from(e) or hours_from(f)`)
    # ⇒ 台帳 ได้ `1H` เดี่ยว งานที่ 2 หาย · กติกาใหม่ = อ่านทุกช่อง ต่อด้วยคอมมาแบบ **ชั่วโมงสะสม**:
    # `1H` แล้ว `1H+3H=4H` ⇒ '1H,4H' · งานเดียวผลเท่าเดิม ('2H')
    vals = []
    for k in keiyu:
        if not k:
            continue
        s = unicodedata.normalize("NFKC", str(k))  # （3H） วงเล็บเต็มความกว้าง = ต้อง NFKC ก่อน
        if KEIYU_CANCEL_RE.search(s):
            return None
        vals.extend(int(m.group(1)) for m in re.finditer(r"\((\d+)H\)", s))
    if not vals:
        return None
    acc = 0
    out = []
    for v in vals:
        acc += v
        out.append(f"{acc}H")
    return ",".join(out)


# D2 ทิศทาง (mirror cloud main.py — พี่เจอนุมัติ 5 ก.ย. 69): ซ้าย=出発 ขวา=行先, 空=ฟ้า ホ=ส้ม
ROUTE_CODE = {"HTL": "ホ", "AP1": "空", "AP2": "空"}
C_BLUE = {"red": 0.12, "green": 0.38, "blue": 0.85}
C_ORANGE = {"red": 0.87, "green": 0.42, "blue": 0.06}


def col_index(col):
    """'A'->0 ... 'Z'->25, 'AA'->26 ..."""
    if len(col) == 1:
        return ord(col[0]) - 65
    return (ord(col[0]) - 65) * 26 + (ord(col[1]) - 65) + 26


def route_code(v):
    """配車場所/行先 -> 'ホ' / '空' · None = แปลงไม่ได้

    เดิมแปลงได้แค่คำเป๊ะ HTL/AP1/AP2 ⇒ ใบ 1104/1105 เขียน行先 เป็น **ชื่อโรงแรมจริง**
    (`湯楽城HTL`) = แปลงไม่ได้ → `d2_text` ทิ้งรหัส **ทั้ง 2 ข้าง** เงียบ ๆ (ช่อง 11月14
    กลายเป็น `13:35 2H` ไม่มี 空/ホ · พี่เจจับได้ 5 พ.ย. 69)

    กติกากว้าง (มติพี่เจ 5 พ.ย. 69 · review 5 พ.ย. 69 ปิดกับดัก 2 ข้อ):
      ① คำโรงแรม (`HTL`/`HOTEL`/`ホテル`) เช็ค **ก่อน** `AP` — ไม่งั้น `APA HOTEL` = 空 (ผิด)
      ② ฝั่งสนามบินรับ `AP<n>` / `AIRPORT` / `空港` / `NRT` / `HND` — ไม่ใช่แค่ up. ที่ขึ้นต้น AP
      ③ NFKC ก่อนเทียบ — ＡＰ２ (เต็มความกว้าง) ต้องได้ 空
    ไม่เข้าทุกแบบ = None (`d2_text` เตือน ไม่เดา)"""
    v = unicodedata.normalize("NFKC", str(v or "")).strip()
    if not v:
        return None
    if v in ROUTE_CODE:
        return ROUTE_CODE[v]
    u = v.upper()
    if "HTL" in u or "HOTEL" in u or "ホテル" in v:
        return "ホ"
    if re.match(r"^AP\d*$", u) or "AIRPORT" in u or "空港" in v or "NRT" in u or "HND" in u:
        return "空"
    return None


WARNINGS = []  # ข้อความเตือนของรอบ build_plan ล่าสุด (caller เอาไปแจ้ง LINE/log)


def _warn(msg):
    if msg not in WARNINGS:
        WARNINGS.append(msg)
    print(f"  ⚠️ {msg}", flush=True)


def d2_text(entry):
    """entry {t, h?, D, G} -> 'ホ 10:00 2H 空' (ไม่มีรหัส = คงแบบเดิม '10:00 2H')

    ⚠️ แปลงทิศทางไม่ได้ = เตือน (ไม่เงียบ — ของจริงเคยหลุดเพราะบังคับว่าต้องได้ทั้งคู่ถึงจะพิมพ์
    แล้วทั้งคู่หายไปพร้อมกัน) · **ข ก่อนที่แปลงได้ = ยังพิมพ์ไว้ข้างเดียว** (review 5 พ.ย. 69:
    D=HTL, G=東京駅 เดิมทิ้ง ホ ไปด้วย)"""
    o = route_code(entry.get("D")) or ""
    g2 = route_code(entry.get("G")) or ""
    t = entry["t"]
    h = entry.get("h") or ""
    mid = f"{t}" + (f" {h}" if h else "")
    if o and g2:
        return f"{o} {mid} {g2}"
    if o or g2:
        _warn(f"แปลงทิศทางได้ข้างเดียว D={entry.get('D')!r} G={entry.get('G')!r} → {f'{o} {mid} {g2}'.strip()!r}")
        return f"{o} {mid} {g2}".strip()
    if entry.get("D") or entry.get("G"):
        _warn(f"แปลงทิศทางไม่ได้ D={entry.get('D')!r} G={entry.get('G')!r} → ลงเฉพาะเวลา {mid!r}")
    return mid


def color_runs(text):
    """runs สี ทุก 空=ฟ้า / ホ=ส้ม (textFormatRuns = startIndex + format)"""
    runs = []
    off = 0
    for ch in text:
        n = len(ch.encode("utf-16-le")) // 2
        col = C_BLUE if ch == "空" else C_ORANGE if ch == "ホ" else None
        if col:
            runs.append({"startIndex": off, "format": {"foregroundColor": col}})
        off += n
    return runs


def master_modified_epoch():
    """`modifiedTime` ของ master (Drive v3) เป็น epoch วินาที — ใช้เทียบกับ mtime ของ PDF

    ทำไม: `taicho_pdf_auto.py` เดิมเทียบ PDF กับ mtime ของ **ใบ** เท่านั้น → ถ้า cloud apply
    เกิดหลัง PDF (apply รอบสุดท้าย 19:55) PDF จะค้างเวอร์ชันเก่าทั้งคืน (แก้ 10 ก.ย. 69)"""
    tok = get_token()
    url = f"https://www.googleapis.com/drive/v3/files/{SHEET_ID}?fields=modifiedTime"
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}"})
    d = json.load(urllib.request.urlopen(req, timeout=30))
    return datetime.datetime.fromisoformat(d["modifiedTime"].replace("Z", "+00:00")).timestamp()


def write_cell_rich(entry_row, day, text, runs):
    """เขียนเซลล์วันพร้อม rich runs (สี D2) — ใช้ batchUpdate (runs ใส่กับ values PUT ไม่ได้)"""
    tok = get_token()
    name, gid = find_main_tab()
    col = col_for_day(day)
    ci = col_index(col)
    body = json.dumps({"requests": [{
        "updateCells": {
            "range": {"sheetId": gid, "startRowIndex": entry_row - 1, "startColumnIndex": ci,
                      "endRowIndex": entry_row, "endColumnIndex": ci + 1},
            "rows": [{"values": [{"userEnteredValue": {"stringValue": text},
                                  "textFormatRuns": runs}]}],
            "fields": "userEnteredValue,textFormatRuns",
        }}]}).encode()
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}:batchUpdate"
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Authorization": f"Bearer {tok}",
                                          "Content-Type": "application/json"})
    urllib.request.urlopen(req, timeout=30).read()


def read_request_form(path):
    """อ่านใบขอรถ: คืน dict {date: [entry]} entry = {t, h, D, G} (D=配車場所 col D, G=行先 col G)
    วันที่ใบระบุ キャンセル (col J) ทั้งหมด = ยกเลิก -> ฝาก {date: []} ให้ build_plan ลบจาก master
    (ตรงกับ cloud parse_form_bytes — แก้ 9 ก.ย. 69: cancel-only day ไม่เคยลบ)

    19 ต.ค. 69 (พี่เจยืนยันความหมาย): ช่อง 配車日 เขียน "10/25→10/26" = **ย้ายวัน** → เที่ยวไปอยู่วันปลายลูกศร
    เดิม `serial_to_date('10/25→10/26')` = None ⇒ แถวถูกข้ามเงียบ (ใบ 1019: 10/25→10/26, 10/30→10/31,
    11/5→11/6, 1/2→1/3 หลุด 台帳 4 บรรทัด) · วันต้นลูกศรฝาก {date: []} ถ้าไม่มีแถวอื่นเหลือ (ฟอร์ม = ความจริงเต็มของวัน)"""
    wb = openpyxl.load_workbook(path, data_only=True)
    form_date = mmdd_date(os.path.basename(path)[:4])  # '1019' -> 2026-10-19 (กันล้างวันย้อนหลัง)
    out = {}
    cancelled_only = set()
    moved_srcs = set()
    for tab, month in TAB_MONTHS.items():
        if tab not in wb.sheetnames:
            continue
        year = 2000 + int(tab.split(".")[0])  # '26.10' -> 2026 · '27.01' -> 2027
        ws = wb[tab]
        for r in range(10, ws.max_row + 1):
            n = ws.cell(row=r, column=14).value  # N = 配車日
            d = serial_to_date(n)
            src = None
            if d is None:
                d, src = arrow_dates(n, month, year)  # "10/25→10/26" = ย้ายไป 10/26
                if d is None or d.year not in (2026, 2027):
                    continue  # แถว "ย้ายวัน": วันปลายทางอยู่คนละเดือนกับแท็บได้ (10/31→11/1)
            elif d.month != month or d.year not in (2026, 2027):
                continue
            if src is not None:
                if src.year in (2026, 2027) and (form_date is None or src >= form_date):
                    moved_srcs.add(src)
                else:
                    print(f"  ⚠️ ไม่ล้างวันต้นทาง {src} (แถว {r}) — ย้อนหลังกว่าใบ ({form_date}): ให้คนตรวจ")
            j = ws.cell(row=r, column=10).value  # J = 連絡先/สถานะ
            if j and "キャンセル" in str(j):
                cancelled_only.add(d)  # จดไว้ — หลัง loop ฝากวันว่างให้ build_plan ลบ
                continue  # งานยกเลิก ไม่ลง台帳
            c = fmt_time(ws.cell(row=r, column=3).value)
            if c is None:
                continue
            e = ws.cell(row=r, column=5).value  # 経由地①
            f = ws.cell(row=r, column=6).value  # 経由地②
            h = hours_from(e, f)
            D = str(ws.cell(row=r, column=4).value or "").strip()  # 配車場所
            G = str(ws.cell(row=r, column=7).value or "").strip()  # 行先
            out.setdefault(d, []).append({"t": c, "h": h, "D": D, "G": G})
    for d in cancelled_only:
        out.setdefault(d, [])  # วันที่มีแต่ cancel -> ว่าง (plan: ลบ)
    for d in moved_srcs:
        out.setdefault(d, [])  # วันต้นทางของแถว "ย้ายวัน" — ไม่มีแถวเหลือ = ล้างช่อง (plan: ลบ)
    for d in out:
        # เก็บเวลาซ้ำ (รถ 2 คันเวลาเดียวกัน) — set() ตัดซ้ำ ผิด (29 ส.ค. 69)
        out[d] = sorted(out[d], key=lambda e: (e["t"][:2], e["t"][3:]))
    return out


# ---------------- diff / apply ----------------

def strip_flags(s):
    """ตัดเครื่องหมายติดตาม 🟡/🟢 (+ ช่องว่างหน้า flag) และช่องว่างท้ายบรรทัดออก — ไม่นับเป็นค่าจริง
    (แก้ 10 ก.ย. 69: เดิมเหลือช่องว่างท้ายบรรทัด → เซลล์มี 'ホ 06:00 空 ' ค้าง)."""
    lines = [re.sub(r"\s*[🟡🟢]", "", ln).rstrip() for ln in (s or "").split("\n")]
    return "\n".join(lines).rstrip("\n")


def line_time(line):
    """เวลาออกตัวของบรรทัด (HH:MM) — ใช้จับคู่ว่าเป็นช่องเวลาเดิมหรือช่องใหม่
    รับ 全角コロン '：' ด้วย (เซลล์พิมพ์มือ/ของเก่า) แล้วคืนรูป 半角 เสมอ"""
    m = re.search(r"(\d{2})[:：](\d{2})", line or "")
    return f"{m.group(1)}:{m.group(2)}" if m else None


def _line_plain(line):
    """เนื้อบรรทัดสำหรับเทียบ (ตัด flag 🟡🟢 + 🔷 + ช่องว่างซ้ำ)"""
    s = re.sub(r"[🟡🟢🔷]", "", line or "")
    return re.sub(r"\s+", " ", s).strip()


def _flag_of(line):
    """flag ที่บรรทัดนี้ติดอยู่ ('' = ไม่ติด)"""
    for f in ("🟢", "🟡"):
        if f in (line or ""):
            return f
    return ""


D2_RE = re.compile(r"^(?:[ホ空]\s*)?\d{1,2}[:：]\d{2}(?:\s+\d+H(?:,\d+H)*)?(?:\s+[ホ空])?$")


def _foreign_lines(text):
    """บรรทัดที่ระบบสร้างไม่ได้เอง — 🔷 หรือไม่ตรงรูปแบบ D2 **ทั้งบรรทัด** (เช่น 'ホ 06:00 空 迎車',
    '運転手: 佐藤', 'ホテル 06:00 空') — ห้ามเขียนทับเงียบ ๆ
    (gate เทียบข้อความเต็ม: ถ้าไม่กันไว้ = เขียนทับแล้วบรรทัดนั้นหาย; ตรวจทั้งบรรทัดเพื่อไม่ให้ข้อความ
    ต่อท้ายบรรทัดที่ถูกต้องหลุด — review 10 ก.ย. 69)"""
    out = []
    for ln in (text or "").split("\n"):
        raw = ln.strip()
        s = strip_flags(ln).strip()
        if s and ("🔷" in s or not D2_RE.match(s)):
            out.append(raw)
    return out


def norm_cell(text):
    """ข้อความเซลล์แบบเทียบ: ตัดช่องว่างท้ายบรรทัด + บรรทัดว่าง (แต่ **ไม่ตัด flag**)
    — ใช้เป็น condition เขียนจริง: จับ flag ที่ผิด/ทิศทาง 空↔ホ เปลี่ยน แต่ไม่เขียนทิ้งเพราะช่องว่างล้วน"""
    return "\n".join(ln.rstrip() for ln in (text or "").split("\n") if ln.strip())


def plan_cell_text(cur_str, entries):
    """ข้อความเซลล์ + flag **ต่อบรรทัด**: 🟢 = เที่ยวใหม่ (ไม่มีในเซลล์เดิม) ·
    🟡 = เที่ยวเดิม (เวลา+ชั่วโมงตรง) แต่เนื้อเปลี่ยน · ไม่ติด = เท่าเดิม

    แก้ 10 ก.ย. 69 (พี่เจแจ้ง): เดิมต่อ " 🟢" ท้ายเซลล์เสมอ → ไปติดบรรทัดสุดท้ายที่ไม่ได้เปลี่ยน
    (เคสจริง 10月26: ลบ 18:30 ออก แต่ 🟢 ไปติด 06:00 = ผิด). ลบเที่ยว = ไม่มี flag (削除 แจ้งทาง LINE)
    """
    bucket = {}  # เวลา -> [บรรทัดเดิมที่ยังไม่ถูกจับคู่] (คงลำดับในเซลล์)
    for old in (cur_str or "").split("\n"):
        if old.strip():
            bucket.setdefault(line_time(old), []).append(old.strip())
    out = []
    for e in entries:
        ln = d2_text(e)
        key = line_time(ln)
        cand = bucket.get(key) or []
        flag = ""
        if cand:
            # 1) เที่ยวเดิมไม่เปลี่ยน (เนื้อเท่ากัน — ต่างแค่ flag) → คง flag เดิมของบรรทัดนั้น
            #    จับคู่ "ตรงบรรทัด" ไม่ใช่ตามเวลาเฉยๆ (กัน 🟢 ของรถอีกคันเวลาเดียวกันลามมาที่บรรทัดนี้)
            hit = next((o for o in cand if _line_plain(o) == _line_plain(ln)), None)
            if hit is not None:
                cand.remove(hit)
                flag = _flag_of(hit)
            else:
                # 2) ช่องเวลาเดิมแต่เนื้อเปลี่ยน → คง flag เดิมถ้ามี ไม่งั้น 🟡 (変更)
                flag = _flag_of(cand.pop(0)) or "🟡"
        else:
            flag = "🟢"  # ช่องเวลาใหม่ = 新規
        out.append(f"{ln} {flag}" if flag else ln)
    return "\n".join(out)


def build_plan(form_rows, skipped=None):
    """คืน dict {month: {day: (target_text, reason, cur)}} — diff แบบ D2-aware (เวลา+ชั่วโมง)

    `skipped` = list ที่จะถูกเติม (month, day, foreign_lines) ของวันที่ถูกข้าม เพราะเซลล์มีบรรทัด
    ที่ระบบสร้างไม่ได้ — caller ต้องรายงานให้พี่เจเห็น (ห้ามเงียบ: วันนั้นจะค้างไม่ถูกอัปเดต)

    `WARNINGS` (module-level) = เตือนรหัสทิศทางแปลงไม่ได้/ได้ข้างเดียว ของรอบนี้ — caller ต้องอ่าน
    ไปแจ้ง LINE/log (print อย่างเดียวไม่พอ: local รันด้วย pythonw = ไม่มีใครเห็น)
    """
    WARNINGS.clear()
    taicho = read_taicho()
    plan = {}
    for d, entries in sorted(form_rows.items()):
        month = d.month
        if month not in taicho:
            continue  # เดือนนี้ยังไม่มี section ใน sheet — ข้าม
        current = taicho.get(month, {}).get("cells", {}).get(d.day)
        cur_str = str(current) if current is not None else None
        foreign = _foreign_lines(cur_str)
        if foreign:
            print(f"  ⚠️ ข้าม {month}月{d.day:02d}: เซลล์มีบรรทัดที่ระบบสร้างไม่ได้ {foreign!r} "
                  f"— ให้คนตรวจก่อน (ห้ามเขียนทับให้ข้อมูลหาย)")
            if skipped is not None:
                skipped.append((month, d.day, foreign))
            continue
        target_text = plan_cell_text(cur_str, entries)  # flag 🟢/🟡 ต่อบรรทัด (แก้ 10 ก.ย. 69)
        # gate เทียบข้อความ (เดิมเทียบแค่ เวลา+ชั่วโมง → ทิศทาง 空↔ホ เปลี่ยนแล้วไม่ถูกเขียน)
        # norm_cell = ไม่นับช่องว่างท้ายบรรทัด (กันเขียน/LINE ปลอมเพราะช่องว่างล้วน) แต่ยังนับ flag
        if norm_cell(cur_str) != norm_cell(target_text):
            cur_t = Counter(k for k in (line_time(ln) for ln in (cur_str or "").split("\n")) if k)
            new_t = Counter(k for k in (line_time(ln) for ln in target_text.split("\n")) if k)
            dropped = sum((cur_t - new_t).values())
            if not entries:
                reason = "ลบ (งานยกเลิก/ไม่มีแล้ว)"
            elif cur_str is None:
                reason = "ลงใหม่"
            elif dropped:
                reason = "แก้ไข+ลบ"  # ลบบางเที่ยว + ยังมีเที่ยวอื่นในวันเดียวกัน
            else:
                reason = "แก้ไข"
            plan.setdefault(month, {})[d.day] = (target_text, reason, cur_str)
    return plan


def apply_plan(plan, dry_run=True):
    for month, days in sorted(plan.items()):
        entry_row = read_taicho()[month]["row"]
        for day in sorted(days):
            target_text, reason, cur = days[day]
            col = col_for_day(day)
            # flag 🟢/🟡 ต่อบรรทัดถูกใส่ใน plan_cell_text แล้ว — ห้ามต่อท้ายเซลล์ (10 ก.ย. 69)
            text = target_text
            if dry_run:
                print(f"  [{reason}] {month}月{day:02d} {col}{entry_row}: "
                      f"{cur!r} -> {text!r}")
            else:
                write_cell_rich(entry_row, day, text, color_runs(text))
                print(f"  [เขียน D2] {month}月{day:02d} {col}{entry_row}: {cur!r} -> {text!r}")
                time.sleep(0.4)


# ---------------- PDF (Google Sheets export — แทน HTML+Edge 1 ก.ย. 69) ----------------

EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"  # ไม่ใช้แล้ว เก็บไว้เผื่อ
DAYS_IN_MONTH = {8: 30, 9: 30, 10: 31}  # ส.ค. ใน sheet มี 30 คอลัมน์ (1-30)


def pdf_filename(mm, mmdd, today=None):
    """ชื่อไฟล์ PDF ตามเดือนไส้ใน (tab 4 เดือนเลื่อน) ไม่ใช่เดือนสร้าง:
    mm=9 → '9月-12月(0901)', mm=10 → '10月-01月(1001)', mm=1 → '1月-04月(0101)'.
    ปี = ปีของเดือนแรก — **คิดจากวันที่จริง** (ครั้งล่าสุดที่ถึงเดือนนั้น) ไม่ hardcode
    (เดิม `2026 if mm >= 8 else 2027` → ผิดตั้งแต่ ส.ค. 70 เป็นต้นไป)"""
    today = today or datetime.date.today()
    m3 = mm + 3
    if m3 > 12:
        m3 -= 12
    year = today.year if mm <= today.month else today.year - 1
    return f"{year}台帳 - 千栄1568 - {mm}月-{m3:02d}月({mmdd}).pdf"


def export_pdf_sheets(out_path, month_dir):
    """Export PDF จาก Google Sheets โดยตรง — ใช้ print layout ของ tab จริง
    (A4 landscape + หัวเดือนสี 30/31 วัน + เส้น/เนื้อหาครบ — เหมือนที่พี่เจปริ้น -Jay).

    เดิม: HTML+Edge headless ได้ PDF แนวตั้ง (612x792) + เนื้อหาหาย เปิดไม่ได้ (1 ก.ย. 69).
    ใช้เป็น fallback เมื่อ Excel COM path ล้ม (lesson #55)."""
    os.makedirs(month_dir, exist_ok=True)
    tok = get_token()
    _, gid = find_main_tab()
    params = urllib.parse.urlencode({
        "format": "pdf", "gid": gid, "size": "A4", "portrait": "false",
        "fitw": "true", "gridlines": "false", "printtitle": "false",
        "top_margin": "0.25", "bottom_margin": "0.25",
        "left_margin": "0.25", "right_margin": "0.25",
    })
    url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?{params}"
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}"})
    data = urllib.request.urlopen(req, timeout=60).read()
    full = os.path.join(month_dir, out_path)
    with open(full, "wb") as f:
        f.write(data)
    print(f"PDF saved (sheets fallback): {full} ({len(data)} bytes)")
    return full


# emoji -> font ที่ Sheets export ใช้ embed emoji glyph (lesson #58: ไม่ต้องแทนด้วย ●◆
# — ตั้ง fontFamily "Segoe UI Emoji" ใน run → PDF ได้ emoji สีจริง 842x595 เหมือน -Jay)
EMOJI_FONT = "Segoe UI Emoji"
EMOJI_SYMBOL = ("🟡", "🟢", "🔷")


def _read_emoji_cells():
    """อ่านค่าทั้ง tab หลัก (spreadsheets.get — เฉพาะ userEnteredValue ไม่แพง)
    คืน dict {(row, col): ค่าเดิม} เฉพาะเซลล์ที่มี emoji. (lesson #55: batchGet HTML 400
    → ใช้ get+fields แทน)"""
    tok = get_token()
    name, gid = find_main_tab()
    rng = urllib.parse.quote(f"'{name}'!A1:AG929")
    url = (f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}"
           f"?ranges={rng}&fields=sheets(data(rowData(values(userEnteredValue))))")
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {tok}"})
    d = json.load(urllib.request.urlopen(req, timeout=30))
    found = {}
    rows = d["sheets"][0].get("data", [{}])[0].get("rowData", [])
    for i, rd in enumerate(rows, start=1):
        for j, v in enumerate(rd.get("values", []), start=1):
            sv = v.get("userEnteredValue", {}).get("stringValue")
            if sv and any(e in sv for e in EMOJI_SYMBOL):
                found[(i, j)] = sv
    return found


def _batch_update(requests):
    tok = get_token()
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{SHEET_ID}:batchUpdate"
    body = json.dumps({"requests": requests}).encode()
    req = urllib.request.Request(url, data=body, method="POST",
                                 headers={"Authorization": f"Bearer {tok}",
                                          "Content-Type": "application/json"})
    return json.load(urllib.request.urlopen(req, timeout=60))


def _utf16_offsets(s):
    """คืน list ตำแหน่ง UTF-16 start index ของแต่ละตัวอักษร (emoji = surrogate pair = 2 units;
    textFormatRuns startIndex นับแบบ UTF-16 ไม่ใช่ Python len)."""
    offsets, i = [], 0
    for ch in s:
        offsets.append((i, ch))
        i += 2 if ord(ch) > 0xFFFF else 1
    return offsets


def export_pdf_rich(out_path, month_dir):
    """PDF ผ่าน Sheets API rich text runs (เส้นทางหลัก 1 ก.ย. 69 — lesson #58 ทางที่ดีที่สุด):
    1. หาเซลล์ emoji (🟡🟢🔷) ทั่ว tab
    2. batchUpdate textFormatRuns: run ของ emoji ใช้ fontFamily "Segoe UI Emoji" (ฟอนต์ระบบ
       มี glyph emoji) → Sheets export ฝัง emoji glyph ลง PDF — ได้ emoji สีจริง 842x595
       เหมือน -Jay (ไม่ต้องแทนด้วย ●◆; lesson #55/#57 ทางนั้น = สีท่วม/ไม่ใช่ emoji จริง)
    3. export PDF จาก Sheets
    4. revert กลับค่าเดิม (finally) — sheet ไม่เปลี่ยนถาวร

    คืน path PDF เต็ม หรือ raise (caller fallback)."""
    os.makedirs(month_dir, exist_ok=True)
    _, gid = find_main_tab()
    cells = _read_emoji_cells()
    if not cells:
        print("ไม่มีเซลล์ emoji — export ตรง")
        return export_pdf_sheets(out_path, month_dir)
    requests = []
    for (r, c), v in cells.items():
        # runs: เริ่ม default ที่ 0 → emoji run (font emoji) ที่ตำแหน่ง → default ต่อ
        runs = []
        prev_end = 0
        for pos, ch in _utf16_offsets(v):
            if ch in EMOJI_SYMBOL:
                if pos > prev_end:
                    runs.append({"startIndex": prev_end, "format": {}})
                runs.append({"startIndex": pos, "format": {"fontFamily": EMOJI_FONT}})
                prev_end = pos + (2 if ord(ch) > 0xFFFF else 1)
        if prev_end < len(v.encode("utf-16-le")) // 2:
            runs.append({"startIndex": prev_end, "format": {}})
        requests.append({
            "updateCells": {
                "range": {"sheetId": gid, "startRowIndex": r - 1, "startColumnIndex": c - 1,
                          "endRowIndex": r, "endColumnIndex": c},
                "rows": [{"values": [{
                    "userEnteredValue": {"stringValue": v},
                    "textFormatRuns": runs,
                }]}],
                "fields": "userEnteredValue,textFormatRuns",
            }
        })
    try:
        _batch_update(requests)
        print(f"emoji font runs เขียน {len(cells)} เซลล์ แล้ว export...")
        pdf = export_pdf_sheets(out_path, month_dir)
        return _embed_emoji_images(pdf)
    finally:
        rev = [{
            "updateCells": {
                "range": {"sheetId": gid, "startRowIndex": r - 1, "startColumnIndex": c - 1,
                          "endRowIndex": r, "endColumnIndex": c},
                "rows": [{"values": [{"userEnteredValue": {"stringValue": v}}]}],
                "fields": "userEnteredValue",
            }
        } for (r, c), v in cells.items()]
        try:
            _batch_update(rev)
            print(f"revert กลับ {len(cells)} เซลล์ เรียบร้อย")
        except Exception as e:
            print(f"REVERT FAILED: {e} — sheet ยังมี font run emoji อยู่!")


def _embed_emoji_images(pdf_path):
    """แทนที่ text emoji (🟡🟢🔷) ใน PDF ด้วยภาพ PNG ที่ render จาก Segoe UI Emoji (Windows)
    แล้วฝังลง PDF — viewer ทุกตัวเห็น emoji สี (Glyph ของ NotoColorEmoji ที่ Sheets ฝังชื่อไว้
    ไม่มีใน Edge/Adobe → □; ภาพ = ชัวร์ทุกที่, lesson #59)."""
    try:
        import fitz
        from PIL import Image, ImageDraw, ImageFont
    except ImportError:
        return pdf_path
    doc = fitz.open(pdf_path)
    page = doc[0]
    font = ImageFont.truetype(r"C:\Windows\Fonts\seguiemj.ttf", 128)
    targets = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            for s in l["spans"]:
                if any(ch in s["text"] for ch in EMOJI_SYMBOL):
                    targets.append((fitz.Rect(s["bbox"]), s["text"]))
    if not targets:
        doc.close()
        return pdf_path
    import io
    for rect, text in targets:
        page.add_redact_annot(rect + (-0.3, -0.3, 0.3, 0.3), fill=(1, 1, 1))
        img = Image.new("RGBA", (160, 160), (0, 0, 0, 0))
        d = ImageDraw.Draw(img)
        d.text((16, 8), text, font=font, embedded_color=True)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        page.insert_image(rect, stream=buf.getvalue())
    page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
    doc.save(pdf_path, incremental=True, encryption=fitz.PDF_ENCRYPT_KEEP)
    doc.close()
    print(f"embed emoji images {len(targets)} จุด ลง PDF")
    return pdf_path


def export_pdf(out_path, month_dir):
    """เส้นทางหลัก = HTML + Edge headless print (lessons #60 — emoji 🟡🟢🔷 ฝัง Type3
    เหมือน -Jay, ช่องกว้างตามเนื้อหา); ล้ม → Sheets API rich text runs → Sheets export ตรง."""
    try:
        import taicho_pdf  # lazy: taicho_pdf import taicho_gsheets (กัน circular)
        return taicho_pdf.build_pdf(out_path, month_dir)
    except Exception as e:
        print(f"html+edge path FAILED: {e} — fallback Sheets API rich text")
        try:
            return export_pdf_rich(out_path, month_dir)
        except Exception as e2:
            print(f"rich text path FAILED: {e2} — fallback plain Sheets export")
            return export_pdf_sheets(out_path, month_dir)


# ---------------- CLI ----------------

def main():
    ap = argparse.ArgumentParser(description="king-bus-taicho Google Sheets workflow")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("status")
    p.set_defaults(fn=cmd_status)

    p = sub.add_parser("diff")
    p.add_argument("--form", required=True, help="path ถึงใบขอรถ xlsx")
    p.set_defaults(fn=cmd_diff)

    p = sub.add_parser("apply")
    p.add_argument("--form", required=True)
    p.add_argument("--yes", action="store_true", help="ยืนยันเขียนจริง (ไม่ถาม)")
    p.set_defaults(fn=cmd_apply)

    p = sub.add_parser("pdf")
    p.add_argument("--date", required=True, help="MMDD เช่น 0817")
    p.add_argument("--month", help="MM (default: เดือนของ MMDD)")
    p.set_defaults(fn=cmd_pdf)

    args = ap.parse_args()
    args.fn(args)


def cmd_status(args):
    taicho = read_taicho()
    for month in sorted(taicho):
        info = taicho[month]
        print(f"=== {month}月 (row {info['row']}) ===")
        for day in sorted(info["cells"]):
            print(f"  {month}月{day:02d}: {info['cells'][day]!r}")


def _report_skipped(skipped):
    """เตือนวันที่ถูกข้าม (เซลล์มีบรรทัดที่ระบบสร้างไม่ได้) — ห้ามเงียบ วันนั้นจะค้างไม่ถูกอัปเดต"""
    if not skipped:
        return
    print(f"⚠️ ข้าม {len(skipped)} วัน (ต้องตรวจมือ — ระบบไม่เขียนทับ):")
    for month, day, foreign in skipped:
        print(f"    {month}月{day:02d}: {foreign!r}")


def cmd_diff(args):
    form = read_request_form(args.form)
    skipped = []
    plan = build_plan(form, skipped=skipped)
    _report_skipped(skipped)
    if not plan:
        print("ไม่มีความต่าง — 台帳ตรงกับใบขอรถแล้ว" + (" (แต่มีวันที่ถูกข้าม — ดูข้างบน)" if skipped else ""))
        return
    for month, days in sorted(plan.items()):
        print(f"--- {month}月 ---")
        for day in sorted(days):
            target, reason, cur = days[day]
            print(f"  [{reason}] {month}月{day:02d}: {cur!r} -> {target!r}")
    print()
    print(f"ทั้งหมด {sum(len(d) for d in plan.values())} จุด")


def cmd_apply(args):
    form = read_request_form(args.form)
    skipped = []
    plan = build_plan(form, skipped=skipped)
    _report_skipped(skipped)
    if not plan:
        print("ไม่มีความต่าง — ไม่ต้องเขียน")
        return
    print("แผนที่จะเขียน:")
    apply_plan(plan, dry_run=True)
    if not args.yes:
        ans = input("เขียนลง Google Sheets จริงหรือไม่? [y/N] ").strip().lower()
        if ans not in ("y", "yes"):
            print("ยกเลิก")
            return
    apply_plan(plan, dry_run=False)


def cmd_pdf(args):
    d = args.date
    mm = int(args.month or d[0:2])  # 2 ตัวแรก = เดือน (MMDD); เดิม d[2:4] = วัน ผิด (31月)
    name = pdf_filename(mm, d)
    month_dir = os.path.join(FORM_BASE, f"{mm}月")
    os.makedirs(month_dir, exist_ok=True)
    export_pdf(name, month_dir)


if __name__ == "__main__":
    main()
