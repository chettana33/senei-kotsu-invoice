<#
invoice_edenstar_scheduled.ps1 — wrapper สำหรับ scheduled task งาน 請求書 ザ エディスターホテル成田

รอบงาน (ตาม king-bus-taicho-sop.md):
  - วันที่ 16 ของเดือน -> 前半 (1-15)  => --half front, --month = เดือนปัจจุบัน
  - วันที่ 1 ของเดือน  -> 後半 (16-สิ้นเดือน) => --half back, --month = เดือนที่แล้ว

⏰ ตารางยิง (แก้ 1 ม.ค. 2027): task ยิง **วันที่ 1-5** (back) / **วันที่ 16-20** (front)
   ซ้ำทุก 1 ชม. 08:00-23:00 — เพราะเดิมยิงครั้งเดียว 08:00 แล้วพลาดทั้งรอบเมื่อเครื่องไม่เปิด
   (เคสจริง 1 ม.ค. 2027: task ไม่รัน 08:00 · รันล่าสุด 1 ธ.ค. · ไม่มี log วันนั้น)
   กันซ้ำด้วยด่าน Test-Path ด้านล่าง (ไม่เรียก python ถ้าไฟล์มีแล้ว) + ด่านหน้าต่างวัน (1-5 / 16-20)

ส่ง --skip-if-exists เสมอ: ถ้าไฟล์ output มีอยู่แล้ว script จะข้าม (ไม่ทับไฟล์ที่สร้าง/แก้มือ)
+ แจ้ง Discord #ai-activity-log (ผ่าน script เอง)
log ไป %USERPROFILE%\.config\opencode\logs\invoice_edenstar_<half>_<timestamp>.log

ตัวอย่าง:
  powershell -ExecutionPolicy Bypass -File <path>\invoice_edenstar_scheduled.ps1 -Half back
  powershell -ExecutionPolicy Bypass -File <path>\invoice_edenstar_scheduled.ps1 -Half front -DryRun
#>
param(
    [Parameter(Mandatory = $true)][ValidateSet("front", "back")] [string] $Half,
    [switch] $DryRun,
    [int] $Month = 0
)
$ErrorActionPreference = "Stop"

$today = Get-Date
if ($Month -gt 0) { $month = $Month } elseif ($Half -eq "front") { $month = $today.Month } else { $month = $today.AddMonths(-1).Month }
# ปีของรอบงาน: back ที่ month มากกว่าเดือนปัจจุบัน = ของปีก่อน (เช่น 1 ม.ค. 2027 -> 12月 2026)
# (เพิ่ม 1 ม.ค. 2027 — เดิมไม่ส่ง --year เลย ติด DEFAULT_YEAR=2026 ในสคริปต์ ⇒ รอบ 1月 2027 จะไปหาปี 2026)
$year = if ($Half -eq "back" -and $month -gt $today.Month) { $today.Year - 1 } else { $today.Year }

$base = "H:\My Drive\チェー（個人）\King BUS\台帳入力（配車時間入力）"
$jp = if ($Half -eq "front") { "前半" } else { "後半" }
$outDir = Join-Path $base ("{0}\{1}月" -f $year, $month)
$outPath = Join-Path $outDir ("ザ エディスターホテル成田 - 請求書 - {0}月{1}.xlsx" -f $month, $jp)

$scriptPath = "D:\GitHub\senei-kotsu-invoice\tools\invoice_edenstar.py"
$logDir = Join-Path $env:USERPROFILE ".config\opencode\logs"
New-Item -ItemType Directory -Force -Path $logDir | Out-Null
$logFile = Join-Path $logDir ("invoice_edenstar_{0}_{1}.log" -f $Half, (Get-Date -Format "yyyyMMdd_HHmmss"))

# ── ด่านหน้าต่างวัน (กัน missed-trigger ข้ามเดือน — เพิ่ม 1 ม.ค. 2027) ──
# back ยิงได้เฉพาะวันที่ 1-5 ของเดือน · front เฉพาะ 16-20
# ถ้าเครื่องปิดจน task ถูกสั่งย้อนหลังไปเดือนถัดไป จะไม่สร้างใบผิดงวด
$dayWin = if ($Half -eq "back") { 1..5 } else { 16..20 }
if ($dayWin -notcontains $today.Day) {
    $skipLogDay = Join-Path $logDir ("invoice_edenstar_{0}_skip.log" -f $Half)
    $lineDay = "{0} skip-day — วันนี้วันที่ {1} ไม่อยู่ในหน้าต่าง {2}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $today.Day, (($dayWin) -join ",")
    Add-Content -Path $skipLogDay -Value $lineDay -Encoding UTF8
    Write-Host $lineDay
    exit 0
}

# ── ด่านกันรันซ้ำ (root fix 1 ม.ค. 2027) ────────────────────────────────
# task ถูกเปลี่ยนให้ยิงซ้ำหลายรอบ/หลายวัน (กันพลาดตอนเครื่องไม่เปิดตอน 08:00)
# ⇒ ถ้าไฟล์มีอยู่แล้ว (และไม่ใช่ไฟล์ศูนย์ไบต์) ให้จบตรงนี้เลย ไม่เรียก python (กัน Discord ซ้ำ)
if ((Test-Path $outPath) -and ((Get-Item $outPath).Length -gt 0) -and -not $DryRun) {
    $skipLog = Join-Path $logDir ("invoice_edenstar_{0}_skip.log" -f $Half)
    $line = "{0} skip — ไฟล์มีอยู่แล้ว: {1}" -f (Get-Date -Format "yyyy-MM-dd HH:mm:ss"), $outPath
    Add-Content -Path $skipLog -Value $line -Encoding UTF8
    Write-Host $line
    exit 0
}

$pyArgs = @($scriptPath, "--month", "$month", "--year", "$year", "--half", $Half, "--skip-if-exists")
if ($DryRun) { $pyArgs += "--dry-run" }

Write-Host "== invoice_edenstar_scheduled: half=$Half month=$month dryrun=$DryRun =="
& python @pyArgs 2>&1 | Tee-Object -FilePath $logFile
$code = $LASTEXITCODE
Write-Host "exit=$code log=$logFile"
exit $code
