# ทดสอบ token ที่วางไว้ใน PublishShipSchedule.local.bas
# อ่าน token จากไฟล์เอง ไม่ต้องก๊อปวางให้ชนกันใน clipboard
# ส่งค่าจริงที่อยู่บนเว็บแล้ว ระบบจะเจอว่าไม่มีอะไรเปลี่ยน จึงไม่แตะเว็บ

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$bas = Join-Path $PSScriptRoot "PublishShipSchedule.local.bas"

Write-Host ""
Write-Host "=== ทดสอบ token ของเว็บตารางเรือ ===" -ForegroundColor Cyan

if (-not (Test-Path $bas)) {
    Write-Host "  ไม่พบไฟล์ PublishShipSchedule.local.bas" -ForegroundColor Red
    Read-Host "กด Enter เพื่อปิด"; exit
}

$m = [regex]::Match((Get-Content -Raw $bas), 'GH_TOKEN\s+As String\s*=\s*"([^"]*)"')
if (-not $m.Success) {
    Write-Host "  หาบรรทัด GH_TOKEN ในไฟล์ไม่เจอ" -ForegroundColor Red
    Read-Host "กด Enter เพื่อปิด"; exit
}
$t = $m.Groups[1].Value.Trim()

if ($t -eq "") {
    Write-Host "  ยังไม่ได้วาง token ในไฟล์" -ForegroundColor Red
    Write-Host "  เปิด $bas" -ForegroundColor Gray
    Write-Host '  แล้วแก้บรรทัด  Private Const GH_TOKEN   As String = ""' -ForegroundColor Gray
    Read-Host "กด Enter เพื่อปิด"; exit
}

Write-Host ("  อ่าน token จากไฟล์ได้แล้ว (ยาว {0} ตัวอักษร)" -f $t.Length) -ForegroundColor Gray
if (-not $t.StartsWith("github_pat_")) {
    Write-Host "  เตือน: token ปกติขึ้นต้นด้วย github_pat_ - ที่วางมาไม่ได้ขึ้นต้นแบบนั้น" -ForegroundColor Yellow
}

$h = @{
    Authorization          = "Bearer $t"
    Accept                 = "application/vnd.github+json"
    "X-GitHub-Api-Version" = "2022-11-28"
    "User-Agent"           = "LMPT1-ShipSchedule"
}
$uri  = "https://api.github.com/repos/chytq/lmpt1-ship-schedule/actions/workflows/update-site.yml/dispatches"
$body = '{"ref":"main","inputs":{"cocard":"[{\"no\":995,\"act\":211268.418}]"}}'

Write-Host "  กำลังส่ง..." -ForegroundColor Gray
try {
    Invoke-RestMethod -Method Post -Uri $uri -Headers $h -ContentType "application/json" -Body $body -ErrorAction Stop | Out-Null
    Write-Host ""
    Write-Host "  ผ่าน - token ใช้งานได้ เอาไฟล์นี้เข้า Excel ได้เลย" -ForegroundColor Green
    Write-Host "  ดูผลที่ https://github.com/chytq/lmpt1-ship-schedule/actions" -ForegroundColor Gray
}
catch {
    $code = ""
    if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
    Write-Host ""
    Write-Host "  ไม่ผ่าน - HTTP $code" -ForegroundColor Red
    switch ($code) {
        401 { Write-Host "  = token ผิด หรือก๊อปมาไม่ครบ" -ForegroundColor Yellow }
        403 { Write-Host "  = สิทธิ์ไม่พอ ต้องเป็น Actions: Read and write" -ForegroundColor Yellow }
        404 { Write-Host "  = หา repo หรือ workflow ไม่เจอ (หรือ token ไม่ได้เลือก repo นี้)" -ForegroundColor Yellow }
        422 { Write-Host "  = ข้อมูลที่ส่งผิดรูปแบบ บอกผมได้เลย" -ForegroundColor Yellow }
        default { Write-Host ("  " + $_.Exception.Message) -ForegroundColor Yellow }
    }
}
Write-Host ""
Read-Host "กด Enter เพื่อปิด"
