# วาง token ลงไฟล์ .bas ให้ถูกที่ถูก encoding แล้วทดสอบยิงจริงในทีเดียว
# token จะไม่ขึ้นบนจอ และไฟล์ .local.bas ถูกกันไม่ให้ขึ้น git ไว้แล้ว

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$bas = Join-Path $PSScriptRoot "PublishShipSchedule.local.bas"
$enc = New-Object System.Text.UTF8Encoding($true)   # UTF-8 + BOM

Write-Host ""
Write-Host "=== ตั้งค่า token ของเว็บตารางเรือ ===" -ForegroundColor Cyan

if (-not (Test-Path $bas)) {
    Write-Host "  ไม่พบไฟล์ PublishShipSchedule.local.bas" -ForegroundColor Red
    Read-Host "กด Enter เพื่อปิด"; exit
}

Write-Host "คลิกขวาเพื่อวาง token แล้วกด Enter (จะไม่เห็นตัวหนังสือ ถือว่าปกติ)" -ForegroundColor Yellow
$sec = Read-Host "token" -AsSecureString
$ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
$t   = [Runtime.InteropServices.Marshal]::PtrToStringAuto($ptr).Trim()
[Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)

if ($t -eq "") {
    Write-Host "  ไม่ได้ใส่อะไรมา - ยกเลิก" -ForegroundColor Red
    Read-Host "กด Enter เพื่อปิด"; exit
}
if ($t -notmatch '^github_pat_[A-Za-z0-9_]+$') {
    Write-Host "  สิ่งที่วางมาไม่ใช่รูปแบบ token (ต้องขึ้นต้น github_pat_ และไม่มีช่องว่าง)" -ForegroundColor Red
    Write-Host ("  ที่วางมายาว {0} ตัวอักษร ขึ้นต้นด้วย '{1}'" -f $t.Length, $t.Substring(0, [Math]::Min(6, $t.Length))) -ForegroundColor Yellow
    Write-Host "  น่าจะก๊อปผิดอย่าง ลองก๊อปจากกล่องเขียวในหน้า GitHub ใหม่" -ForegroundColor Yellow
    Read-Host "กด Enter เพื่อปิด"; exit
}

$txt = [System.IO.File]::ReadAllText($bas, $enc)
$new = [regex]::Replace($txt, '(GH_TOKEN\s+As String\s*=\s*")[^"]*(")', ('${1}' + $t + '${2}'), 1)
if ($new -eq $txt) {
    Write-Host "  หาบรรทัด GH_TOKEN ไม่เจอ หรือมีค่าเดิมอยู่แล้วเหมือนกันเป๊ะ" -ForegroundColor Yellow
}
[System.IO.File]::WriteAllText($bas, $new, $enc)
Write-Host ("  เขียน token ลงไฟล์แล้ว ({0} ตัวอักษร)" -f $t.Length) -ForegroundColor Green

Write-Host ""
Write-Host "  กำลังทดสอบยิงขึ้น GitHub..." -ForegroundColor Gray
$h = @{
    Authorization          = "Bearer $t"
    Accept                 = "application/vnd.github+json"
    "X-GitHub-Api-Version" = "2022-11-28"
    "User-Agent"           = "LMPT1-ShipSchedule"
}
$uri = "https://api.github.com/repos/chytq/lmpt1-ship-schedule/actions/workflows/update-site.yml/dispatches"
$body = '{"ref":"main","inputs":{"cocard":"[{\"no\":995,\"act\":211268.418}]"}}'
try {
    Invoke-RestMethod -Method Post -Uri $uri -Headers $h -ContentType "application/json" -Body $body -ErrorAction Stop | Out-Null
    Write-Host ""
    Write-Host "  ผ่านหมดแล้ว - เอาไฟล์ .local.bas เข้า Excel ได้เลย" -ForegroundColor Green
}
catch {
    $code = ""
    if ($_.Exception.Response) { $code = [int]$_.Exception.Response.StatusCode }
    Write-Host ""
    Write-Host "  ยิงไม่ผ่าน - HTTP $code" -ForegroundColor Red
    switch ($code) {
        401 { Write-Host "  = token ผิด หรือก๊อปมาไม่ครบ" -ForegroundColor Yellow }
        403 { Write-Host "  = สิทธิ์ไม่พอ ต้องเป็น Actions: Read and write" -ForegroundColor Yellow }
        404 { Write-Host "  = token ไม่ได้เลือก repo นี้ หรือชื่อ workflow ไม่ตรง" -ForegroundColor Yellow }
        default { Write-Host ("  " + $_.Exception.Message) -ForegroundColor Yellow }
    }
}
Write-Host ""
Read-Host "กด Enter เพื่อปิด"
