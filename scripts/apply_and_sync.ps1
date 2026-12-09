# 排程用:把網頁送出的儲位編輯寫進 WMS.xlsx,有寫入才接著重新產生 data.json 並發布。
# 沒有設定檔、沒有待處理修改、或 WMS 更新流程正在執行時,都會直接結束。
$ErrorActionPreference = "Stop"
$repo = "C:\ATK\Project\AI Agent\WMS-Web"
$logFile = Join-Path $repo "scripts\apply_edits.log"

function Log($msg) {
    Add-Content -Path $logFile -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $msg" -Encoding utf8
}

Set-Location $repo

if (-not (Test-Path (Join-Path $repo "scripts\edit_config.json"))) { exit 0 }

# 網站「ERP 查詢」(製令 / 採購單):直接用 SQL 查 ERP 資料庫並回傳(只讀不寫,不受下面 WMS 更新流程影響)
try {
    python -I scripts\erpq_sql.py | Out-Null
} catch {
    Log "ERPQ ERROR: $($_.Exception.Message)"
}

# 每分鐘的排程在這一分鐘內最多跑 3 輪(0、20、40 秒):網頁按下簽核/收料/編輯後,平均等待由 30 秒縮短到約 10 秒。
# 第 2、3 輪只做「ERP 查詢 + 取回網頁修改」;中繼服務回錯誤(含 429 請求過多)就不再加跑,等下一分鐘。
$started = Get-Date
$round = 0
while ($true) {
    $round++
    $failed = $false
    # WMS 更新流程(一鍵更新.exe / schedule_wms.ps1)執行中先不處理,避免兩邊同時寫入主檔
    $busy = Get-CimInstance Win32_Process | Where-Object {
        $_.Name -like 'WMS*.exe' -or ($_.Name -eq 'powershell.exe' -and $_.CommandLine -like '*schedule_wms.ps1*')
    }
    if ($busy) {
        if ($round -eq 1) { Log "WMS 更新流程執行中,略過本次" }
        exit 0
    }
    try {
        python -I scripts\apply_edits.py | Out-Null
        $publish = ($LASTEXITCODE -eq 10)
        if ($LASTEXITCODE -eq 1) { $failed = $true }
        if (-not $publish -and $round -eq 1 -and (Test-Path (Join-Path $repo "scripts\auth_config.json"))) {
            # 管理者停用/刪除帳號或拿掉成本權限時,伺服器會換資料金鑰;取回新金鑰後立刻重新加密發布(Claude Security F2/F6/F7)
            python -I scripts\setup_auth.py --sync | Out-Null
            if ($LASTEXITCODE -eq 10) { Log "資料金鑰已更換,重新加密發布"; $publish = $true }
        }
        if ($publish) {
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo "scripts\sync_and_publish.ps1")
        }
    } catch {
        Log "ERROR: $($_.Exception.Message)"
        $failed = $true
    }
    if ($failed -or $round -ge 3) { break }
    $wait = 20 * $round - ((Get-Date) - $started).TotalSeconds
    if ($wait -gt 0) { Start-Sleep -Seconds ([int]$wait) }
    if (((Get-Date) - $started).TotalSeconds -gt 45) { break }
    # 後續輪:ERP 查詢也再處理一次
    try { python -I scripts\erpq_sql.py | Out-Null } catch { Log "ERPQ ERROR: $($_.Exception.Message)" }
}
