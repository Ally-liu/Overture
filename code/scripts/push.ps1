# push.ps1 - push with automatic fallback: direct first, then via local proxy (127.0.0.1:7890)
# Usage: run from repo root (or: powershell -File code\scripts\push.ps1)
$proxy = "http://127.0.0.1:7890"
for ($round = 1; $round -le 3; $round++) {
    Write-Output "--- round $round : direct ---"
    git push
    if ($LASTEXITCODE -eq 0) { Write-Output "PUSH OK (direct)"; exit 0 }
    Write-Output "--- round $round : via proxy $proxy ---"
    git -c http.proxy=$proxy push
    if ($LASTEXITCODE -eq 0) { Write-Output "PUSH OK (proxy)"; exit 0 }
    Start-Sleep -Seconds 3
}
Write-Output "PUSH FAILED after 3 rounds - check network / proxy node (is the VPN node alive?)"
exit 1
