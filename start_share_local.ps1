param(
    [int]$Port = 8080,
    [string]$Passcode = "",
    [switch]$NoTunnel
)

$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
$PyExe = Join-Path $Root ".venv\Scripts\python.exe"

if (-not (Test-Path $PyExe)) {
    Write-Error "Virtual environment tidak ditemukan di $PyExe"
    exit 1
}

if ($Passcode) {
    $env:APP_PASSCODE = $Passcode
    Write-Host "[DraftLab] APP_PASSCODE diaktifkan untuk sesi share ini." -ForegroundColor Yellow
}

$env:HOST = "127.0.0.1"
$env:PORT = "$Port"

Write-Host "[DraftLab] Menjalankan FastAPI di http://127.0.0.1:$Port ..." -ForegroundColor Cyan
$serverProc = Start-Process -FilePath $PyExe -ArgumentList "-m", "uvicorn", "src.web.app:app", "--host", "127.0.0.1", "--port", "$Port" -WorkingDirectory $Root -PassThru -NoNewWindow

try {
    $ready = $false
    for ($i = 0; $i -lt 30; $i++) {
        Start-Sleep -Milliseconds 400
        try {
            $resp = Invoke-WebRequest -Uri "http://127.0.0.1:$Port/health" -UseBasicParsing -TimeoutSec 2
            if ($resp.StatusCode -eq 200) {
                $ready = $true
                break
            }
        } catch {
            # Wait for uvicorn startup
        }
    }

    if (-not $ready) {
        Write-Error "Server gagal merespons /health pada port $Port."
        exit 1
    }

    Write-Host "[DraftLab] Server sehat dan siap di http://127.0.0.1:$Port" -ForegroundColor Green

    if (-not $NoTunnel) {
        $cf = Get-Command cloudflared -ErrorAction SilentlyContinue
        if ($cf) {
            Write-Host "[DraftLab] Membuka Cloudflare Quick Tunnel (bagikan URL *.trycloudflare.com ke tester)..." -ForegroundColor Green
            & $cf.Source tunnel --url "http://127.0.0.1:$Port"
        } else {
            Write-Host "[DraftLab] cloudflared tidak ditemukan. Untuk link publik instan dari laptop:" -ForegroundColor Yellow
            Write-Host "           winget install Cloudflare.cloudflared" -ForegroundColor Gray
            Write-Host "[DraftLab] Server lokal tetap berjalan. Tekan Ctrl+C untuk berhenti." -ForegroundColor Cyan
            Wait-Process -Id $serverProc.Id
        }
    } else {
        Write-Host "[DraftLab] Mode lokal aktif (-NoTunnel). Tekan Ctrl+C untuk berhenti." -ForegroundColor Cyan
        Wait-Process -Id $serverProc.Id
    }
} finally {
    if ($serverProc -and -not $serverProc.HasExited) {
        Write-Host "`n[DraftLab] Menghentikan server..." -ForegroundColor Gray
        Stop-Process -Id $serverProc.Id -Force -ErrorAction SilentlyContinue
    }
}
