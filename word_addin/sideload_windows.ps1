<#
.SYNOPSIS
  Daftarkan (atau hapus) folder katalog DraftLab Add-in untuk Microsoft Word Desktop di Windows.
.DESCRIPTION
  Mendaftarkan folder manifest XML lokal ke Trusted Add-in Catalog milik pengguna saat ini (HKCU),
  tanpa hak Administrator dan tanpa menginstal Python/Node di laptop pengguna.
.EXAMPLE
  .\sideload_windows.ps1
  .\sideload_windows.ps1 -LocalDev
  .\sideload_windows.ps1 -Uninstall
#>
param(
    [switch]$LocalDev,
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$CatalogGuid = "{9D6F4B20-3E51-4A84-B6E2-4C9A7F118D2A}"
$RegPath = "HKCU:\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\$CatalogGuid"

if ($Uninstall) {
    if (Test-Path $RegPath) {
        Remove-Item -Path $RegPath -Recurse -Force
        Write-Host "Katalog DraftLab telah dihapus dari Microsoft Word Desktop." -ForegroundColor Yellow
    } else {
        Write-Host "Katalog DraftLab tidak ditemukan di registry." -ForegroundColor DarkGray
    }
    exit 0
}

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$CatalogDir = Join-Path $ScriptDir "catalog"
New-Item -ItemType Directory -Path $CatalogDir -Force | Out-Null

$SrcManifest = if ($LocalDev) { Join-Path $ScriptDir "manifest.local.xml" } else { Join-Path $ScriptDir "manifest.xml" }
if (-not (Test-Path $SrcManifest)) {
    throw "File manifest tidak ditemukan: $SrcManifest"
}

Copy-Item -Path $SrcManifest -Destination (Join-Path $CatalogDir "draftlab-word-manifest.xml") -Force

$ComputerName = $env:COMPUTERNAME
$DriveLetter = $CatalogDir.Substring(0, 1).ToUpper()
$UncFallback = "\\$ComputerName\$DriveLetter`$$($CatalogDir.Substring(2))"

# Word Desktop WAJIB memakai UNC network path (\\PC\Share), bukan C:\ atau D:\
$ShareName = "DraftLabCatalog"
$UncShare = "\\$ComputerName\$ShareName"
$CatalogUrl = $UncFallback

try {
    $existingShare = net share $ShareName 2>$null
    if ($LASTEXITCODE -eq 0) {
        $CatalogUrl = $UncShare
    } elseif (Test-Path $UncFallback) {
        $CatalogUrl = $UncFallback
    }
} catch {
    $CatalogUrl = $UncFallback
}

New-Item -Path $RegPath -Force | Out-Null
New-ItemProperty -Path $RegPath -Name "Id" -Value $CatalogGuid -PropertyType String -Force | Out-Null
New-ItemProperty -Path $RegPath -Name "Url" -Value $CatalogUrl -PropertyType String -Force | Out-Null
New-ItemProperty -Path $RegPath -Name "Flags" -Value 1 -PropertyType DWord -Force | Out-Null

Write-Host ""
Write-Host "DraftLab Word Add-in berhasil didaftarkan!" -ForegroundColor Green
Write-Host "Folder Katalog : $CatalogDir"
Write-Host "Mode Manifest  : $(if ($LocalDev) { 'Local HTTPS (https://localhost:8443)' } else { 'Cloud HTTPS (Railway Live)' })"
Write-Host ""
Write-Host "Langkah membuka di Microsoft Word Desktop:" -ForegroundColor Cyan
Write-Host "  1. Tutup dan buka kembali Microsoft Word."
Write-Host "  2. Buka tab Insert (Sisipkan) -> Get Add-ins / My Add-ins -> pilih tab 'Shared Folder'."
Write-Host "  3. Klik 'DraftLab' lalu klik 'Add'. Tombol 'Buka DraftLab' akan muncul di tab Home."
Write-Host ""
Write-Host "Catatan Word Web (Gratis di browser): tidak perlu menjalankan skrip ini -- cukup unggah 'manifest.xml' lewat Add-ins -> Upload My Add-in." -ForegroundColor DarkGray
