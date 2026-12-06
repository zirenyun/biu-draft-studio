<#
.SYNOPSIS
  Menjalankan server DraftLab secara lokal via HTTPS (https://localhost:8443) untuk uji coba Word Add-in offline.
.DESCRIPTION
  Membuat sertifikat self-signed di D:\tools\biu\.tmp\certs (bukan di Drive C) menggunakan Python cryptography.
#>
param(
    [int]$Port = 8443
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$PyExe = Join-Path $RepoRoot ".venv\Scripts\python.exe"
$CertDir = Join-Path $RepoRoot ".tmp\certs"
New-Item -ItemType Directory -Path $CertDir -Force | Out-Null

$CertFile = Join-Path $CertDir "localhost.crt"
$KeyFile = Join-Path $CertDir "localhost.key"

if (-not (Test-Path $CertFile) -or -not (Test-Path $KeyFile)) {
    Write-Host "Membuat sertifikat TLS self-signed di $CertDir ..." -ForegroundColor Cyan
    & $PyExe -c @"
import datetime
from pathlib import Path
from cryptography import x509
from cryptography.x509.oid import NameOID
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa

key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
subject = issuer = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, 'localhost')])
cert = (
    x509.CertificateBuilder()
    .subject_name(subject)
    .issuer_name(issuer)
    .public_key(key.public_key())
    .serial_number(x509.random_serial_number())
    .not_valid_before(datetime.datetime.now(datetime.timezone.utc) - datetime.timedelta(days=1))
    .not_valid_after(datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(days=365))
    .add_extension(x509.SubjectAlternativeName([x509.DNSName('localhost')]), critical=False)
    .sign(key, hashes.SHA256())
)
Path(r'$KeyFile').write_bytes(key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.TraditionalOpenSSL, serialization.NoEncryption()))
Path(r'$CertFile').write_bytes(cert.public_bytes(serialization.Encoding.PEM))
"@
}

Write-Host "Menjalankan DraftLab HTTPS lokal di https://localhost:$Port/word-addin ..." -ForegroundColor Green
Write-Host "Buka sekali di browser lalu percayai sertifikat lokal sebelum membuka di Word." -ForegroundColor Yellow
Push-Location $RepoRoot
try {
    & $PyExe -m uvicorn src.web.app:app --host 127.0.0.1 --port $Port --ssl-certfile $CertFile --ssl-keyfile $KeyFile
} finally {
    Pop-Location
}
