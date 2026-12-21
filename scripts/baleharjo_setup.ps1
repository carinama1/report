# =======================================================
#  SETUP LAPORAN STOK - TOKO BALEHARJO  (v2)
#  Dijalankan lewat: irm <url> | iex  (PowerShell Admin)
#  Aman dijalankan berkali-kali.
# =======================================================
$ErrorActionPreference = "Continue"
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "   SETUP LAPORAN STOK - TOKO BALEHARJO" -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host ""

# --- Cari folder laporan ---
$dir = "C:\Users\DESKTOP\Desktop\laporan\report-main"
if (-not (Test-Path "$dir\run_stock.bat")) {
    Write-Host "Mencari folder laporan..." -ForegroundColor Yellow
    $found = Get-ChildItem C:\Users\*\Desktop -Recurse -Filter run_stock.bat -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($found) { $dir = $found.DirectoryName }
}
if (-not (Test-Path "$dir\run_stock.bat")) {
    Write-Host "[GAGAL] Folder laporan tidak ditemukan." -ForegroundColor Red
    Write-Host "        Tolong FOTO layar ini dan kirim ke bos." -ForegroundColor Red
    return
}
Write-Host "Folder: $dir" -ForegroundColor DarkGray
Write-Host ""

# --- 1. Ambil program terbaru ---
Write-Host "[1/4] Mengambil program terbaru..." -ForegroundColor Yellow
try {
    Invoke-WebRequest "https://raw.githubusercontent.com/carinama1/report/main/scripts/send_report.js" -OutFile "$dir\send_report.js" -UseBasicParsing
    Write-Host "      Berhasil." -ForegroundColor Green
} catch {
    Write-Host "      Gagal mengambil program. Cek koneksi internet." -ForegroundColor Red
}

# --- 2. Atur nomor WhatsApp tujuan (hanya sekali) ---
Write-Host "[2/4] Mengatur nomor WhatsApp tujuan..." -ForegroundColor Yellow
$cfg = "$dir\config.bat"
if (-not (Select-String $cfg -SimpleMatch 'STOCK_TO_1=6283845211126' -Quiet -ErrorAction SilentlyContinue)) {
    Add-Content $cfg 'set "STOCK_NO_WA="'
    Add-Content $cfg 'set STOCK_TO_COUNT=2'
    Add-Content $cfg 'set STOCK_TO_1=6283845211126'
    Add-Content $cfg 'set STOCK_TO_2=6287851550621'
}
Write-Host "      Nomor 1: 0838-4521-1126" -ForegroundColor Green
Write-Host "      Nomor 2: 0878-5155-0621" -ForegroundColor Green

# --- 3. Pasang akses bantuan jarak jauh (SSH) ---
Write-Host "[3/4] Memasang akses bantuan jarak jauh (SSH)..." -ForegroundColor Yellow
try {
    $key = 'ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAILiGPx4pOpWsGGCGw5CBDVybXC5BvhJNsyLdiRBjylj9 irfany@pinha.ai'

    # Pastikan OpenSSH Server terpasang
    $cap = Get-WindowsCapability -Online -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'OpenSSH.Server*' } | Select-Object -First 1
    if ($cap -and $cap.State -ne 'Installed') {
        Write-Host "      Memasang OpenSSH Server (sebentar)..." -ForegroundColor DarkGray
        Add-WindowsCapability -Online -Name $cap.Name -ErrorAction SilentlyContinue | Out-Null
    }

    # Service sshd: auto-start + jalankan
    Set-Service -Name sshd -StartupType Automatic -ErrorAction SilentlyContinue
    Start-Service sshd -ErrorAction SilentlyContinue

    # Firewall port 22
    if (-not (Get-NetFirewallRule -Name 'sshd-ssh-in' -ErrorAction SilentlyContinue)) {
        New-NetFirewallRule -Name 'sshd-ssh-in' -DisplayName 'OpenSSH Server (sshd)' -Enabled True `
            -Direction Inbound -Protocol TCP -Action Allow -LocalPort 22 -ErrorAction SilentlyContinue | Out-Null
    }

    # Pasang kunci di DUA lokasi (akun admin + akun biasa)
    $sshDir = "$env:ProgramData\ssh"
    if (Test-Path $sshDir) {
        $f = Join-Path $sshDir "administrators_authorized_keys"
        if (-not (Test-Path $f)) { New-Item -ItemType File $f -Force | Out-Null }
        if (-not (Select-String $f -SimpleMatch 'irfany@pinha.ai' -Quiet -ErrorAction SilentlyContinue)) { Add-Content $f $key -Encoding ascii }
        icacls $f /inheritance:r /grant "Administrators:F" /grant "SYSTEM:F" | Out-Null
    }
    $ud = Join-Path $env:USERPROFILE ".ssh"
    if (-not (Test-Path $ud)) { New-Item -ItemType Directory $ud -Force | Out-Null }
    $uf = Join-Path $ud "authorized_keys"
    if (-not (Test-Path $uf)) { New-Item -ItemType File $uf -Force | Out-Null }
    if (-not (Select-String $uf -SimpleMatch 'irfany@pinha.ai' -Quiet -ErrorAction SilentlyContinue)) { Add-Content $uf $key -Encoding ascii }

    Restart-Service sshd -ErrorAction SilentlyContinue
    $svc = (Get-Service sshd -ErrorAction SilentlyContinue)
    if ($svc) { Write-Host "      Berhasil. Service sshd: $($svc.Status)" -ForegroundColor Green }
    else { Write-Host "      OpenSSH Server belum terpasang - lapor bos." -ForegroundColor Red }
} catch {
    Write-Host "      Kendala SSH: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "      (Laporan stok tetap jalan, tidak masalah.)" -ForegroundColor DarkGray
}

# --- 4. Kirim laporan stok sekarang ---
Write-Host "[4/4] Mengirim laporan stok sekarang... (mohon tunggu +/- 1 menit)" -ForegroundColor Yellow
$out = & "$dir\run_stock.bat" 2>&1 | Out-String
($out -split "`n") | Select-String "Store:|Items:|Upload|Sent to|sent:|GAVE UP|GAGAL|error|HTTP|DONE|tertunda" | ForEach-Object { Write-Host ("   " + $_.ToString().Trim()) }

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
if ($out -match 'sent:true') {
    Write-Host "   BERHASIL - LAPORAN TERKIRIM (sent:true)" -ForegroundColor Green
    Write-Host "   ke 6283845211126 dan 6287851550621" -ForegroundColor Green
} else {
    Write-Host "   BELUM ADA KONFIRMASI 'sent:true'." -ForegroundColor Red
    Write-Host "   Screenshot layar ini, kirim lewat WhatsApp." -ForegroundColor Red
}
Write-Host "==============================================" -ForegroundColor Cyan

# --- Status akses jarak jauh (untuk dicek bos) ---
$svc2 = (Get-Service sshd -ErrorAction SilentlyContinue)
Write-Host ""
Write-Host "Status SSH: " -NoNewline -ForegroundColor White
if ($svc2 -and $svc2.Status -eq 'Running') { Write-Host "AKTIF (Running)" -ForegroundColor Green }
elseif ($svc2) { Write-Host "ADA tapi $($svc2.Status)" -ForegroundColor Yellow }
else { Write-Host "TIDAK ADA" -ForegroundColor Red }
Write-Host ""
Write-Host ">> Tolong SCREENSHOT layar ini, kirim lewat WhatsApp. <<" -ForegroundColor Yellow
Write-Host ""
