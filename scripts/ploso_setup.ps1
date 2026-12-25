# =======================================================
#  SETUP + AKSES JARAK JAUH - TOKO PLOSO
#  Dijalankan lewat: irm <url> | iex  (PowerShell Admin)
#  Aman dijalankan berkali-kali.
# =======================================================
$ErrorActionPreference = "Continue"
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 } catch {}

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host "   SETUP + AKSES - TOKO PLOSO" -ForegroundColor Cyan
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host ""

# --- Cari folder laporan Ploso ---
$dir = "C:\iPOS-Report"
if (-not (Test-Path "$dir\run_stock.bat")) {
    Write-Host "Mencari folder laporan..." -ForegroundColor Yellow
    $hit = Get-ChildItem C:\Users\*\Desktop -Recurse -Filter run_stock.bat -ErrorAction SilentlyContinue |
           Where-Object { $_.FullName -notmatch 'aleharjo' } | Select-Object -First 1
    if ($hit) { $dir = $hit.DirectoryName }
}
if (-not (Test-Path "$dir\run_stock.bat")) {
    Write-Host "[GAGAL] Folder laporan Ploso tidak ditemukan." -ForegroundColor Red
    Write-Host "        Foto layar ini, kirim lewat WhatsApp." -ForegroundColor Red
    return
}
Write-Host "Folder: $dir" -ForegroundColor DarkGray

# --- 1. Ambil program terbaru ---
Write-Host ""
Write-Host "[1/4] Mengambil program terbaru..." -ForegroundColor Yellow
try {
    Invoke-WebRequest "https://raw.githubusercontent.com/carinama1/report/main/scripts/send_report.js" -OutFile "$dir\send_report.js" -UseBasicParsing
    Write-Host "      Berhasil." -ForegroundColor Green
} catch { Write-Host "      Gagal mengambil program. Cek internet." -ForegroundColor Red }

# --- 2. Pasang akses jarak jauh (SSH) ---
Write-Host "[2/4] Memasang akses jarak jauh (SSH)..." -ForegroundColor Yellow
try {
    $key = 'ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAILiGPx4pOpWsGGCGw5CBDVybXC5BvhJNsyLdiRBjylj9 irfany@pinha.ai'
    $cap = Get-WindowsCapability -Online -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'OpenSSH.Server*' } | Select-Object -First 1
    if ($cap -and $cap.State -ne 'Installed') {
        Write-Host "      Memasang OpenSSH Server (sebentar)..." -ForegroundColor DarkGray
        Add-WindowsCapability -Online -Name $cap.Name -ErrorAction SilentlyContinue | Out-Null
    }
    Set-Service -Name sshd -StartupType Automatic -ErrorAction SilentlyContinue
    Start-Service sshd -ErrorAction SilentlyContinue
    if (-not (Get-NetFirewallRule -Name 'sshd-ssh-in' -ErrorAction SilentlyContinue)) {
        New-NetFirewallRule -Name 'sshd-ssh-in' -DisplayName 'OpenSSH Server (sshd)' -Enabled True `
            -Direction Inbound -Protocol TCP -Action Allow -LocalPort 22 -ErrorAction SilentlyContinue | Out-Null
    }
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
}

# --- 3. Pastikan Tailscale aktif (untuk akses jarak jauh) ---
Write-Host "[3/4] Memastikan Tailscale aktif..." -ForegroundColor Yellow
try {
    Start-Service Tailscale -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 3
    $tsexe = @("C:\Program Files\Tailscale\tailscale.exe","C:\Program Files (x86)\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if ($tsexe) {
        $ip = (& $tsexe ip -4 2>$null | Select-Object -First 1)
        if ($ip) { Write-Host "      Tailscale IP: $ip" -ForegroundColor Green }
        else { Write-Host "      Tailscale aktif tapi belum dapat IP (jaringan toko mungkin blokir)." -ForegroundColor Yellow }
    } else { Write-Host "      Tailscale tidak ditemukan - dilewati." -ForegroundColor Yellow }
} catch { Write-Host "      Tailscale: dilewati." -ForegroundColor DarkGray }

# --- 4. Jalankan laporan stok (refresh data) ---
Write-Host "[4/4] Menjalankan laporan stok... (mohon tunggu +/- 1 menit)" -ForegroundColor Yellow
$out = & "$dir\run_stock.bat" 2>&1 | Out-String
($out -split "`n") | Select-String "Store:|Items:|Upload|Sent to|sent:|GAVE UP|GAGAL|error|HTTP|DONE|tertunda" | ForEach-Object { Write-Host ("   " + $_.ToString().Trim()) }

Write-Host ""
Write-Host "==============================================" -ForegroundColor Cyan
$svc2 = (Get-Service sshd -ErrorAction SilentlyContinue)
Write-Host "Status SSH : " -NoNewline -ForegroundColor White
if ($svc2 -and $svc2.Status -eq 'Running') { Write-Host "AKTIF (Running)" -ForegroundColor Green }
elseif ($svc2) { Write-Host "$($svc2.Status)" -ForegroundColor Yellow }
else { Write-Host "TIDAK ADA" -ForegroundColor Red }
if ($out -match 'sent:true') { Write-Host "Laporan    : TERKIRIM (sent:true)" -ForegroundColor Green }
elseif ($out -match 'tertunda') { Write-Host "Laporan    : DB belum siap (tertunda)" -ForegroundColor Yellow }
else { Write-Host "Laporan    : cek baris di atas" -ForegroundColor Yellow }
Write-Host "==============================================" -ForegroundColor Cyan
Write-Host ""
Write-Host ">> Tolong SCREENSHOT layar ini, kirim lewat WhatsApp. <<" -ForegroundColor Yellow
Write-Host ""
