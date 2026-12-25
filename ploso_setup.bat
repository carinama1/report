@echo off
title Setup Akses - Toko Ploso
chcp 65001 >nul
net session >nul 2>&1
if %errorlevel% neq 0 (
  echo.
  echo Meminta izin administrator... klik YES / YA ya.
  powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; irm 'https://raw.githubusercontent.com/carinama1/report/main/scripts/ploso_setup.ps1' | iex"
echo.
echo ================================================
echo   SCREENSHOT layar ini, lalu kirim lewat WhatsApp.
echo   Tekan tombol apa saja untuk menutup.
echo ================================================
pause >nul
