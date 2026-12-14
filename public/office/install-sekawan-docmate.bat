@echo off
setlocal EnableExtensions
title Pemasang Add-in Sekawan DocMate (Word & Excel)

set "ADDIN_DIR=%USERPROFILE%\SekawanDocMateAddin"
set "MANIFEST_URL=https://sekawan-docmate.vercel.app/office/manifest.xml"
set "MANIFEST_PATH=%ADDIN_DIR%\manifest.xml"
set "ADDIN_ID=7c9e6679-7425-40de-944b-e07fc1f90ae7"
set "DEV_REG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "OLD_CATALOG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{7C9E6679-7425-40DE-944B-E07FC1F90AE7}"

echo ============================================================
echo   SEKAWAN DOCMATE - PEMASANG ADD-IN MS WORD ^& EXCEL
echo ============================================================
echo.

if not exist "%ADDIN_DIR%" (
  mkdir "%ADDIN_DIR%"
  if errorlevel 1 (
    echo [GAGAL] Tidak dapat membuat folder %ADDIN_DIR%
    pause
    exit /b 1
  )
)

echo [1/3] Menyiapkan file manifest.xml...
if exist "%~dp0manifest.xml" (
  copy /Y "%~dp0manifest.xml" "%MANIFEST_PATH%" >nul
  echo       Disalin dari folder lokal.
) else (
  curl.exe -fsSL "%MANIFEST_URL%" -o "%MANIFEST_PATH%" 2>nul
  if errorlevel 1 (
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -UseBasicParsing -Uri '%MANIFEST_URL%' -OutFile '%MANIFEST_PATH%'"
  )
  if not exist "%MANIFEST_PATH%" (
    echo [GAGAL] Tidak bisa mengunduh manifest.xml dari %MANIFEST_URL%
    echo         Pastikan koneksi internet aktif, atau letakkan manifest.xml di folder yang sama.
    pause
    exit /b 1
  )
  echo       Berhasil diunduh ke %MANIFEST_PATH%
)

echo [2/3] Mendaftarkan Add-in resmi di Windows (WEF\Developer, tanpa hak Admin)...
reg delete "%OLD_CATALOG_KEY%" /f >nul 2>&1
reg add "%DEV_REG_KEY%" /v "%ADDIN_ID%" /t REG_SZ /d "%MANIFEST_PATH%" /f >nul
if errorlevel 1 (
  echo [GAGAL] Gagal menulis konfigurasi Add-in ke Registry Windows.
  pause
  exit /b 1
)
echo       Add-in Sekawan DocMate berhasil didaftarkan.

echo [3/3] Selesai! Ikuti langkah berikut di Microsoft Word / Excel 365:
echo.
echo   Langkah 1: Tutup total (semua jendela) lalu buka kembali
echo              Microsoft Word atau Microsoft Excel.
echo   Langkah 2: Cek langsung tab "Beranda" (Home) di pojok kanan ribbon
echo              untuk tombol "Buka DocMate".
echo   Langkah 3: Jika belum muncul di ribbon, klik menu "Add-ins" di tab
echo              Home, pilih "More Add-ins" / "My Add-ins", lalu buka
echo              bagian "Developer Add-ins" dan klik "Sekawan DocMate".
echo ============================================================
pause
endlocal
