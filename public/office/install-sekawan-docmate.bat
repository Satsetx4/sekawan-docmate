@echo off
setlocal EnableExtensions
title Pemasang Add-in Sekawan DocMate (Word & Excel)

set "ADDIN_DIR=%USERPROFILE%\SekawanDocMateAddin"
set "MANIFEST_URL=https://sekawan-docmate.vercel.app/office/manifest.xml"
set "MANIFEST_PATH=%ADDIN_DIR%\manifest.xml"
set "REG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{7C9E6679-7425-40DE-944B-E07FC1F90AE7}"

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

echo [2/3] Mendaftarkan Trusted Catalog di Windows (tanpa hak Admin)...
reg add "%REG_KEY%" /v "Id" /t REG_SZ /d "{7C9E6679-7425-40DE-944B-E07FC1F90AE7}" /f >nul
reg add "%REG_KEY%" /v "Url" /t REG_SZ /d "%ADDIN_DIR%" /f >nul
reg add "%REG_KEY%" /v "Flags" /t REG_DWORD /d 1 /f >nul
if errorlevel 1 (
  echo [GAGAL] Gagal menulis konfigurasi TrustedCatalogs di Registry.
  pause
  exit /b 1
)
echo       Katalog lokal berhasil didaftarkan.

echo [3/3] Selesai! Ikuti 3 langkah aktivasi di Microsoft Word / Excel:
echo.
echo   Langkah 1: Tutup lalu buka kembali Microsoft Word atau Excel.
echo   Langkah 2: Buka tab "Sisipkan" (Insert) atau "Beranda" (Home),
echo              klik "Add-in Saya" (My Add-ins) / "Add-ins".
echo   Langkah 3: Pilih tab "FOLDER BERSAMA" (SHARED FOLDER), lalu klik
echo              "Sekawan DocMate" dan tekan Tambah (Add).
echo.
echo   Setelah aktif, tombol "Buka DocMate" akan muncul di tab Beranda (Home).
echo ============================================================
pause
endlocal
