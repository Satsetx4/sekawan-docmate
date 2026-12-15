@echo off
setlocal EnableExtensions

if /I "%~1"=="--create-share" (
  set "SHARE_DIR=%~2"
  net share SekawanDocMateAddin /delete /y >nul 2>&1
  net share "SekawanDocMateAddin=%SHARE_DIR%" /GRANT:Everyone,READ >nul 2>&1
  exit /b %errorlevel%
)

title Pemasang Add-in Sekawan DocMate v1.1.0 (Word & Excel)

set "TARGET_PROFILE=%USERPROFILE%"
set "ADDIN_DIR=%TARGET_PROFILE%\SekawanDocMateAddin"
set "MANIFEST_URL=https://sekawan-docmate.vercel.app/office/manifest.xml"
set "MANIFEST_PATH=%ADDIN_DIR%\manifest.xml"
set "ADDIN_ID=7c9e6679-7425-40de-944b-e07fc1f90ae7"
set "CATALOG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\TrustedCatalogs\{7C9E6679-7425-40DE-944B-E07FC1F90AE7}"
set "DEV_REG_KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "UNC_SHARE=\\%COMPUTERNAME%\SekawanDocMateAddin"

echo ============================================================
echo   SEKAWAN DOCMATE v1.1.0 - PEMASANG ADD-IN WORD ^& EXCEL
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
  echo       Disalin dari folder lokal ke %MANIFEST_PATH%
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

echo [2/3] Menyiapkan Shared Folder katalog Office (UNC)...
set "SHARE_OK=0"
net session >nul 2>&1
if not errorlevel 1 (
  net share SekawanDocMateAddin /delete /y >nul 2>&1
  net share "SekawanDocMateAddin=%ADDIN_DIR%" /GRANT:Everyone,READ >nul 2>&1
  if not errorlevel 1 set "SHARE_OK=1"
) else (
  echo       Meminta izin Administrator (UAC) untuk membuat Shared Folder lokal...
  powershell -NoProfile -ExecutionPolicy Bypass -Command "try { $p = Start-Process -FilePath 'cmd.exe' -ArgumentList '/c \"\"%~f0\" --create-share \"%ADDIN_DIR%\"\"' -Verb RunAs -Wait -PassThru; exit $p.ExitCode } catch { exit 1 }"
  net share SekawanDocMateAddin >nul 2>&1
  if not errorlevel 1 set "SHARE_OK=1"
)

if "%SHARE_OK%"=="1" (
  reg add "%CATALOG_KEY%" /v "Id" /t REG_SZ /d "{7C9E6679-7425-40DE-944B-E07FC1F90AE7}" /f >nul
  reg add "%CATALOG_KEY%" /v "Url" /t REG_SZ /d "%UNC_SHARE%" /f >nul
  reg add "%CATALOG_KEY%" /v "Flags" /t REG_DWORD /d 1 /f >nul
  reg add "%DEV_REG_KEY%" /v "%ADDIN_ID%" /t REG_SZ /d "%MANIFEST_PATH%" /f >nul
  echo       Katalog Shared Folder aktif: %UNC_SHARE%
) else (
  echo       [INFO] Izin UAC dilewati/ditolak. Beralih otomatis ke mode Developer Add-ins...
  reg add "%DEV_REG_KEY%" /v "%ADDIN_ID%" /t REG_SZ /d "%MANIFEST_PATH%" /f >nul
  if errorlevel 1 (
    echo [GAGAL] Gagal menulis konfigurasi Add-in ke Registry Windows.
    pause
    exit /b 1
  )
  echo       Cadangan WEF\Developer berhasil didaftarkan.
)

echo.
echo [3/3] Selesai! Ikuti 3 langkah aktivasi di MS Word / Excel:
echo.
if "%SHARE_OK%"=="1" (
  echo   Langkah 1: Tutup semua jendela Microsoft Word/Excel lalu buka kembali.
  echo   Langkah 2: Buka tab "Sisipkan" (Insert) atau "Beranda" (Home),
  echo              klik "Add-ins" -^> "More Add-ins".
  echo   Langkah 3: Pilih tab "Shared Folder" (Folder Bersama), klik
  echo              "Sekawan DocMate", lalu klik Add.
) else (
  echo   Langkah 1: Tutup semua jendela Microsoft Word/Excel lalu buka kembali.
  echo   Langkah 2: Buka tab "Beranda" (Home), klik "Add-ins" -^> "More Add-ins".
  echo   Langkah 3: Buka tab "Developer Add-ins", lalu klik "Sekawan DocMate".
)
echo.
echo   Setelah aktif, tombol "Buka DocMate" muncul di tab Beranda (Home).
echo ============================================================
pause
endlocal
