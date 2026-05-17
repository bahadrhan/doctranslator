@echo off
setlocal enabledelayedexpansion

REM ===== Change to script directory so all files are written here =====
cd /d %~dp0

REM ===== Version Control Section =====

REM Check for version.txt, create if missing
if not exist version.txt (
    echo 1.0.0>version.txt
    echo Created version.txt with 1.0.0
)

REM Read current version
set /p current_version=<version.txt

echo ========================================
echo Current Version: %current_version%
echo ========================================
echo.

:version_choice
set /p choice="What type of version bump? (major/minor/patch): "
for /f "tokens=1-3 delims=." %%a in ("%current_version%") do (
    set major=%%a
    set minor=%%b
    set patch=%%c
)
if /i "%choice%"=="major" (
    set /a major+=1
    set minor=0
    set patch=0
) else if /i "%choice%"=="minor" (
    set /a minor+=1
    set patch=0
) else if /i "%choice%"=="patch" (
    set /a patch+=1
) else (
    echo Invalid choice. Please enter major, minor or patch.
    goto version_choice
)

set new_version=!major!.!minor!.!patch!
echo New version will be: !new_version!
set /p message="Enter version message: "

REM Update version.txt
echo !new_version!>version.txt

REM Append to version_history.txt
echo [!new_version!] %date% %time% - %message%>>version_history.txt

REM Show last 5 lines (works on Windows 10/11 with PowerShell)
echo.
echo Last 5 changes:
powershell -Command "Get-Content version_history.txt | Select-Object -Last 5"

REM Create version info file for PyInstaller (in current dir)
REM Each line must be appended, not as a ()-block!
>version_info.txt echo # UTF-8
>>version_info.txt echo VSVersionInfo^(
>>version_info.txt echo   ffi=FixedFileInfo^(
>>version_info.txt echo     filevers^=^(!major!, !minor!, !patch!, 0^),
>>version_info.txt echo     prodvers^=^(!major!, !minor!, !patch!, 0^),
>>version_info.txt echo     mask=0x3f^,
>>version_info.txt echo     flags=0x0^,
>>version_info.txt echo     OS=0x40004^,
>>version_info.txt echo     fileType=0x1^,
>>version_info.txt echo     subtype=0x0^,
>>version_info.txt echo     date=^(0, 0^)
>>version_info.txt echo     ^),
>>version_info.txt echo   kids=[
>>version_info.txt echo     StringFileInfo([
>>version_info.txt echo       StringTable(
>>version_info.txt echo         '040904B0',
>>version_info.txt echo         [StringStruct('FileDescription', 'DocTranslatorApp'),
>>version_info.txt echo         StringStruct('FileVersion', '!new_version!'),
>>version_info.txt echo         StringStruct('ProductVersion', '!new_version!'),
>>version_info.txt echo         StringStruct('OriginalFilename', 'DocTranslatorApp.exe'),
>>version_info.txt echo         StringStruct('ProductName', 'DocTranslatorApp')]
>>version_info.txt echo       )
>>version_info.txt echo     ]),
>>version_info.txt echo     VarFileInfo([VarStruct('Translation', [1033, 1200])])
>>version_info.txt echo   ]
>>version_info.txt echo ^)

REM Show the generated version_info.txt content for debugging
echo.
echo Content of version_info.txt:
type version_info.txt
echo.

REM ===== Continue with Build =====

set PYTHONPATH=%CD%

REM Clean previous builds
echo Cleaning previous builds...
rmdir /s /q dist
rmdir /s /q build
del /q run_gui.spec

REM Build with PyInstaller, using the version info file
echo Building executable...
pyinstaller run_gui.py ^
    --name "DocTranslatorApp" ^
    --onefile ^
    --windowed ^
    --clean ^
    --collect-all translation_release ^
    --hidden-import=translation_release.extraction ^
    --hidden-import=translation_release.replace ^
    --hidden-import=translation_release.character_counter ^
    --hidden-import=translation_release.translation_ui_full ^
    --hidden-import=translation_release.ui_launcher ^
    --hidden-import=translation_release.api_key_provider ^
    --hidden-import=translation_release.docm_caption_4 ^
    --hidden-import=translation_release.emailurlcheck_6 ^
    --hidden-import=translation_release.extract_all_3 ^
    --hidden-import=translation_release.extract_icon_1 ^
    --hidden-import=translation_release.replace_all_5 ^
    --hidden-import=translation_release.replace_icon_2 ^
    --hidden-import=translation_release.filter_all ^
    --hidden-import=translation_release.TranslationLogger ^
    --log-level=DEBUG ^
    --version-file version_info.txt

echo.
echo ✅ Build complete. Check the dist folder.
pause
