@echo off
setlocal
echo Creating Desktop Shortcut for Report Formatter...

set TARGET_EXE=%~dp0ReportFormatter.exe
set SHORTCUT_PATH=%USERPROFILE%\Desktop\Report Formatter.lnk

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut('%SHORTCUT_PATH%'); $s.TargetPath = '%TARGET_EXE%'; $s.WorkingDirectory = '%~dp0'; $s.Description = 'Report Formatter - Document Typesetting'; $s.Save()"

if exist "%SHORTCUT_PATH%" (
    echo [SUCCESS] Shortcut created on Desktop: "%SHORTCUT_PATH%"
) else (
    echo [NOTE] Could not create shortcut automatically. You can directly run:
    echo "%TARGET_EXE%"
)

pause
