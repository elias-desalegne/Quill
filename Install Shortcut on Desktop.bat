@echo off
setlocal
echo Creating Desktop Shortcut for Quill...

set TARGET_EXE=%~dp0Quill.exe
set ICON_PATH=%~dp0quill.ico
set SHORTCUT_PATH=%USERPROFILE%\Desktop\Quill.lnk
set OLD_SHORTCUT=%USERPROFILE%\Desktop\Report Formatter.lnk

if exist "%OLD_SHORTCUT%" del "%OLD_SHORTCUT%"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $s = $ws.CreateShortcut('%SHORTCUT_PATH%'); $s.TargetPath = '%TARGET_EXE%'; $s.WorkingDirectory = '%~dp0'; $s.IconLocation = '%ICON_PATH%'; $s.Description = 'Quill - Markdown to Word Report Formatter'; $s.Save()"

if exist "%SHORTCUT_PATH%" (
    echo [SUCCESS] Shortcut created on Desktop: "%SHORTCUT_PATH%"
) else (
    echo [NOTE] Could not create shortcut automatically. You can directly run:
    echo "%TARGET_EXE%"
)

pause
