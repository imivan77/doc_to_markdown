@echo off
setlocal
echo Building DocxToMarkdown.xlsm offline...
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\Build-DocxToMarkdownWorkbook.ps1"
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo Build did not complete. See instructions above.
    pause
    exit /b %ERRORLEVEL%
)
echo.
pause
