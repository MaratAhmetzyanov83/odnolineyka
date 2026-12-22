@echo off
setlocal
rem Copy fresh .lsp/.dcl/.csv/docs from ..\2_AutoCAD and ..\4_Instructions into this folder.
where py >nul 2>nul
if errorlevel 1 (
    python "%~dp0sync_from_project.py"
) else (
    py "%~dp0sync_from_project.py"
)
set "sx_update_rc=%errorlevel%"
pause
exit /b %sx_update_rc%
