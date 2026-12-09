@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM Chi chay luot 2 cho cac cau DA CHAY ma agent hoi lai (gui tin bo sung vao thread cu).
set AGENT=%1
if "%AGENT%"=="" set /p AGENT=Ten agent: 
python code\run_hp_nentang.py --sheet all --agent %AGENT% --chi-hoi-lai --luong 5
pause
