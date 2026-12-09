@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM Chay bo cau hoi cho 1 agent. Nho bat VPN (FortiClient) truoc.
REM Cach dung: 1_chay_cau_hoi.bat hpg-data-router-agent
REM Chay 2 agent song song: mo 2 cua so, moi cua so 1 agent.
set AGENT=%1
if "%AGENT%"=="" set /p AGENT=Ten agent (vd hpg-data-router-agent): 
python code\run_hp_nentang.py --sheet all --agent %AGENT% --luong 10
pause
