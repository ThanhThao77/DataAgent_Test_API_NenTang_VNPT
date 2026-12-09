@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM Cham Pass/Fail tu log (khong goi API). Khong co tham so thi script hoi chon file trong ket_qua\
if "%~1"=="" (python code\danh_gia_rag.py) else (python code\danh_gia_rag.py --ket-qua "%~1")
pause
