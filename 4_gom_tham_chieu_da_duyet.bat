@echo off
chcp 65001 >nul
cd /d "%~dp0"
REM Sau khi cham tay xong file _RAG.xlsx: keo tha file _RAG.xlsx vao file .bat nay (co the nhieu file).
if "%~1"=="" (echo Keo tha file _RAG.xlsx da cham tay vao day & pause & exit /b)
python code\danh_gia_rag.py --gom-duyet %*
pause
