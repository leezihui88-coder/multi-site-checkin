@echo off
rem 在這台電腦開報到網頁；各區電腦用瀏覽器開 http://本機IP:8501
chcp 65001 >nul
cd /d "%~dp0"
python -m streamlit run checkin_web.py --server.address 0.0.0.0 --server.port 8501
pause
