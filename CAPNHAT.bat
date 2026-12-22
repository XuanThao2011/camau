@echo off
chcp 65001 >nul
cd /d "%~dp0"
python build.py || goto loi
git add -A
git commit -m "Cap nhat du lieu"
git push || goto loi
echo DA CAP NHAT XONG
pause
exit /b
:loi
echo CO LOI, xem thong bao phia tren
pause
