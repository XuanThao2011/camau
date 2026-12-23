@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set BOQUA=
cd /d "%~dp0"
python build.py || goto loi
git add -A || goto loi
git diff --cached --quiet && goto day
git commit -m "Cap nhat du lieu" || goto loi
:day
git push || goto loi
echo DA CAP NHAT XONG
pause
exit /b
:loi
echo CO LOI, xem thong bao phia tren
pause
