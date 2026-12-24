@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set BOQUA=
cd /d "%~dp0"
set DA_CHAY=
set LOG=%TEMP%\capnhat_camau.txt
rem chi cho mot lan cap nhat chay tai mot thoi diem
call :chay 9>"%TEMP%\capnhat_camau.lock"
if not defined DA_CHAY echo Dang co lan cap nhat khac chay, doi vai phut roi thu lai.
pause
exit /b
:chay
set DA_CHAY=1
tasklist /fi "imagename eq git.exe" | find /i "git.exe" >nul || del .git\index.lock 2>nul
python build.py || goto loi
git add -A || goto loi
git diff --cached --quiet && goto day
git commit -m "Cap nhat du lieu" || goto loi
:day
git push || goto loi
echo DA CAP NHAT XONG
exit /b
:loi
echo CO LOI, xem thong bao phia tren
exit /b 1
