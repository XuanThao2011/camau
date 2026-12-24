@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set BOQUA=1
cd /d "%~dp0"
set DA_CHAY=
set LOG=%TEMP%\capnhat_camau.txt
rem chi cho mot lan cap nhat chay tai mot thoi diem
call :chay 9>"%TEMP%\capnhat_camau.lock"
exit /b %errorlevel%
:chay
set DA_CHAY=1
tasklist /fi "imagename eq git.exe" | find /i "git.exe" >nul || del .git\index.lock 2>nul
python build.py >"%LOG%" 2>&1 || exit /b 1
git add data >>"%LOG%" 2>&1 || exit /b 1
git diff --cached --quiet && goto day
git commit --amend -m "Cap nhat du lieu" >>"%LOG%" 2>&1 || exit /b 1
:day
git push --force-with-lease >>"%LOG%" 2>&1
exit /b %errorlevel%
