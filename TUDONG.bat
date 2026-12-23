@echo off
chcp 65001 >nul
set PYTHONUTF8=1
cd /d "%~dp0"
set LOG=%TEMP%\capnhat_camau.txt
python build.py >"%LOG%" 2>&1 || exit /b 1
git add data >>"%LOG%" 2>&1
git commit --amend -m "Cap nhat du lieu" >>"%LOG%" 2>&1
git push --force-with-lease >>"%LOG%" 2>&1
