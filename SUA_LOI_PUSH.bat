@echo off
chcp 65001 >nul
set PYTHONUTF8=1
set BOQUA=
cd /d "%~dp0"
if not exist build.py goto saicho
if not exist .git goto saicho
findstr /c:"capNhat" index.html >nul || goto thieuindex

echo === 1. Lay ban sach tu GitHub ...
set URL=
for /f "delims=" %%u in ('git remote get-url origin') do set URL=%%u
if not defined URL goto loi
set MOI=%TEMP%\camau_moi_%RANDOM%
set CU=%TEMP%\camau_git_cu_%RANDOM%
git clone -q --no-checkout "%URL%" "%MOI%" || goto loi
attrib -h .git
move .git "%CU%" >nul || goto loi
attrib -h "%MOI%\.git"
move "%MOI%\.git" .git >nul || goto tralai
copy /y "%CU%\config" .git\config >nul
attrib +h .git
git reset -q || goto loi

echo === 2. Chan file token ...
findstr /c:"SUA_TOKEN" .gitignore >nul 2>nul && goto token
echo.>>.gitignore
echo SUA_TOKEN*>>.gitignore

:token
if exist SUA_TOKEN.key.txt del SUA_TOKEN.key.txt
if not exist SUA_TOKEN.key type nul > SUA_TOKEN.key
echo === 3. Dan token MOI vao Notepad, bam Ctrl+S roi DONG Notepad.
start /wait notepad SUA_TOKEN.key
findstr /c:"github_pat_" SUA_TOKEN.key >nul || goto thieutoken

echo === 4. Tao du lieu va day len web ...
python build.py || goto loi
git add -A || goto loi
git diff --cached --name-only | findstr /i /c:"SUA_TOKEN" /c:"TAIKHOAN" /c:".key" && goto lotkhoa
git diff --cached --quiet && goto day
git commit -q -m "Cap nhat du lieu" || goto loi
:day
git push || goto loi
echo.
echo DA CAP NHAT XONG
goto het

:saicho
echo Hay chep file nay vao thu muc web-camau roi chay lai.
goto het
:thieuindex
echo File index.html con la ban cu. Chep ban moi vao thu muc roi chay lai.
goto het
:thieutoken
echo Chua co token trong SUA_TOKEN.key. Chay lai file nay va dan token.
goto het
:lotkhoa
echo DUNG LAI: co file bi mat sap bi dua len. Chup man hinh gui lai.
goto het
:tralai
move "%CU%" .git >nul
:loi
echo CO LOI. Chup man hinh nay gui lai.
:het
pause
