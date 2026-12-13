@echo off
chcp 65001 >nul
echo ============================================
echo  COT AI Board - first push to GitHub
echo ============================================
echo.
echo 1) Open https://github.com/new
echo 2) Repository name: cot-board-cloud
echo 3) Choose Public, do NOT add README/license
echo 4) Click Create repository, copy its https URL
echo.
set /p REPO= Paste repo URL (https://github.com/...git) : 
if "%REPO%"=="" goto :nodata
echo.

git init
git add .
git commit -m "init: COT AI cloud board"
git branch -M main
git remote remove origin 2>nul
git remote add origin "%REPO%"
git push -u origin main
if errorlevel 1 goto :fail

echo.
echo ============================================
echo  DONE. Next: in the repo page go to
echo  Settings - Pages - Source: GitHub Actions
echo  then Actions tab - daily-prices - Run workflow
echo ============================================
pause
exit /b 0

:nodata
echo No URL entered, nothing done.
pause
exit /b 1

:fail
echo.
echo Push failed. Check the URL and that you are logged in to GitHub.
pause
exit /b 1
