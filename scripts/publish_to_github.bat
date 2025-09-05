@echo off
setlocal

set REPO_NAME=%1
if "%REPO_NAME%"=="" (
  echo Usage: scripts\publish_to_github.bat ^<repo_name^>
  exit /b 1
)

if "%GITHUB_USER%"=="" (
  echo Please set GITHUB_USER environment variable.
  exit /b 1
)
if "%GITHUB_TOKEN%"=="" (
  echo Please set GITHUB_TOKEN environment variable.
  exit /b 1
)

cd /d %~dp0\..

rem Create repo via GitHub API (if not exists)
curl -u %GITHUB_USER%:%GITHUB_TOKEN% -H "Accept: application/vnd.github+json" ^
  -d "{\"name\":\"%REPO_NAME%\",\"private\":false}" ^
  https://api.github.com/user/repos > NUL 2>&1

git init
git add .
git commit -m "Add INN parser (Playwright + Excel)" 2>NUL
git branch -M main
git remote remove origin 2>NUL
git remote add origin https://%GITHUB_USER%:%GITHUB_TOKEN%@github.com/%GITHUB_USER%/%REPO_NAME%.git
git push -u origin main

echo Pushed to: https://github.com/%GITHUB_USER%/%REPO_NAME%
endlocal
