@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo.
echo ==========================================
echo   SWITCHGEAR - Git sync
echo ==========================================
echo.

git rev-parse --is-inside-work-tree >nul 2>&1
if errorlevel 1 (
    echo ERROR: This BAT file is not inside a Git repository.
    pause
    exit /b 1
)

echo Remote:
git remote get-url origin
if errorlevel 1 goto :error

echo.
echo Branch:
git branch --show-current
echo.

set "STATUS_FILE=%TEMP%\switchgear_status_%RANDOM%.txt"
git status --porcelain > "%STATUS_FILE%"
if errorlevel 1 goto :error

for %%A in ("%STATUS_FILE%") do set "STATUS_SIZE=%%~zA"

if "%STATUS_SIZE%"=="0" goto :no_local_changes

echo Local changes detected:
git status --short
echo.

set "COMMIT_MSG="
set /p "COMMIT_MSG=Enter commit message: "

if not defined COMMIT_MSG (
    echo ERROR: Commit message cannot be empty.
    del "%STATUS_FILE%" >nul 2>&1
    pause
    exit /b 1
)

echo.
echo Staging changes...
git add -A
if errorlevel 1 goto :error

echo.
echo Creating commit...
git commit -m "%COMMIT_MSG%"
if errorlevel 1 goto :error

goto :sync

:no_local_changes
echo No local changes to commit.

:sync
echo.
echo Pulling latest changes with rebase...
git pull --rebase
if errorlevel 1 (
    echo.
    echo Pull/rebase failed. Resolve conflicts before continuing.
    echo After resolving: git add ^<resolved-files^>
    echo Then: git rebase --continue
    echo To cancel instead: git rebase --abort
    goto :error
)

echo.
echo Pushing changes to GitHub...
git push
if errorlevel 1 goto :error

echo.
echo ==========================================
echo   SYNC COMPLETED SUCCESSFULLY
echo ==========================================
git status --short --branch

del "%STATUS_FILE%" >nul 2>&1
pause
exit /b 0

:error
echo.
echo ERROR: A Git operation failed. Review the message above.
if defined STATUS_FILE del "%STATUS_FILE%" >nul 2>&1
pause
exit /b 1