@echo off
REM Auto-push for the Cash Till dashboard. Runs every 30 min; does nothing when there's nothing new.
cd /d "%~dp0"
set "GIT=git"
where git >nul 2>nul
if errorlevel 1 (
  for /d %%D in ("%LOCALAPPDATA%\GitHubDesktop\app-*") do set "GIT=%%D\resources\app\git\cmd\git.exe"
)

REM Wait up to 10 min for internet (PC just woke up)
set /a TRY=0
:waitnet
"%GIT%" ls-remote origin HEAD >nul 2>nul
if not errorlevel 1 goto online
set /a TRY+=1
if %TRY% GEQ 10 (echo ==== %date% %time% ==== No internet, will retry next run.>> auto_push.log & exit /b 0)
timeout /t 60 /nobreak >nul
goto waitnet

:online
"%GIT%" pull --rebase --autostash origin main >nul 2>&1
"%GIT%" add data config >nul 2>&1
"%GIT%" diff --cached --quiet
if errorlevel 1 (
  echo ==== %date% %time% ====>> auto_push.log
  "%GIT%" commit -m "Daily data %date%" >> auto_push.log 2>&1
)

REM Push if anything is waiting (new commit, or an earlier push that failed)
set "AHEAD=0"
for /f %%N in ('call "%GIT%" rev-list --count origin/main..HEAD') do set "AHEAD=%%N"
if "%AHEAD%"=="0" exit /b 0
echo ==== %date% %time% pushing %AHEAD% commit(s) ====>> auto_push.log
"%GIT%" push origin main >> auto_push.log 2>&1
if errorlevel 1 (echo PUSH FAILED - will retry next run.>> auto_push.log & exit /b 1)
echo Pushed.>> auto_push.log
