@echo off
setlocal
set "SOL_DIR=%~dp0"
set "PS1=%SOL_DIR%DbBackup_Restore_And_UpdateConfig.ps1"
set "IsServer=1"
set "IsForRegression=0"
set "Quadrant=S2"

if /I "%IsServer%"=="1" (
  set "SqlUser=regrunuser"
  set "SqlPassword=Odessa@123"
) else (
  set "SqlUser=sa"
  set "SqlPassword=password-1"
)

if /I "%IsForRegression%"=="1" (
  set "BackupShare=\\lwprodapp-011\ParallelExecution\Optimization\DailyBackups\defect_development\defect_development2909294905\CleanDBwithPreReq"
) else (
  set "BackupShare=\\lwproddb-002\DB_Backups\Sarath"
)

echo [INFO] SOL_DIR        = "%SOL_DIR%"
echo [INFO] PS1            = "%PS1%"
echo [INFO] IsServer       = "%IsServer%"
echo [INFO] IsForRegression= "%IsForRegression%"
echo [INFO] Quadrant       = "%Quadrant%"
echo [INFO] SqlUser        = "%SqlUser%"
echo [INFO] BackupShare    = "%BackupShare%"

if not exist "%PS1%" (
  echo [ERROR] Missing script: "%PS1%"
  dir "%SOL_DIR%"
  pause
  exit /b 1
)

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%PS1%" ^
  -BackupFromServer "LWPRODDB-012" ^
  -BackupFromDBName "defect_development_Oct25PI" ^
  -BackupToServer "HVDI-009\SQL2022" ^
  -BackupToDBName "defect_development_Oct25PI" ^
  -BackupShare "%BackupShare%" ^
  -IsServer %IsServer% ^
  -IsForRegression %IsForRegression% ^
  -Quadrant "%Quadrant%" ^
  -SourceUseSqlAuth ^
  -SourceUser "%SqlUser%" ^
  -SourcePassword "%SqlPassword%"

if errorlevel 1 (
  echo [ERROR] Script failed with exit code %errorlevel%
  pause
)

endlocal
