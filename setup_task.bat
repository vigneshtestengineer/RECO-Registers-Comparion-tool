@echo off
:: =============================================================
:: CONFIGURATION — edit times here if needed
:: =============================================================
set START_TIME=08:00
set STOP_TIME=21:00
:: =============================================================

set APP_PATH=D:\app.exe
set TASK_START=RECO Registers - Start App
set TASK_STOP=RECO Registers - Stop App
set TASK_BOOT=RECO Registers - Start on Boot

echo.
echo Creating BOOT task  (%TASK_BOOT%)  on every login...
schtasks /Create /TN "%TASK_BOOT%" /TR "%APP_PATH%" /SC ONLOGON /RU "%USERDOMAIN%\%USERNAME%" /DELAY 0000:30 /RL HIGHEST /F

echo.
echo Creating START task  (%TASK_START%)  at %START_TIME% daily...
schtasks /Create /TN "%TASK_START%" /TR "%APP_PATH%" /SC DAILY /ST %START_TIME% /RU "%USERDOMAIN%\%USERNAME%" /RL HIGHEST /F

echo.
echo Creating STOP task  (%TASK_STOP%)  at %STOP_TIME% daily...
schtasks /Create /TN "%TASK_STOP%" /TR "%windir%\System32\taskkill.exe /F /IM app.exe" /SC DAILY /ST %STOP_TIME% /RU "%USERDOMAIN%\%USERNAME%" /RL HIGHEST /F

echo.
if %ERRORLEVEL% == 0 (
    echo  All tasks registered successfully!
    echo  - app.exe auto-starts 30 seconds after every login
    echo  - app.exe starts daily at %START_TIME%
    echo  - app.exe stops  daily at %STOP_TIME%
) else (
    echo  Failed. Right-click this file and Run as Administrator.
)
echo.
pause