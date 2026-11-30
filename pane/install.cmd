@echo off
chcp 65001 >nul
setlocal
rem ===== ClauseBuddy: установка панели в Word (для текущего пользователя, без прав администратора) =====
set "SRC=%~dp0"
set "DEST=%LOCALAPPDATA%\ClauseBuddy\pane"

tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
  echo Закройте Word и запустите установку ещё раз.
  pause
  exit /b 1
)

set "FW=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319"
if not exist "%FW%\csc.exe" set "FW=%WINDIR%\Microsoft.NET\Framework\v4.0.30319"
if not exist "%FW%\csc.exe" (
  echo Не найден .NET Framework 4 ^(csc.exe^). Установите .NET Framework 4.8.
  pause
  exit /b 1
)

if not exist "%DEST%" mkdir "%DEST%"

echo [1/4] Сборка ClauseBuddyPane.dll ...
"%FW%\csc.exe" /nologo /codepage:65001 /target:library /optimize+ /out:"%DEST%\ClauseBuddyPane.dll" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll "%SRC%ClauseBuddyPane.cs"
if errorlevel 1 goto fail

echo [2/4] Регистрация COM-компонентов ...
"%FW%\RegAsm.exe" /nologo /codebase "%DEST%\ClauseBuddyPane.dll" /regfile:"%DEST%\pane_machine.reg" >nul
if errorlevel 1 goto fail
powershell -NoProfile -ExecutionPolicy Bypass -Command "$t = Get-Content -Raw -LiteralPath '%DEST%\pane_machine.reg'; $t = $t -replace 'HKEY_CLASSES_ROOT', 'HKEY_CURRENT_USER\Software\Classes'; Set-Content -LiteralPath '%DEST%\pane_user.reg' -Value $t -Encoding Unicode"
if errorlevel 1 goto fail
reg import "%DEST%\pane_user.reg" /reg:64 >nul 2>&1
reg import "%DEST%\pane_user.reg" /reg:32 >nul 2>&1

echo [3/4] Подключение надстройки к Word ...
set "KEY=HKCU\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane"
reg add "%KEY%" /v FriendlyName /t REG_SZ /d "ClauseBuddy Pane" /f >nul
reg add "%KEY%" /v Description /t REG_SZ /d "ClauseBuddy: panel on the right side of Word" /f >nul
reg add "%KEY%" /v LoadBehavior /t REG_DWORD /d 3 /f >nul
if errorlevel 1 goto fail

echo [4/4] Режим IE11 для страниц ClauseBuddy ...
reg add "HKCU\Software\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION" /v WINWORD.EXE /t REG_DWORD /d 11001 /f >nul

echo.
echo Готово. Запустите Word: окна поиска и просмотра ClauseBuddy будут открываться панелью справа.
pause
exit /b 0

:fail
echo.
echo Ошибка установки (см. сообщения выше).
pause
exit /b 1
