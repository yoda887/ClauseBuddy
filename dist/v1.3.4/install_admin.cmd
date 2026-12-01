@echo off
chcp 65001 >nul
setlocal
rem ===== ClauseBuddy Pane: установка на компьютер (для всех пользователей). Запускать от имени администратора. =====
net session >nul 2>&1
if errorlevel 1 (
  echo Запустите этот файл от имени администратора ^(правый щелчок - "Запуск от имени администратора"^).
  pause
  exit /b 1
)
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
  echo Закройте Word у всех пользователей этого компьютера и запустите установку ещё раз.
  pause
  exit /b 1
)
set "SRC=%~dp0"
set "DEST=%ProgramFiles%\ClauseBuddy"
set "FW64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319"
set "FW32=%WINDIR%\Microsoft.NET\Framework\v4.0.30319"
if not exist "%FW32%\RegAsm.exe" (
  echo Не найден .NET Framework 4.x. Установите .NET Framework 4.8.
  pause
  exit /b 1
)
if not exist "%DEST%" mkdir "%DEST%"

rem Готовая сборка из пакета; если её нет - собрать из исходника
if exist "%SRC%ClauseBuddyPane.dll" (
  copy /Y "%SRC%ClauseBuddyPane.dll" "%DEST%\ClauseBuddyPane.dll" >nul
) else (
  "%FW32%\csc.exe" /nologo /codepage:65001 /target:library /optimize+ /out:"%DEST%\ClauseBuddyPane.dll" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll "%SRC%ClauseBuddyPane.cs"
)
if not exist "%DEST%\ClauseBuddyPane.dll" goto fail
copy /Y "%SRC%ClauseBuddyPane.cs" "%DEST%\" >nul

echo [1/3] Регистрация COM-компонентов (64 и 32 бита) ...
if exist "%FW64%\RegAsm.exe" "%FW64%\RegAsm.exe" /nologo /codebase "%DEST%\ClauseBuddyPane.dll" >nul
if errorlevel 1 goto fail
"%FW32%\RegAsm.exe" /nologo /codebase "%DEST%\ClauseBuddyPane.dll" >nul
if errorlevel 1 goto fail

echo [2/3] Подключение надстройки к Word для всех пользователей ...
for %%V in (32 64) do (
  reg add "HKLM\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane" /v FriendlyName /t REG_SZ /d "ClauseBuddy Pane" /f /reg:%%V >nul
  reg add "HKLM\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane" /v Description /t REG_SZ /d "ClauseBuddy: panel on the right side of Word" /f /reg:%%V >nul
  reg add "HKLM\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane" /v LoadBehavior /t REG_DWORD /d 3 /f /reg:%%V >nul
)

echo [3/3] Режим IE11 для страниц ClauseBuddy в Word ...
for %%V in (32 64) do (
  reg add "HKLM\SOFTWARE\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION" /v WINWORD.EXE /t REG_DWORD /d 11001 /f /reg:%%V >nul
)

echo.
echo Готово. ClauseBuddy Pane установлена в "%DEST%".
pause
exit /b 0

:fail
echo.
echo Ошибка установки (см. сообщения выше).
pause
exit /b 1
