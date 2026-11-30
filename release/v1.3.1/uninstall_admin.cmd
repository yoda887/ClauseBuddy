@echo off
chcp 65001 >nul
setlocal
rem ===== ClauseBuddy Pane: удаление с компьютера. Запускать от имени администратора. =====
net session >nul 2>&1
if errorlevel 1 (
  echo Запустите этот файл от имени администратора.
  pause
  exit /b 1
)
set "DEST=%ProgramFiles%\ClauseBuddy"
set "FW64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319"
set "FW32=%WINDIR%\Microsoft.NET\Framework\v4.0.30319"
if exist "%DEST%\ClauseBuddyPane.dll" (
  if exist "%FW64%\RegAsm.exe" "%FW64%\RegAsm.exe" /nologo /unregister "%DEST%\ClauseBuddyPane.dll" >nul 2>&1
  "%FW32%\RegAsm.exe" /nologo /unregister "%DEST%\ClauseBuddyPane.dll" >nul 2>&1
)
for %%V in (32 64) do (
  reg delete "HKLM\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane" /f /reg:%%V >nul 2>&1
)
rd /s /q "%DEST%" >nul 2>&1
echo ClauseBuddy Pane удалена.
pause
