@echo off
chcp 65001 >nul
setlocal
rem ===== ClauseBuddy: удаление панели =====
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
  echo Закройте Word и запустите удаление ещё раз.
  pause
  exit /b 1
)
reg delete "HKCU\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane" /f >nul 2>&1
for %%V in (32 64) do (
  reg delete "HKCU\Software\Classes\CLSID\{D08B3022-3BA9-48BC-9DCE-9D6EA74FC80F}" /f /reg:%%V >nul 2>&1
  reg delete "HKCU\Software\Classes\CLSID\{AAD10F05-4D2A-4331-A36D-14F61B89E10A}" /f /reg:%%V >nul 2>&1
  reg delete "HKCU\Software\Classes\ClauseBuddy.Pane" /f /reg:%%V >nul 2>&1
  reg delete "HKCU\Software\Classes\ClauseBuddy.PaneControl" /f /reg:%%V >nul 2>&1
)
rd /s /q "%LOCALAPPDATA%\ClauseBuddy\pane" >nul 2>&1
echo Панель ClauseBuddy удалена. Окна поиска и просмотра снова будут открываться как раньше.
pause
