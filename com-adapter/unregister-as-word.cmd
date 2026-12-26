@echo off
rem Retire le nom de Word donné par register-as-word.cmd : le vrai Word y répond de nouveau.
rem Une clé qui mène à un autre programme reste telle quelle.
setlocal
set name=HKCU\Software\Classes\Word.Application
reg query "%name%" >nul 2>&1 || exit /b 0
reg query "%name%\CLSID" /ve 2>nul | findstr /i /l /c:"{1762140F-8029-4FD8-AB7F-DADEFFE8C068}" >nul || (
  >&2 echo %name% ne donne pas l'adaptateur COM : cette commande n'y touche pas.
  exit /b 1
)
reg delete "%name%" /f
