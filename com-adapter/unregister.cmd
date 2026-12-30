@echo off
rem Retire les deux clés ajoutées par register.cmd, et leurs sous-clés.
rem Retire d'abord celle de register-as-word.cmd : sans les deux autres, le nom de Word ne mènerait plus à rien.
rem Si ce nom mène à un autre programme, sa clé reste telle quelle.
setlocal
set classes=HKCU\Software\Classes
set class={1762140F-8029-4FD8-AB7F-DADEFFE8C068}
reg query "%classes%\Word.Application\CLSID" /ve 2>nul | findstr /i /l /c:"%class%" >nul && (
  reg delete "%classes%\Word.Application" /f
)
reg delete "%classes%\Comutator.Application" /f
reg delete "%classes%\CLSID\%class%" /f
