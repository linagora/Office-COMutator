@echo off
rem Retire les deux clés ajoutées par register.cmd, et leurs sous-clés.
setlocal
set classes=HKCU\Software\Classes
reg delete "%classes%\PocWord.Application" /f
reg delete "%classes%\CLSID\{1762140F-8029-4FD8-AB7F-DADEFFE8C068}" /f
