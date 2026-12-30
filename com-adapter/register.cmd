@echo off
rem Inscrit PocWord.exe, placé dans le même dossier, pour le compte qui lance cette commande.
rem Elle ajoute deux clés et leurs sous-clés, aucune d'Office. unregister.cmd les retire.
setlocal
set classes=HKCU\Software\Classes
set class={1762140F-8029-4FD8-AB7F-DADEFFE8C068}
reg add "%classes%\Comutator.Application\CLSID" /ve /d "%class%" /f || exit /b 1
reg add "%classes%\CLSID\%class%\LocalServer32" /ve /d "\"%~dp0PocWord.exe\"" /f
