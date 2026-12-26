@echo off
rem Donne aussi à l'adaptateur COM le nom de Word, pour le compte qui lance cette commande.
rem Tous les programmes de ce compte qui demandent Word par son nom le reçoivent alors, jusqu'à unregister-as-word.cmd.
rem Les messages sont sans accents, que la console de Windows afficherait mal.
setlocal
set classes=HKCU\Software\Classes
set class={1762140F-8029-4FD8-AB7F-DADEFFE8C068}
reg query "%classes%\CLSID\%class%\LocalServer32" >nul 2>&1 || (
  >&2 echo L'adaptateur COM n'est pas inscrit pour ce compte. Lancer d'abord register.cmd.
  exit /b 1
)
reg query "%classes%\Word.Application" >nul 2>&1 && (
  >&2 echo %classes%\Word.Application existe : le nom de Word est pris pour ce compte.
  exit /b 1
)
reg add "%classes%\Word.Application\CLSID" /ve /d "%class%" /f
