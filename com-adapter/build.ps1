# Compile l'adaptateur COM avec Roslyn, le compilateur libre du SDK de .NET, sans rien télécharger.
# Usage : powershell -ExecutionPolicy Bypass -File com-adapter\build.ps1 [DOSSIER]
param([string]$Folder = "$PSScriptRoot\..\artifacts\com-adapter")
$ErrorActionPreference = "Stop"

# Chaque ligne donne une version et son dossier : « 11.0.101 [C:\Program Files\dotnet\sdk] ».
$sdk = (dotnet --list-sdks | Select-Object -Last 1) -replace "^(\S+) \[(.*)\]$", '$2\$1'
$framework = "$env:SystemRoot\Microsoft.NET\Framework\v4.0.30319"
$references = "mscorlib", "System", "System.Core", "System.Web.Extensions" | ForEach-Object { "-r:$framework\$_.dll" }

New-Item -ItemType Directory -Force $Folder | Out-Null
# x86 convient à tous les Windows. Un programme compilé pour toutes les architectures s'annonce en 32 bits et
# s'exécute en 64 : Windows, qui l'a lancé, ne le reconnaît alors jamais.
dotnet "$sdk\Roslyn\bincore\csc.dll" -nologo -noconfig -nostdlib -deterministic -warnaserror -langversion:12 `
    -target:winexe -platform:x86 "-out:$Folder\PocWord.exe" $references "$PSScriptRoot\*.cs"
if ($LASTEXITCODE) { exit $LASTEXITCODE }
Copy-Item "$PSScriptRoot\*.cmd" $Folder
