$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$f="$env:windir\Microsoft.NET\Framework64\v4.0.30319"
$refs=Get-ChildItem "$env:windir\System32\WinMetadata\*.winmd" | ForEach-Object {"/r:"+$_.FullName}
Copy-Item dist\Fileloom.exe build\Fileloom.exe -Force
& "$f\csc.exe" /nologo /r:System.Runtime.dll /r:System.Runtime.WindowsRuntime.dll /r:System.Runtime.InteropServices.WindowsRuntime.dll /r:dist\Fileloom.exe /out:build\Video.exe @refs tests\Video.cs
if($LASTEXITCODE){throw "Could not compile video test."}
& .\build\Video.exe
if($LASTEXITCODE){throw "Video conversion failed."}
