param([string]$OfficeFormat)
$ErrorActionPreference="Stop"
Set-Location $PSScriptRoot
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /codepage:65001 /out:build\Smoke.exe /r:dist\Fileloom.exe /r:System.Xml.Linq.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll tests\Smoke.cs
if($LASTEXITCODE){throw "Could not compile tests."}
Copy-Item dist\Fileloom.exe build\Fileloom.exe -Force
& .\build\Smoke.exe $OfficeFormat
if($LASTEXITCODE){throw "Test failed."}

