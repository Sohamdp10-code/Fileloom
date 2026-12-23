$ErrorActionPreference='Stop'
Set-Location $PSScriptRoot
$f="$env:windir\Microsoft.NET\Framework64\v4.0.30319"
$refs=Get-ChildItem "$env:windir\System32\WinMetadata\*.winmd" | ForEach-Object {"/r:"+$_.FullName}
$refs+=('System.Runtime','System.Runtime.WindowsRuntime','System.Runtime.InteropServices.WindowsRuntime','System.Web.Extensions','System.Xml.Linq','System.IO.Compression','System.IO.Compression.FileSystem','System.Xaml','System.Drawing','System.Windows.Forms','Microsoft.CSharp','WPF\PresentationFramework','WPF\PresentationCore','WPF\WindowsBase') | ForEach-Object {"/r:$f\$_.dll"}
New-Item -ItemType Directory -Force build,dist | Out-Null
& "$f\csc.exe" /nologo /r:System.Drawing.dll /out:build\Icon.exe tools\Icon.cs
if($LASTEXITCODE){throw 'Icon compilation error'}
& .\build\Icon.exe
if($LASTEXITCODE){throw 'Icon error'}
& "$f\csc.exe" /nologo /codepage:65001 /target:winexe /platform:x64 /optimize+ /win32icon:build\Fileloom.ico /out:dist\Fileloom.exe /resource:src\Main.xaml,Main.xaml @refs src\*.cs
if($LASTEXITCODE){throw 'Build failed'}
Write-Host "Built $PSScriptRoot\dist\Fileloom.exe"

