param(
    [string]$SamplesFolder = (Join-Path $PSScriptRoot '..\..\outputs\choice_2018\江西')
)
$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    & (Join-Path $PSScriptRoot 'build.ps1')
    & 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe' /nologo /out:OfflineChecks.exe /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll OfflineRows.cs
    if ($LASTEXITCODE -ne 0) { throw '离线检查程序编译失败。' }
    & '.\OfflineChecks.exe' $SamplesFolder
    if ($LASTEXITCODE -ne 0) { throw '离线回归验证失败。' }
} finally { Pop-Location }
