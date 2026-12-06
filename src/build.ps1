$ErrorActionPreference = 'Stop'
$fx = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319'
Push-Location $PSScriptRoot
try {
    & "$fx\csc.exe" /nologo /target:winexe /platform:x64 /main:Program /out:ChoiceBatchExport.exe `
        /r:System.Drawing.dll `
        /r:System.Windows.Forms.dll `
        /r:System.Core.dll `
        /r:System.Xml.dll `
        /r:System.Xml.Linq.dll `
        /r:System.Web.Extensions.dll `
        /r:System.IO.Compression.dll `
        /r:System.IO.Compression.FileSystem.dll `
        Program.cs Launcher.cs ChoiceBatchExporter.cs ChoiceDataClient.cs ChoiceXlsxWriter.cs ChoiceCsvSummary.cs
    if ($LASTEXITCODE -ne 0) { throw 'C# 编译失败。' }
} finally { Pop-Location }
