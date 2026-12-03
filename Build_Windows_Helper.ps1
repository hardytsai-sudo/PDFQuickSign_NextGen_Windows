# 編譯 Windows 原生憑證簽章元件 (signing\PDFQuickSign.CertificateCms.exe)
$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
$Src = Join-Path $Root "signing\CertificateCms.cs"
$Out = Join-Path $Root "signing\PDFQuickSign.CertificateCms.exe"

if ((Test-Path -LiteralPath $Out) -and ((Get-Item -LiteralPath $Out).LastWriteTimeUtc -ge (Get-Item -LiteralPath $Src).LastWriteTimeUtc)) {
    Write-Host "憑證元件已為最新：$Out"
    exit 0
}
$Csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path -LiteralPath $Csc)) {
    throw "找不到 Windows 內建 .NET Framework 4.x 編譯器：$Csc"
}
Write-Host "正在編譯 Windows 憑證簽章元件..."
& $Csc /nologo /target:exe /platform:x64 /optimize+ `
    /r:System.Security.dll /r:System.Core.dll `
    /out:$Out $Src
if ($LASTEXITCODE -ne 0) { throw "CertificateCms.cs 編譯失敗 (exit=$LASTEXITCODE)" }
Write-Host "編譯完成：$Out"
