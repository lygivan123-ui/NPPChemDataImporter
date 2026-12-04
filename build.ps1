$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.Encoding]::UTF8

$projectRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$distDir = Join-Path $projectRoot "dist"
if (-not (Test-Path $distDir)) {
    New-Item -ItemType Directory -Path $distDir | Out-Null
}

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    throw "未找到 .NET Framework 4.x C# 编译器: $csc"
}

$outExe = Join-Path $distDir "NPPChemDataImporter.exe"
$sources = @(
    (Join-Path $projectRoot "src\Models.cs"),
    (Join-Path $projectRoot "src\ExcelHelper.cs"),
    (Join-Path $projectRoot "src\ImportEngine.cs"),
    (Join-Path $projectRoot "src\MainForm.cs"),
    (Join-Path $projectRoot "src\Program.cs")
)

Write-Host "正在编译 NPPChemDataImporter.exe ..."
& $csc `
    /nologo `
    /target:winexe `
    /optimize+ `
    /platform:anycpu `
    /utf8output `
    /out:$outExe `
    /reference:System.dll `
    /reference:System.Core.dll `
    /reference:System.Drawing.dll `
    /reference:System.Windows.Forms.dll `
    /reference:Microsoft.CSharp.dll `
    $sources

if ($LASTEXITCODE -ne 0) {
    throw "编译失败，退出码: $LASTEXITCODE"
}

$item = Get-Item $outExe
Write-Host ("编译成功! 输出文件: {0} ({1:N1} KB)" -f $item.FullName, ($item.Length / 1KB))
