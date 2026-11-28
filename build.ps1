$ErrorActionPreference = 'Stop'
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
if (!(Test-Path -LiteralPath $framework)) { $framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319' }
$vendor = Join-Path $PSScriptRoot 'vendor'
$outDir = Join-Path $PSScriptRoot '安装包'
$null = New-Item -ItemType Directory -Force -Path $outDir
$argsList = @('/nologo','/target:library','/platform:anycpu','/optimize+','/codepage:65001',
    "/out:$(Join-Path $outDir 'MuJian.PowerPoint.dll')",
    '/r:System.Windows.Forms.dll','/r:System.Drawing.dll','/r:Microsoft.CSharp.dll',
    '/r:System.Web.Extensions.dll','/r:System.IO.Compression.dll')
foreach ($lib in @('UIAutomationClient.dll','UIAutomationTypes.dll','WindowsBase.dll')) {
    $argsList += '/r:' + (Join-Path $framework ('WPF\' + $lib))
}
foreach ($lib in @('Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll')) {
    $argsList += '/r:' + (Join-Path $vendor $lib)
}
$cs = (Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs').FullName
& (Join-Path $framework 'csc.exe') @argsList @cs
if ($LASTEXITCODE -ne 0) { throw "编译失败。退出码 $LASTEXITCODE" }
foreach ($file in @('Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll','WebView2-LICENSE.txt','WebView2-NOTICE.txt')) {
    Copy-Item -LiteralPath (Join-Path $vendor $file) -Destination $outDir -Force
}
foreach ($platform in @('x86','x64')) {
    $native = New-Item -ItemType Directory -Force -Path (Join-Path $outDir $platform)
    Copy-Item -LiteralPath (Join-Path $vendor "$platform\WebView2Loader.dll") -Destination $native.FullName -Force
}
foreach ($file in @('install.cmd','uninstall.cmd','使用说明.txt')) {
    $from = Join-Path $PSScriptRoot $file
    if (Test-Path -LiteralPath $from) { Copy-Item -LiteralPath $from -Destination $outDir -Force }
}
$example = New-Item -ItemType Directory -Force -Path (Join-Path $outDir '试播')
foreach ($file in @('点链接试播.pptx','互动示例.html','哔哩哔哩网页试播.pptx')) {
    Copy-Item -LiteralPath (Join-Path (Join-Path $PSScriptRoot '试播') $file) -Destination $example.FullName -Force
}
Get-Item -LiteralPath (Join-Path $outDir 'MuJian.PowerPoint.dll') | Select-Object FullName, Length
