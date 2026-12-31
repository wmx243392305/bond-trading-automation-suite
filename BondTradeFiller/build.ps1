$ErrorActionPreference = 'Stop'
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$outExe = Join-Path $dir '债券交易与委外汇总工具.exe'

$args = @(
    '/nologo',
    '/target:winexe',
    '/optimize+',
    '/platform:anycpu',
    '/utf8output',
    '/r:System.dll',
    '/r:System.Core.dll',
    '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll',
    '/r:System.Xml.dll',
    '/r:System.IO.Compression.dll',
    '/r:System.IO.Compression.FileSystem.dll',
    '/r:System.Web.Extensions.dll',
    '/r:Microsoft.CSharp.dll',
    "/out:$outExe",
    (Join-Path $dir 'Models.cs'),
    (Join-Path $dir 'UiTheme.cs'),
    (Join-Path $dir 'CounterpartyLookup.cs'),
    (Join-Path $dir 'TradeParser.cs'),
    (Join-Path $dir 'ElementSheetParser.cs'),
    (Join-Path $dir 'ExcelService.cs'),
    (Join-Path $dir 'RiriyingRules.cs'),
    (Join-Path $dir 'RiriyingExporter.cs'),
    (Join-Path $dir 'SummaryMatcher.cs'),
    (Join-Path $dir 'SummaryMatchForm.cs'),
    (Join-Path $dir 'RulesEditorForm.cs'),
    (Join-Path $dir 'MainForm.cs'),
    (Join-Path $dir 'Program.cs')
)

& $csc @args
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$fi = Get-Item $outExe
Write-Host "Build succeeded: $($fi.FullName) ($([math]::Round($fi.Length / 1KB, 1)) KB)"
