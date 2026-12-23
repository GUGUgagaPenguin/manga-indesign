param(
    [Parameter(Mandatory = $true)]
    [string] $JobFile,
    [string] $ProgId = 'InDesign.Application.2026'
)
$ErrorActionPreference = 'Stop'
$jobPath = (Resolve-Path -LiteralPath $JobFile).Path
$job = Get-Content -LiteralPath $jobPath -Raw -Encoding UTF8 | ConvertFrom-Json
if (-not $job.document -or -not $job.mode -or -not $job.outputDir) {
    throw 'Job requires document, mode, and outputDir.'
}
$job.document = (Resolve-Path -LiteralPath $job.document).Path
$job.outputDir = [IO.Path]::GetFullPath($job.outputDir)
$null = New-Item -ItemType Directory -Force -Path $job.outputDir
$jsxPath = Join-Path $PSScriptRoot 'indesign.jsx'
$jobJson = ConvertTo-Json -InputObject $job -Depth 20 -Compress
$pathJson = ConvertTo-Json -InputObject $jsxPath -Compress
$application = New-Object -ComObject $ProgId
$application.DoScript("var mangaJob = $jobJson; $.evalFile(File($pathJson));", 1246973031)
