[CmdletBinding()]
param([switch]$WithVsto, [switch]$Test, [switch]$Package, [switch]$WithExample, [switch]$WordTest)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest
$here = (Resolve-Path -LiteralPath $PSScriptRoot).ProviderPath
$root = Split-Path $here
$bin = Join-Path $here 'bin'
$preview = Join-Path $bin 'preview'
$dist = Join-Path $root 'dist\win-x64'
$cli = Join-Path $dist 'docx-diff.exe'
$csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (!(Test-Path -LiteralPath $cli)) { throw 'Build the Windows CLI with ./build.sh first.' }
[void][IO.Directory]::CreateDirectory($preview)
$shared = @('Analysis.cs', 'Review.cs', 'Target.cs', 'SeenStore.cs', 'ReviewPane.cs', 'ReviewActions.cs', 'Reading.cs', 'InlineText.cs') |
    ForEach-Object { Join-Path $here $_ }

function Build-ReviewAssembly([string]$kind, [string]$file, [string]$entry, [string[]]$references) {
    $arguments = @('/nologo', '/optimize+', '/langversion:5', '/codepage:65001', '/warn:4',
        "/target:$kind", "/out:$file", '/reference:System.Windows.Forms.dll', '/reference:System.Drawing.dll',
        '/reference:System.Web.Extensions.dll', '/reference:System.Xaml.dll',
        "/lib:$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\WPF",
        '/reference:PresentationCore.dll', '/reference:PresentationFramework.dll', '/reference:WindowsBase.dll',
        '/reference:WindowsFormsIntegration.dll', "/resource:$here\Review.xaml,Review.xaml")
    foreach ($ref in $references) { $arguments += "/reference:$ref" }
    if ($entry -eq 'WordCheck.cs') { $arguments += Join-Path $here 'WordHost.cs' }
    & $csc @arguments @shared (Join-Path $here $entry)
    if ($LASTEXITCODE -ne 0) { throw "Compilation failed for $file" }
    Write-Host "Built $file"
}

Build-ReviewAssembly winexe (Join-Path $preview 'docx-diff-review.exe') 'Preview.cs' @()
foreach ($file in @('docx-diff.exe', 'licenses', 'AGENT.md')) {
    Copy-Item -LiteralPath (Join-Path $dist $file) -Destination $preview -Recurse -Force
}

$examples = @()
if ($WithExample) {
    $samples = Join-Path $preview 'examples'
    [void][IO.Directory]::CreateDirectory($samples)
    foreach ($file in @('基准稿.docx', '建议稿.docx', '结果稿.docx', 'index.html', 'verify.json')) {
        Copy-Item -LiteralPath (Join-Path $root "examples\verify\$file") -Destination $samples -Force
        $examples += Join-Path $samples $file
    }
}

if ($WithVsto -or $WordTest) {
    $refs = foreach ($assembly in @('office', 'Microsoft.Office.Interop.Word', 'Microsoft.Office.Tools',
                                     'Microsoft.Office.Tools.Common', 'Microsoft.VisualStudio.Tools.Applications.Runtime')) {
        $gac = if ($assembly -in 'office', 'Microsoft.Office.Interop.Word') {
            "$env:SystemRoot\assembly\GAC_MSIL"
        } else { "$env:SystemRoot\Microsoft.NET\assembly\GAC_MSIL" }
        $ref = Get-Item -Path "$gac\$assembly\*\$assembly.dll" | Sort-Object FullName -Descending | Select-Object -First 1
        if (!$ref) { throw "Missing Office reference $assembly" }
        $ref.FullName
    }
    Build-ReviewAssembly library (Join-Path $bin 'DocxDiff.WordReview.dll') 'WordHost.cs' $refs
    if ($WordTest) {
        $live = Join-Path $bin 'WordCheck.exe'
        Build-ReviewAssembly exe $live 'WordCheck.cs' $refs
        & $live (Join-Path $preview 'docx-diff.exe')
        if ($LASTEXITCODE -ne 0) { throw 'Word integration checks failed.' }
    }
}

if ($Test) {
    $smoke = Join-Path $bin 'Smoke.exe'
    Build-ReviewAssembly exe $smoke 'Smoke.cs' @('System.IO.Compression.dll', 'System.IO.Compression.FileSystem.dll')
    & $smoke (Join-Path $preview 'docx-diff.exe') (Join-Path $root 'examples\before.docx')
    if ($LASTEXITCODE -ne 0) { throw 'Offline smoke tests failed.' }
}

if ($Package) {
    $zip = Join-Path $root 'dist\docx-diff-review-win-x64.zip'
    $manual = Join-Path $root 'docs\WORD.md'
    Copy-Item -LiteralPath $manual -Destination $preview -Force
    $include = @('docx-diff.exe', 'docx-diff-review.exe', 'licenses', 'AGENT.md', 'WORD.md') |
        ForEach-Object { Join-Path $preview $_ }
    if ($WithExample) {
        $unexpected = Get-ChildItem -LiteralPath $samples -Force | Where-Object { $_.FullName -notin $examples }
        if ($unexpected) { throw 'Only the generated example may be packaged. Check word/bin/preview/examples.' }
        $include += $samples
    }
    Compress-Archive -LiteralPath $include -DestinationPath $zip -Force
    Write-Host "Created $zip"
}
