[CmdletBinding()]
param([switch]$WithVsto, [switch]$Test, [switch]$Package, [switch]$WithExample, [switch]$WordTest,
      [switch]$Addin, [switch]$AddinTest)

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
$shared = @('Analysis.cs', 'Review.cs', 'Target.cs', 'SeenStore.cs', 'ReviewPane.cs', 'ReviewActions.cs', 'Reading.cs', 'InlineText.cs',
    'History.cs', 'Timeline.cs', 'Suggestions.cs', 'ProposalFile.cs') |
    ForEach-Object { Join-Path $here $_ }

function Build-ReviewAssembly([string]$kind, [string]$file, [string]$entry, [string[]]$references) {
    $arguments = @('/nologo', '/optimize+', '/langversion:5', '/codepage:65001', '/warn:4',
        "/target:$kind", "/out:$file", '/reference:System.Windows.Forms.dll', '/reference:System.Drawing.dll',
        '/reference:System.Web.Extensions.dll', '/reference:System.Xaml.dll', '/reference:System.Xml.Linq.dll',
        '/reference:System.IO.Compression.dll', '/reference:System.IO.Compression.FileSystem.dll',
        "/lib:$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\WPF",
        '/reference:PresentationCore.dll', '/reference:PresentationFramework.dll', '/reference:WindowsBase.dll',
        '/reference:WindowsFormsIntegration.dll', "/resource:$here\Review.xaml,Review.xaml",
        "/resource:$here\Timeline.xaml,Timeline.xaml", "/resource:$here\Suggestions.xaml,Suggestions.xaml")
    foreach ($ref in $references) { $arguments += "/reference:$ref" }
    if ($entry -eq 'WordCheck.cs') { $arguments += Join-Path $here 'WordHost.cs' }
    if ($entry -ne 'Preview.cs') { $arguments += Join-Path $here 'NativeProof.cs' }
    if ($entry -in 'WordCheck.cs','WordHost.cs','addin\Connect.cs') {
        foreach ($source in @('WordWindow.cs', 'WordWork.cs', 'NativePane.cs')) { $arguments += Join-Path $here $source }
        $arguments += "/resource:$here\Native.xaml,Native.xaml"
    }
    if ($entry -eq 'addin\Connect.cs') { $arguments += Join-Path $here 'addin\Identity.cs' }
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
    foreach ($file in @('基准稿.docx', '建议稿.docx', '结果稿.docx', 'index.html', 'verify.json', '建议.json', '保护清单.json')) {
        Copy-Item -LiteralPath (Join-Path $root "examples\verify\$file") -Destination $samples -Force
        $examples += Join-Path $samples $file
    }
}

function Find-OfficeReference([string]$assembly) {
    # Build agents can have Visual Studio's Office reference assemblies without Word.
    $paths = @(
        "$env:SystemRoot\assembly\GAC_MSIL\$assembly\*\$assembly.dll"
        "$env:SystemRoot\assembly\GAC\$assembly\*\$assembly.dll"
        "$env:SystemRoot\Microsoft.NET\assembly\GAC_MSIL\$assembly\*\$assembly.dll"
    )
    foreach ($base in @("${env:ProgramFiles(x86)}", $env:ProgramFiles)) {
        $vs = "$base\Microsoft Visual Studio"
        $paths += "$vs\Shared\Visual Studio Tools for Office\PIA\Office15\$assembly.dll"
        $paths += "$vs\2022\*\Common7\IDE\PublicAssemblies\$assembly.dll"
    }
    foreach ($path in $paths) {
        $ref = Get-Item -Path $path -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | Select-Object -First 1
        if ($ref) { return $ref.FullName }
    }
    throw "Missing Office reference $assembly. Install the Visual Studio Office development tools."
}

if ($WithVsto -or $WordTest -or $Addin -or $AddinTest) {
    $assemblies = @('office', 'Microsoft.Office.Interop.Word')
    if ($WithVsto -or $WordTest) {
        $assemblies += @('Microsoft.Office.Tools', 'Microsoft.Office.Tools.Common', 'Microsoft.VisualStudio.Tools.Applications.Runtime')
    }
    $refs = foreach ($assembly in $assemblies) { Find-OfficeReference $assembly }
}

if ($WithVsto -or $WordTest) {
    Build-ReviewAssembly library (Join-Path $bin 'DocxDiff.WordReview.dll') 'WordHost.cs' $refs
    if ($WordTest) {
        $live = Join-Path $bin 'WordCheck.exe'
        Build-ReviewAssembly exe $live 'WordCheck.cs' $refs
        & $live (Join-Path $preview 'docx-diff.exe')
        if ($LASTEXITCODE -ne 0) { throw 'Word integration checks failed.' }
    }
}

if ($Addin -or $AddinTest) {
    $plugin = Join-Path $bin 'addin'
    [void][IO.Directory]::CreateDirectory($plugin)
    $pia = @($refs[0], $refs[1], (Find-OfficeReference 'Extensibility'))
    Build-ReviewAssembly library (Join-Path $plugin 'DocxDiff.Addin.dll') 'addin\Connect.cs' $pia
    $registration = @('/nologo','/langversion:5','/optimize+','/platform:x64','/codepage:65001',
        "$here\addin\Identity.cs","$here\addin\Registration.cs")
    & $csc /target:winexe "/out:$plugin\docx-diff-setup.exe" /reference:System.Windows.Forms.dll @registration "$here\addin\Setup.cs"
    if ($LASTEXITCODE -ne 0) { throw 'Cannot build setup.' }
    foreach ($file in @('docx-diff.exe', 'licenses', 'AGENT.md')) {
        Copy-Item -LiteralPath (Join-Path $dist $file) -Destination $plugin -Recurse -Force
    }
    if ($AddinTest) {
        & $csc /target:exe "/out:$plugin\Integration.exe" "/reference:$($pia[0])" "/reference:$($pia[1])" /reference:Microsoft.CSharp.dll @registration "$here\addin\Integration.cs"
        if ($LASTEXITCODE -ne 0) { throw 'Cannot build add-in test.' }
        & "$plugin\Integration.exe"
        if ($LASTEXITCODE -ne 0) { throw 'Add-in integration checks failed.' }
    }
    if ($Package) {
        $addinZip = Join-Path $root 'dist\docx-diff-addin-win-x64.zip'
        Copy-Item -LiteralPath "$root\docs\ADDIN.md", "$root\docs\WORD.md" -Destination $plugin -Force
        $payload = @('DocxDiff.Addin.dll', 'docx-diff-setup.exe', 'docx-diff.exe', 'ADDIN.md', 'WORD.md', 'AGENT.md', 'licenses') |
            ForEach-Object { Join-Path $plugin $_ }
        Compress-Archive -LiteralPath $payload -DestinationPath $addinZip -Force
        Write-Host "Created $addinZip"
    }
}

if ($Test) {
    $smoke = Join-Path $bin 'Smoke.exe'
    Build-ReviewAssembly exe $smoke 'Smoke.cs' @()
    & $smoke (Join-Path $preview 'docx-diff.exe') (Join-Path $root 'examples\before.docx')
    if ($LASTEXITCODE -ne 0) { throw 'Offline smoke tests failed.' }
}

if ($Package) {
    $zip = Join-Path $root 'dist\docx-diff-review-win-x64.zip'
    $manual = Join-Path $root 'docs\WORD.md'
    Copy-Item -LiteralPath $manual, "$root\docs\ADDIN.md" -Destination $preview -Force
    $include = @('docx-diff.exe', 'docx-diff-review.exe', 'licenses', 'AGENT.md', 'WORD.md', 'ADDIN.md') |
        ForEach-Object { Join-Path $preview $_ }
    if ($WithExample) {
        $unexpected = Get-ChildItem -LiteralPath $samples -Force | Where-Object { $_.FullName -notin $examples }
        if ($unexpected) { throw 'Only the generated example may be packaged. Check word/bin/preview/examples.' }
        $include += $samples
    }
    Compress-Archive -LiteralPath $include -DestinationPath $zip -Force
    Write-Host "Created $zip"
}
