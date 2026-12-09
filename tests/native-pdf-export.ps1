param([Parameter(Mandatory=$true)][string]$PartDrawing,
      [Parameter(Mandatory=$true)][string]$AssemblyDrawing,
      [Parameter(Mandatory=$true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$exporter = Join-Path $project 'export-pdf.vbs'
$cscript = Join-Path $env:WINDIR 'System32\cscript.exe'
$fixture = Join-Path ([IO.Path]::GetTempPath()) ('SemanticPdfNative_' + [Guid]::NewGuid().ToString('N'))
$output = Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) ('case_' + [Guid]::NewGuid().ToString('N'))
try {
    $inputFolder = Join-Path $fixture ('drawings with spaces & ' + [char]0x416)
    New-Item -ItemType Directory -Path (Join-Path $inputFolder 'a'),(Join-Path $inputFolder 'b'),$output -Force | Out-Null
    $partA = Join-Path $inputFolder 'a\drawing.SLDDRW'
    $partB = Join-Path $inputFolder 'b\drawing.SLDDRW'
    $assembly = Join-Path $inputFolder 'mechanism.SLDDRW'
    Copy-Item -LiteralPath $PartDrawing -Destination $partA
    Copy-Item -LiteralPath $PartDrawing -Destination $partB
    Copy-Item -LiteralPath $AssemblyDrawing -Destination $assembly
    $api = 'C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
    Add-Type -Path $api
    $files = @(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
    $files += Join-Path $PSScriptRoot 'NativePdfFixture.cs'
    Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
    $sheets = [NativePdfFixture]::Prepare($partA, $partB, $assembly)
    $hashes = @{}
    foreach ($path in @($PartDrawing,$AssemblyDrawing,$partA,$partB,$assembly)) {
        $hashes[$path] = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    }
    $broken = Join-Path $inputFolder '00_invalid.SLDDRW'
    [IO.File]::WriteAllText($broken, 'This is not a SolidWorks drawing.')
    [IO.File]::WriteAllText((Join-Path $inputFolder '~$locked.SLDDRW'), 'lock fixture')
    & $cscript //nologo $exporter "/input:$inputFolder" "/out:$output" /timeout:60
    if ($LASTEXITCODE -ne 2) {
        throw 'A bad drawing must produce exit code 2 while the remaining drawings are exported.'
    }
    $report = Get-Content -LiteralPath (Join-Path $output 'pdf-export-results.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if (@($report.Jobs | Where-Object Status -eq 'DONE').Count -ne 3 -or @($report.Jobs | Where-Object Status -eq 'FAILED').Count -ne 1) {
        throw 'Expected three exported drawings and one isolated failure.'
    }
    if (@(Get-ChildItem -LiteralPath $output -Filter 'drawing__*.pdf').Count -ne 2) {
        throw 'Duplicate basenames must remain separate in the flat PDF collection.'
    }
    foreach ($path in $hashes.Keys) {
        if ((Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash -ne $hashes[$path]) {
            throw "Source drawing changed during export: $path"
        }
    }
    Remove-Item -LiteralPath $broken
    $replacementPdf = ($report.Jobs | Where-Object Status -eq 'DONE' | Select-Object -First 1).Pdf
    [IO.File]::WriteAllText($replacementPdf, 'Replacement must happen without a switch.')
    & $cscript //nologo $exporter "/input:$inputFolder" "/out:$output" /timeout:60
    if ($LASTEXITCODE -ne 0) {
        throw 'Automatic PDF replacement failed.'
    }
    $report = Get-Content -LiteralPath (Join-Path $output 'pdf-export-results.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if (@($report.Jobs | Where-Object Status -eq 'DONE').Count -ne 3) {
        throw 'A repeated run must export every drawing again.'
    }
    if (-not [SemanticDrawings.PdfExport]::IsPdf($replacementPdf)) {
        throw 'An existing output was not automatically replaced with a PDF.'
    }
    $pages = @($report.Jobs | ForEach-Object { @{ Pdf = $_.Pdf; ExpectedPages = $sheets[$_.Drawing] } })
    @{ Output = $output; Pdfs = $pages } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $output 'native-test-summary.json') -Encoding UTF8
    Write-Output "PASS native PDF export: part, assembly, automatic recursion, duplicate names, isolated failure and automatic replacement. Collection: $output"
} finally {
    $resolved = [IO.Path]::GetFullPath($fixture)
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') + '\'
    if ($resolved.StartsWith($tempRoot,[StringComparison]::OrdinalIgnoreCase) -and [IO.Path]::GetFileName($resolved).StartsWith('SemanticPdfNative_') -and (Test-Path -LiteralPath $resolved)) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
