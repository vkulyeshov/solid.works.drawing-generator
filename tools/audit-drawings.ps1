param([string]$OutputDirectory,[switch]$CompileOnly,[string]$ReviewPdfDirectory = '',[string]$Filter = '')
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'DrawingAudit.cs'
$files+=Join-Path $PSScriptRoot 'ManufacturingDrawingAudit.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
if($CompileOnly) {
    Write-Output 'Compiled native drawing audit. SolidWorks was not started.'
    exit 0
}
if([string]::IsNullOrWhiteSpace($OutputDirectory)) {
    throw 'OutputDirectory is required.'
}
$review = ''
if ($ReviewPdfDirectory -ne '') {
    $review = [IO.Path]::GetFullPath($ReviewPdfDirectory)
}
exit [SemanticDrawings.DrawingAudit]::Run([IO.Path]::GetFullPath($OutputDirectory), $review, $Filter)
