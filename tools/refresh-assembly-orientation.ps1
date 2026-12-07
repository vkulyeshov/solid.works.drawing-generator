param([string]$OutputDirectory,[switch]$CompileOnly)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'RefreshAssemblyOrientation.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
if ($CompileOnly) {
    Write-Output 'Compiled the common assembly-orientation refresher.'
    exit 0
}
[SemanticDrawings.Runner]::CodeFingerprint=[SemanticDrawings.RuntimeEntry]::ComputeFingerprint($project)
exit [SemanticDrawings.RefreshAssemblyOrientation]::Run([IO.Path]::GetFullPath($OutputDirectory))
