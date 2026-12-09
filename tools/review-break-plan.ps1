param([Parameter(Mandatory=$true)][string]$InventoryPath,
      [Parameter(Mandatory=$true)][int]$Axis,
      [Parameter(Mandatory=$true)][double]$RequiredReduction,
      [Parameter(Mandatory=$true)][double]$GapInModel)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$api = 'C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
Add-Type -AssemblyName System.Web.Extensions
$files = @(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
Add-Type -Path $files -ReferencedAssemblies @($api, 'System.Core.dll', 'System.Web.Extensions.dll')
$json = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$json.MaxJsonLength = [int]::MaxValue
$geometry = $json.Deserialize([IO.File]::ReadAllText([IO.Path]::GetFullPath($InventoryPath)), [SemanticDrawings.PartGeometry])
$report = [Action[string]] { param($message) [Console]::WriteLine($message) }
$plan = [SemanticDrawings.BreakPlanner]::Find($geometry, $Axis, $RequiredReduction, $GapInModel, $report)
if ($null -eq $plan) {
    throw 'No verified omission plan fits the requested reduction.'
}
$plan | ConvertTo-Json -Depth 8
