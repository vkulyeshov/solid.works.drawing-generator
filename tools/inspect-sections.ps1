param(
    [Parameter(Mandatory=$true)][string[]]$InputDrawings,
    [Parameter(Mandatory=$true)][string]$OutputReport,
    [switch]$ProbeStyles
)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$api = 'C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$sources = @((Join-Path $project 'modules\NativeHost.cs'), (Join-Path $project 'modules\SwApi.cs'), (Join-Path $PSScriptRoot 'SectionInspection.cs'))
Add-Type -Path $sources -ReferencedAssemblies @($api, 'System.Core.dll', 'System.Web.Extensions.dll')
$report = [IO.Path]::GetFullPath($OutputReport)
[void][IO.Directory]::CreateDirectory((Split-Path $report -Parent))
[SemanticDrawings.SectionInspection]::Run($InputDrawings, $report, $ProbeStyles.IsPresent)
