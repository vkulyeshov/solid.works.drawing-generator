param(
    [Parameter(Mandatory=$true)][string]$InputDirectory,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [string]$Filter = ''
)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$api = 'C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
Add-Type -Path @((Join-Path $project 'modules\NativeHost.cs'),(Join-Path $project 'modules\SwApi.cs'), (Join-Path $PSScriptRoot 'ReferenceInspection.cs')) -ReferencedAssemblies @($api, 'System.Web.Extensions.dll')
[SemanticDrawings.ReferenceInspection]::Run([IO.Path]::GetFullPath($InputDirectory), [IO.Path]::GetFullPath($OutputDirectory), $Filter)
