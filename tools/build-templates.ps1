param([Parameter(Mandatory=$true)][string]$ProofDirectory)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
Add-Type -Path @((Join-Path $project 'modules\NativeHost.cs'),(Join-Path $project 'modules\SwApi.cs'),(Join-Path $PSScriptRoot 'TemplateBuilder.cs')) -ReferencedAssemblies $api
[SemanticDrawings.TemplateBuilder]::Run((Join-Path $project 'templates'),[IO.Path]::GetFullPath($ProofDirectory))
