param([Parameter(Mandatory=$true)][string]$OutputDirectory)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'TemplateProbe.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
[SemanticDrawings.TemplateProbe]::Run((Join-Path $project 'templates'),[IO.Path]::GetFullPath($OutputDirectory))
