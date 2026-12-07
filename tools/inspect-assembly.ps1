param([Parameter(Mandatory=$true)][string]$InputPath, [Parameter(Mandatory=$true)][string]$OutputDirectory, [switch]$CompileOnly)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'ReferenceInspection.cs'
$files+=Join-Path $PSScriptRoot 'AssemblyInspection.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
if($CompileOnly) {
    Write-Output 'Compiled assembly geometry inspection.'
    exit 0
}
[SemanticDrawings.AssemblyInspection]::Run([IO.Path]::GetFullPath($InputPath),[IO.Path]::GetFullPath($OutputDirectory))
