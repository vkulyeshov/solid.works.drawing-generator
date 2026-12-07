param([Parameter(Mandatory=$true)][string]$InputDirectory,
      [Parameter(Mandatory=$true)][string]$ReportPath,
      [string]$Filter = '')
$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $root 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'ModelInspection.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
[SemanticDrawings.ModelInspection]::Run([IO.Path]::GetFullPath($InputDirectory),[IO.Path]::GetFullPath($ReportPath),$Filter)
