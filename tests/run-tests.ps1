$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $root 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $PSScriptRoot 'PlannerTests.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
[void][PlannerTests]::Run()
