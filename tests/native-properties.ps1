param(
    [Parameter(Mandatory=$true)][string]$InputModel,
    [Parameter(Mandatory=$true)][string]$OutputDirectory
)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$files=@(Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName)
$files+=Join-Path $project 'tools\DrawingAudit.cs'
$files+=Join-Path $PSScriptRoot 'PropertyFixture.cs'
Add-Type -Path $files -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
$status=1
try {
    $status=[PropertyFixture]::Run([IO.Path]::GetFullPath($InputModel),[IO.Path]::GetFullPath($OutputDirectory),(Join-Path $project 'templates'))
} catch {
    Write-Output $_.Exception.ToString()
} finally {
    New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
    [IO.File]::WriteAllText((Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) 'validation-complete.txt'),[string]$status)
}
exit $status
