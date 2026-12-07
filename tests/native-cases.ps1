param(
    [Parameter(Mandatory=$true)][string]$InputDirectory,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [Parameter(Mandatory=$true)][string]$Cases,
    [int]$TimeoutSeconds=300,
    [ValidateSet('auto','A4','A3','A2','A1')][string]$Paper='auto'
)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot -Parent
$api='C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
Add-Type -Path (Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Select-Object -ExpandProperty FullName) -ReferencedAssemblies @($api,'System.Core.dll','System.Web.Extensions.dll')
$allModels=Get-ChildItem -LiteralPath $InputDirectory -Recurse -Filter '*.SLDPRT' | Where-Object {-not $_.Name.StartsWith('~$')}
$failed=0
foreach($caseName in $Cases.Split(',')) {
    $matches=@($allModels | Where-Object {$_.Name.IndexOf($caseName,[StringComparison]::OrdinalIgnoreCase) -ge 0})
    if($matches.Count -ne 1) {
        throw "Expected one part matching '$caseName'; found $($matches.Count)."
    }
    $target=Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) $caseName
    $status=[SemanticDrawings.Runner]::Run($matches[0].FullName,$target,(Join-Path $project 'templates'),$Paper,'',$true,$false,$false,$TimeoutSeconds)
    if($status -ne 0) {$failed++}
}
exit $failed
