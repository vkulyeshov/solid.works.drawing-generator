param(
    [Parameter(Mandatory=$true)][string]$InputDirectory,
    [Parameter(Mandatory=$true)][string]$OutputDirectory,
    [Parameter(Mandatory=$true)][string]$Cases,
    [ValidateRange(30,3600)][int]$TimeoutSeconds = 600,
    [ValidateSet('auto','A4','A3','A2','A1')][string]$Paper = 'auto'
)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$cscript = Join-Path $env:WINDIR 'System32\cscript.exe'
$launcher = Join-Path $project 'launcher.vbs'
$models = @(Get-ChildItem -LiteralPath $InputDirectory -Recurse -File | Where-Object {
    -not $_.Name.StartsWith('~$') -and $_.Extension.ToUpperInvariant() -in @('.SLDPRT', '.SLDASM')
})
$failed = 0
foreach ($caseName in $Cases.Split(',')) {
    $matches = @($models | Where-Object { $_.Name.IndexOf($caseName, [StringComparison]::OrdinalIgnoreCase) -ge 0 })
    if ($matches.Count -ne 1) {
        throw "Expected one native model matching '$caseName'; found $($matches.Count)."
    }
    $target = Join-Path ([IO.Path]::GetFullPath($OutputDirectory)) $caseName
    # Exercise the deployed DLL location and STA executable, not Add-Type in PowerShell.
    & $cscript //nologo $launcher "/input:$($matches[0].FullName)" "/out:$target" "/filter:$caseName" "/paper:$Paper" "/timeout:$TimeoutSeconds" /pdf /reset
    if ($LASTEXITCODE -ne 0) {
        $failed++
        continue
    }
    $state = Get-Content -LiteralPath (Join-Path $target 'generation-state.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $job = $state.Jobs.PSObject.Properties[$matches[0].Name].Value
    if ($job.Status -ne 'DONE' -or -not (Test-Path -LiteralPath $job.Result.Drawing)) {
        throw "The launcher did not complete the requested model: $caseName"
    }
    Write-Output ("PASS launcher generation: " + $matches[0].Name)
}
exit $failed
