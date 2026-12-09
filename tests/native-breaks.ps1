param([Parameter(Mandatory=$true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$output = [IO.Path]::GetFullPath($OutputDirectory)
$api = 'C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\api\redist\SolidWorks.Interop.sldworks.dll'
Add-Type -Path $api
$sources = @((Join-Path $project 'modules\NativeHost.cs'), (Join-Path $project 'modules\SwApi.cs'),
    (Join-Path $PSScriptRoot 'NativeBreakFixture.cs'))
Add-Type -Path $sources -ReferencedAssemblies @($api, 'System.Core.dll')
$inputFile = [NativeBreakFixture]::Create((Join-Path $output 'Input'))
$generated = Join-Path $output 'Generated'
& "$env:WINDIR\System32\cscript.exe" //nologo (Join-Path $project 'launcher.vbs') "/input:$inputFile" "/out:$generated" /paper:A4 /timeout:180 /pdf /reset
if ($LASTEXITCODE -ne 0) {
    throw 'Native long-bar generation failed.'
}
$state = Get-Content -LiteralPath (Join-Path $generated 'generation-state.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$job = $state.Jobs.PSObject.Properties['90.000_LongBlank.SLDPRT'].Value
if ($job.Status -ne 'DONE' -or $job.Result.BrokenViews.Count -lt 2) {
    throw 'The parent and linked projection must both retain a native break.'
}
$overall = @($job.Result.Measurements | Where-Object { [Math]::Abs($_.valueMm - 1200) -lt 0.001 })
if ($overall.Count -eq 0) {
    throw 'The native overall dimension must retain the true 1200 mm model length.'
}
& "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File (Join-Path $project 'tools\audit-drawings.ps1') -OutputDirectory $generated
if ($LASTEXITCODE -ne 0) {
    throw 'Saved broken-view audit failed.'
}
Write-Output 'PASS native breaks, linked projection and true overall model length.'
