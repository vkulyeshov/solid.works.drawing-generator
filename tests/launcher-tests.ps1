$ErrorActionPreference = 'Stop'
$project = Split-Path $PSScriptRoot -Parent
$launcher = Join-Path $project 'launcher.vbs'
$exporter = Join-Path $project 'export-pdf.vbs'
$runtimeLibrary = Join-Path $project 'tools\launcher-runtime.vbs'
$cscript = Join-Path $env:WINDIR 'System32\cscript.exe'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ('SemanticLauncherTests_' + [Guid]::NewGuid().ToString('N'))
$script:checks = 0

function Assert-Check([bool]$Valid, [string]$Message) {
    $script:checks++
    if (-not $Valid) {
        throw $Message
    }
}

function Quote-Argument([string]$Value) {
    if ($Value.Contains('"')) {
        throw 'Unexpected quotation mark in a test argument.'
    }
    $trailing = [regex]::Match($Value, '\\+$').Length
    return '"' + $Value + ('\' * $trailing) + '"'
}

function Invoke-Launcher([string]$ScriptPath, [string[]]$Options) {
    $start = New-Object Diagnostics.ProcessStartInfo
    $start.FileName = $cscript
    $start.Arguments = '//nologo ' + (Quote-Argument $ScriptPath) + ' ' + (($Options | ForEach-Object { Quote-Argument $_ }) -join ' ')
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.WindowStyle = [Diagnostics.ProcessWindowStyle]::Hidden
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $process = [Diagnostics.Process]::Start($start)
    try {
        $standardOutput = $process.StandardOutput.ReadToEndAsync()
        $standardError = $process.StandardError.ReadToEndAsync()
        if (-not $process.WaitForExit(60000)) {
            $process.Kill()
            throw 'Launcher regression exceeded 60 seconds.'
        }
        return @{ ExitCode = $process.ExitCode; Text = $standardOutput.Result + $standardError.Result }
    } finally {
        $process.Dispose()
    }
}

$existingRuntimeFolders = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SemanticDrawings_*' | Select-Object -ExpandProperty FullName)
try {
    New-Item -ItemType Directory -Path $testRoot | Out-Null
    $help = Invoke-Launcher $launcher @('/help')
    Assert-Check ($help.ExitCode -eq 0 -and $help.Text.Contains('/compileonly')) 'Help must work without an input model.'
    $compiled = Invoke-Launcher $launcher @('/compileonly')
    Assert-Check ($compiled.ExitCode -eq 0 -and $compiled.Text.Contains('SolidWorks was not started.')) ('Compilation-only failed: ' + $compiled.Text)
    $exportHelp = Invoke-Launcher $exporter @('/help')
    Assert-Check ($exportHelp.ExitCode -eq 0 -and $exportHelp.Text.Contains('/input:FOLDER') -and -not $exportHelp.Text.Contains('/recursive') -and -not $exportHelp.Text.Contains('/overwrite')) 'PDF exporter help must omit the removed switches.'
    $exportMissingOutput = Invoke-Launcher $exporter @('/input:unused')
    Assert-Check ($exportMissingOutput.ExitCode -ne 0 -and $exportMissingOutput.Text.Contains('Output folder is required')) 'PDF export requires an explicit destination.'
    $exportUnknown = Invoke-Launcher $exporter @('/input:unused', '/out:unused', '/paper:A3')
    Assert-Check ($exportUnknown.ExitCode -ne 0 -and $exportUnknown.Text.Contains('Unknown option')) 'PDF export cannot silently accept generation options.'
    foreach ($removedSwitch in @('/recursive','/overwrite')) {
        $removed = Invoke-Launcher $exporter @('/input:unused', '/out:unused', $removedSwitch)
        Assert-Check ($removed.ExitCode -ne 0 -and $removed.Text.Contains('Unknown option')) 'Removed PDF switches must fail before starting CAD.'
    }
    $emptyDrawings = Join-Path $testRoot 'empty drawings'
    New-Item -ItemType Directory -Path $emptyDrawings | Out-Null
    $emptyExport = Invoke-Launcher $exporter @("/input:$emptyDrawings", ('/out:' + (Join-Path $testRoot 'empty-pdf')))
    Assert-Check ($emptyExport.ExitCode -eq 0 -and $emptyExport.Text.Contains('drawings=0') -and -not $emptyExport.Text.Contains('starting dedicated SolidWorks')) 'An empty PDF export must not start CAD.'
    $unknown = Invoke-Launcher $launcher @('/input:unused.SLDPRT', '/unknown:value')
    Assert-Check ($unknown.ExitCode -ne 0 -and $unknown.Text.Contains('Unknown option')) 'Unknown options must fail.'
    $invalid = Invoke-Launcher $launcher @('/compileonly', '/timeout:29')
    Assert-Check ($invalid.ExitCode -ne 0 -and $invalid.Text.Contains('Timeout must')) 'Timeout validation must fail before CAD startup.'

    $copyProject = Join-Path $testRoot ('project with spaces & ' + [char]0x416)
    New-Item -ItemType Directory -Path (Join-Path $copyProject 'modules') -Force | Out-Null
    Copy-Item -LiteralPath $launcher -Destination (Join-Path $copyProject 'launcher.vbs')
    Copy-Item -LiteralPath $exporter -Destination (Join-Path $copyProject 'export-pdf.vbs')
    New-Item -ItemType Directory -Path (Join-Path $copyProject 'tools') | Out-Null
    Copy-Item -LiteralPath $runtimeLibrary -Destination (Join-Path $copyProject 'tools\launcher-runtime.vbs')
    Get-ChildItem -LiteralPath (Join-Path $project 'modules') -Filter '*.cs' | Copy-Item -Destination (Join-Path $copyProject 'modules')
    $copyLauncher = Join-Path $copyProject 'launcher.vbs'
    $unicode = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($unicode.ExitCode -eq 0) ('Compilation from a Unicode project path failed: ' + $unicode.Text)
    Assert-Check ([regex]::Match($unicode.Text, 'Fingerprint: ([a-f0-9]{64})').Groups[1].Value -eq [regex]::Match($compiled.Text, 'Fingerprint: ([a-f0-9]{64})').Groups[1].Value) 'Identical sources must keep their fingerprint when moved.'

    $cacheExecutable = Join-Path $copyProject 'build\runtime\generator.exe'
    $cacheHash = (Get-FileHash -LiteralPath $cacheExecutable -Algorithm SHA256).Hash
    $cacheHit = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($cacheHit.ExitCode -eq 0 -and $cacheHit.Text.Contains('Using compiled drawing generator') -and -not $cacheHit.Text.Contains('Compiling drawing generator') -and (Get-FileHash -LiteralPath $cacheExecutable -Algorithm SHA256).Hash -eq $cacheHash) 'Unchanged sources must reuse the existing executable without compilation.'

    $sourceFixture = Join-Path $copyProject 'modules\CacheFixture.cs'
    [IO.File]::WriteAllText($sourceFixture, '// cache fixture A')
    $addedSource = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($addedSource.ExitCode -eq 0 -and $addedSource.Text.Contains('Compiling drawing generator')) 'Adding a C# module must rebuild the executable.'
    $sourceTime = [IO.File]::GetLastWriteTimeUtc($sourceFixture)
    [IO.File]::WriteAllText($sourceFixture, '// cache fixture B')
    [IO.File]::SetLastWriteTimeUtc($sourceFixture, $sourceTime)
    $changedSource = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($changedSource.ExitCode -eq 0 -and $changedSource.Text.Contains('Compiling drawing generator')) 'Source changes must invalidate the cache even when timestamps and sizes are preserved.'
    [IO.File]::WriteAllText((Join-Path $copyProject 'build\runtime\generator.signature'), 'invalid signature')
    $damagedManifest = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($damagedManifest.ExitCode -eq 0 -and $damagedManifest.Text.Contains('Compiling drawing generator')) 'An invalid cache manifest must be rebuilt safely.'
    [IO.File]::SetAttributes($cacheExecutable, [IO.FileAttributes]::ReadOnly)
    try {
        [IO.File]::WriteAllText($sourceFixture, '// cache fixture C')
        $busyCache = Invoke-Launcher $copyLauncher @('/compileonly')
        Assert-Check ($busyCache.ExitCode -eq 0 -and $busyCache.Text.Contains('using the temporary runtime.')) 'An unwritable cache must not prevent use of a fresh temporary executable.'
    } finally {
        [IO.File]::SetAttributes($cacheExecutable, [IO.FileAttributes]::Normal)
    }

    $caseModel = Join-Path $testRoot 'Bearing.SLDPRT'
    [IO.File]::WriteAllText($caseModel, 'No CAD geometry is needed for a skipped standard product.')
    $caseOutput = Join-Path $testRoot 'artifacts with spaces & output'
    $arguments = @("/input:$caseModel", "/out:$caseOutput\", '/paper:a4', '/timeout:30', '/filter:Bearing', '/designationpattern:^\d', '/pdf', '/retryfailed', '/reset')
    $skipped = Invoke-Launcher $copyLauncher $arguments
    Assert-Check ($skipped.ExitCode -eq 0 -and $skipped.Text.Contains('SKIP standard product')) ('Progress and standard-product skip failed: ' + $skipped.Text)
    $state = Get-Content -LiteralPath (Join-Path $caseOutput 'generation-state.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-Check ($state.Signature -eq 'semantic-v2|A4|pdf=True|designation=^\d' -and $state.Jobs.'Bearing.SLDPRT'.Status -eq 'SKIPPED') 'Paper, PDF and designation options must reach the checkpoint.'
    $durable = Get-Content -LiteralPath (Join-Path $caseOutput 'generation.log') -Raw -Encoding UTF8
    Assert-Check (-not $durable.Contains('starting dedicated SolidWorks')) 'A skipped standard product must not start CAD.'
    $resumed = Invoke-Launcher $copyLauncher @($arguments | Where-Object { $_ -ne '/reset' })
    Assert-Check ($resumed.ExitCode -eq 0) ('Existing checkpoints must remain usable: ' + $resumed.Text)

    $defaultOutput = Invoke-Launcher $copyLauncher @('/input:' + $caseModel)
    Assert-Check ($defaultOutput.ExitCode -eq 0 -and @(Get-ChildItem -LiteralPath (Join-Path $copyProject 'build') -Directory -Filter 'output_*').Count -eq 1) 'Default output must be created under the source project.'
    $entryPath = Join-Path $copyProject 'modules\RuntimeEntry.cs'
    $originalEntry = [IO.File]::ReadAllText($entryPath)
    $copyRuntime = Join-Path $copyProject 'tools\launcher-runtime.vbs'
    $originalLauncher = [IO.File]::ReadAllText($copyRuntime)
    $completionMarker = Join-Path $testRoot 'worker-completed.txt'
    $markerLiteral = $completionMarker.Replace('\', '\\').Replace('"', '\"')
    $delayedEntry = $originalEntry.Replace('return Runner.Run(options.InputPath', 'int delayedResult = Runner.Run(options.InputPath')
    $delayedEntry = $delayedEntry.Replace('options.DesignationPattern);', 'options.DesignationPattern);' + [Environment]::NewLine +
        '                System.Threading.Thread.Sleep(1000);' + [Environment]::NewLine +
        '                System.IO.File.WriteAllText("' + $markerLiteral + '", "completed");' + [Environment]::NewLine +
        '                return delayedResult;')
    $faultyProgress = $originalLauncher.Replace('WScript.StdOut.Write chunk', 'Err.Raise 77, , "Simulated progress output failure"')
    Assert-Check ($delayedEntry -ne $originalEntry -and $faultyProgress -ne $originalLauncher) 'The progress-failure fixture must modify both test-owned sources.'
    try {
        [IO.File]::WriteAllText($entryPath, $delayedEntry)
        [IO.File]::WriteAllText($copyRuntime, $faultyProgress)
        $outputFailure = Invoke-Launcher $copyLauncher @("/input:$caseModel", ('/out:' + (Join-Path $testRoot 'progress-output-failure')), '/reset')
        Assert-Check ($outputFailure.ExitCode -eq 0 -and (Test-Path -LiteralPath $completionMarker)) 'A progress-output failure must not abandon the child before its completion marker or change its exit code.'
    } finally {
        [IO.File]::WriteAllText($entryPath, $originalEntry)
        [IO.File]::WriteAllText($copyRuntime, $originalLauncher)
    }
    [IO.File]::WriteAllText((Join-Path $copyProject 'modules\InvalidCompilerFixture.cs'), ('invalid C# source;' + [Environment]::NewLine) * 300)
    $badSource = Invoke-Launcher $copyLauncher @('/compileonly')
    Assert-Check ($badSource.ExitCode -ne 0 -and $badSource.Text.Contains('error CS') -and $badSource.Text.Contains('Compilation failed.') -and -not $badSource.Text.Contains('Using compiled drawing generator')) 'Compiler errors must not run a stale cached executable or block its diagnostic stream.'
    $newRuntimeFolders = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Directory -Filter 'SemanticDrawings_*' | Where-Object { $existingRuntimeFolders -notcontains $_.FullName })
    Assert-Check ($newRuntimeFolders.Count -eq 0) 'Completed and failed launches must remove their temporary runtimes.'
    Write-Output ('Passed ' + $script:checks + ' launcher checks. SolidWorks was not started.')
} finally {
    $resolved = [IO.Path]::GetFullPath($testRoot)
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') + '\'
    if ($resolved.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -and [IO.Path]::GetFileName($resolved).StartsWith('SemanticLauncherTests_') -and (Test-Path -LiteralPath $resolved)) {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
