param(
    [string] $BinaryRoot = (Join-Path $PSScriptRoot '../../Sources/OfficeIMO.IWork.Benchmarks/bin/Release/net10.0'),
    [string] $OutputRoot = (Join-Path $PSScriptRoot '../../Ignore/Benchmarks/IWorkRuntime'),
    [string] $ModulePath = 'PSPublishModule',
    [ValidateSet('Small', 'Medium', 'Large', 'Native', 'NativeCreated', 'NativeLarge')] [string[]] $Scale = @('Small', 'Medium', 'Large'),
    [ValidateSet('Pages', 'Numbers', 'Keynote')] [string[]] $Kind = @('Pages', 'Numbers', 'Keynote'),
    [ValidateSet('LoadProject', 'ConvertSave', 'NativeSave', 'CancelDuringLoad', 'CancelDuringConvert', 'CancelDuringNativeCopy', 'CancelDuringProjection', 'CancelDuringNativeEncoding')] [string[]] $Operation = @('LoadProject', 'ConvertSave'),
    [ValidateRange(0, 100)] [int] $WarmupCount = 2,
    [ValidateRange(1, 100)] [int] $IterationCount = 5,
    [ValidateRange(0, 1000)] [int] $MemorySamplingIntervalMilliseconds = 0,
    [switch] $MeasureRetainedMemory,
    [switch] $Plan
)
$ErrorActionPreference = 'Stop'
if (('NativeCreated' -in $Scale -or 'NativeLarge' -in $Scale) -and ($Kind.Count -ne 1 -or $Kind[0] -ne 'Keynote')) {
    throw 'NativeCreated and NativeLarge require -Kind Keynote.'
}
if ('NativeSave' -in $Operation -and ($Scale.Count -ne 1 -or $Scale[0] -ne 'NativeCreated')) {
    throw 'NativeSave requires -Scale NativeCreated -Kind Keynote.'
}
if ('CancelDuringNativeCopy' -in $Operation -and ($Operation.Count -ne 1 -or $Kind.Count -ne 1 -or $Kind[0] -ne 'Keynote' -or $Scale.Count -ne 1 -or $Scale[0] -ne 'Native')) {
    throw 'CancelDuringNativeCopy requires only -Scale Native -Kind Keynote -Operation CancelDuringNativeCopy.'
}
$phaseOperations = @('CancelDuringProjection', 'CancelDuringNativeEncoding')
$phaseCancellation = @($Operation | Where-Object { $_ -in $phaseOperations }).Count -gt 0
if ($phaseCancellation -and ($Kind.Count -ne 1 -or $Kind[0] -ne 'Keynote' -or $Scale.Count -ne 1 -or $Scale[0] -notin @('NativeCreated', 'NativeLarge') -or @($Operation | Where-Object { $_ -notin $phaseOperations }).Count -gt 0 -or
    ('CancelDuringNativeEncoding' -in $Operation -and $Scale[0] -ne 'NativeCreated'))) {
    throw 'Phase cancellation requires only -Kind Keynote and phase operations: NativeCreated supports both; NativeLarge supports CancelDuringProjection only.'
}
$BinaryRoot = (Resolve-Path -LiteralPath $BinaryRoot).Path
# Bind the candidate's core before the runner can load another OfficeIMO version.
[void] [Reflection.Assembly]::LoadFrom((Join-Path $BinaryRoot 'OfficeIMO.Core.dll'))
Import-Module $ModulePath -ErrorAction Stop
$caseNames = @(foreach ($size in $Scale) { foreach ($family in $Kind) { "$family-$size" } })
$factors = @(foreach ($size in $Scale) { switch ($size) { Small { 1 } Medium { 10 } Large { 100 } Native { 0 } NativeCreated { -1 } NativeLarge { -2 } } })
$result = Invoke-BenchmarkSuite -Path (Join-Path $PSScriptRoot 'iwork-runtime.benchmark.ps1') `
    -OutputRoot $OutputRoot -Variable @{ BinaryRoot = $BinaryRoot; Factors = $factors; NativeCopyCase = ('CancelDuringNativeCopy' -in $Operation); PhaseCancellationCase = $phaseCancellation; MeasureRetainedMemory = [bool]$MeasureRetainedMemory } `
    -Case $caseNames -Operation $Operation -WarmupCount $WarmupCount -IterationCount $IterationCount `
    -MemorySamplingIntervalMilliseconds $MemorySamplingIntervalMilliseconds `
    -RunMode $(if ($MemorySamplingIntervalMilliseconds -gt 0) { "memory-$MemorySamplingIntervalMilliseconds-ms" } else { 'standard' }) -Plan:$Plan
$result
if (-not $Plan -and @($result.Samples | Where-Object Status -ne 'Succeeded').Count -gt 0) {
    throw 'iWork runtime qualification failed. Inspect the retained benchmark artifacts.'
}
if (-not $Plan -and @($result.Samples | Where-Object { $null -eq $_.AllocatedBytes }).Count -gt 0) {
    throw 'The runner did not measure managed allocation. Use PowerForge with operation allocation measurement, including its source build through ModulePath.'
}

if (-not $Plan -and $MeasureRetainedMemory -and @($result.Samples | Where-Object {
    -not $_.Metrics.ContainsKey('RetainedManagedDeltaBytes')
}).Count -gt 0) {
    throw 'The requested collected managed-heap observation is missing.'
}

if (-not $Plan -and $MemorySamplingIntervalMilliseconds -gt 0 -and @($result.Samples | Where-Object {
    -not $_.Metrics.ContainsKey('MemorySampleCount') -or $_.Metrics['MemorySampleCount'] -lt 2 -or
    $_.Metrics['MemorySamplingFailed'] -ne 0 -or $_.Metrics['MemorySamplingIntervalMs'] -ne $MemorySamplingIntervalMilliseconds
}).Count -gt 0) {
    throw 'The requested operation memory observations are missing or invalid.'
}
