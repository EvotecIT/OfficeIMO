$repository = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$verification = Join-Path $repository 'Sources/OfficeIMO.Project.Verification/bin/Release/net10.0/OfficeIMO.Project.Verification.dll'
$fixtures = Join-Path $repository 'Sources/OfficeIMO.Project.Tests/Fixtures/Project2024WeeklyUpdate'

New-BenchmarkSuite 'project-weekly-update' {
    Set-BenchmarkPolicy -Warmup 1 -Iterations 3 -Order Rotated -OutlierMode None
    Set-BenchmarkProfile Current -Cleanup KeepOnFailure
    Add-BenchmarkMetadata 'Measurement' 'End-to-end verifier elapsed time, including process startup, fixture load, preview, apply, strict save, and managed reopen and comparison.'
    Add-BenchmarkCaseSource @(
        [pscustomobject]@{ Name = 'flat'; WorkIntervals = 1 }
        [pscustomobject]@{ Name = 'split'; WorkIntervals = 2 }
    )
    Set-BenchmarkSetup {
        param($case, $run)
        if (!(Test-Path -LiteralPath $verification -PathType Leaf)) {
            throw 'Build OfficeIMO.Project.Verification in Release first.'
        }
        $run.Input = Join-Path $fixtures "$($case.Scenario)-before.mpp"
        $run.Before = Join-Path $fixtures "$($case.Scenario)-before.xml"
        $run.After = Join-Path $fixtures "$($case.Scenario)-after.xml"
        $run.ProofDirectory = Join-Path $run.OutputDirectory 'proof'
    }
    Add-BenchmarkEngine OfficeIMO {
        Add-BenchmarkOperation PreviewApplyStrictSave {
            param($case, $run)
            $json = & dotnet $verification weekly-update-proof $run.Input $run.Before $run.After $run.ProofDirectory
            if ($LASTEXITCODE -ne 0) {
                throw 'Weekly lag preview, strict native save, or independent output comparison failed.'
            }
            $run.Proof = $json | ConvertFrom-Json
        }
    }
    Add-BenchmarkValidation {
        param($case, $run)
        Assert-BenchmarkValue -Actual ([string]$run.Proof.generation) -Expected 'MPP14'
        Assert-BenchmarkValue -Actual ([int]$run.Proof.nativeWorkIntervalCount) -Expected ([int]$case.WorkIntervals)
        Assert-BenchmarkValue -Actual ([int]$run.Proof.assignmentWorkMinutes) -Expected 1920
        if (!$run.Proof.strictSave -or !(Test-Path -LiteralPath $run.Proof.output -PathType Leaf)) {
            throw 'The verified strict native output was not produced.'
        }
        $run.OutputBytes = (Get-Item -LiteralPath $run.Proof.output).Length
    }
    Add-BenchmarkMetric OutputBytes { param($case, $run) $run.OutputBytes }
    Set-BenchmarkArtifacts Json, Csv, Markdown
}
