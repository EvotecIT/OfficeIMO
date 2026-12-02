$probe = Get-BenchmarkInput ProbeAssembly -Required
$fixtureRoot = Get-BenchmarkInput FixtureRoot -Required
$sourceCommit = Get-BenchmarkInput SourceCommit -Required
$sourceModified = Get-BenchmarkInput SourceModified $false -Bool
$prepared = @{}

New-BenchmarkSuite 'officeimo-thunderbird-mailbox-migration' {
    Set-BenchmarkPolicy -Warmup 1 -Iteration 3 -Order Rotated -OutlierMode None
    Set-BenchmarkProfile Current -Cleanup KeepAlways
    Add-BenchmarkMetadata SourceCommit $sourceCommit
    Add-BenchmarkMetadata SourceModified ([string] $sourceModified)
    Add-BenchmarkMetadata Input 'Generated Unicode PST with nested and empty folders, distinct message identities and a deterministic 64 KiB attachment every eight messages.'
    Add-BenchmarkMetadata Operation 'Fresh dotnet process per sample. Fixture preparation runs outside timing. PowerForge duration includes process startup, migration, independent MimeKit reopen and source SHA-256 checks.'
    Add-BenchmarkMetadata MigrationMs 'Source binding, first and subsequent durable checkpoints, staged mbox writing, built-in verification and publication. IndependentReopenMs measures subsequent MimeKit readback.'
    Add-BenchmarkMetadata PeakWorkingSet 'Child process lifetime peak through migration, or a sampled lower bound on platforms without that counter. The subsequent independent MimeKit reopen is excluded.'
    Add-BenchmarkMetadata Fidelity 'Verification compares every independent message identity, body, sender, date, folder, flag and decoded attachment SHA-256 against the deterministic input contract. Accepted losses remain in measurement.json.'
    Add-BenchmarkMetadata Oracle 'MimeKit independent mbox readback from a generated PST.'
    Add-BenchmarkMetadata ProbeAssembly $probe
    if (Test-Path -LiteralPath $probe -PathType Leaf) {
        Add-BenchmarkMetadata ProbeSha256 (Get-FileHash -LiteralPath $probe -Algorithm SHA256).Hash
        Add-BenchmarkMetadata EmailEngineSha256 (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Email.dll') -Algorithm SHA256).Hash
    }
    Add-BenchmarkCaseSource @(
        [pscustomobject]@{ Name = 'Smoke'; Messages = 16 }
        [pscustomobject]@{ Name = 'Baseline'; Messages = 2000 }
        [pscustomobject]@{ Name = 'Large'; Messages = 20000 }
    )
    Set-BenchmarkSetup {
        param($case, $run)
        $scenario = $case.Scenario
        $run.InputPath = Join-Path $fixtureRoot ($scenario + '.pst')
        if (-not $prepared.ContainsKey($scenario)) {
            $json = & dotnet $probe --mailbox-migration-scale prepare $run.InputPath $case.Messages
            if ($LASTEXITCODE -ne 0) { throw 'Generated PST fixture preparation failed.' }
            $prepared[$scenario] = $json | ConvertFrom-Json
            [IO.File]::WriteAllText((Join-Path $fixtureRoot ($scenario + '.json')), [string] $json)
        }
        $run.Fixture = $prepared[$scenario]
        $run.Bundle = Join-Path $run.OutputDirectory 'bundle'
    }
    Add-BenchmarkEngine OfficeIMO {
        Add-BenchmarkOperation MigrateAndReopen {
            param($case, $run)
            $json = & dotnet $probe --mailbox-migration-scale migrate $run.InputPath $case.Messages $run.Bundle
            if ($LASTEXITCODE -ne 0) { throw 'Migration or independent mbox readback failed. Inspect the retained sample.' }
            $run.Measurement = $json | ConvertFrom-Json
        }
    }
    Add-BenchmarkValidation {
        param($case, $run)
        $run.Measurement | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $run.OutputDirectory 'measurement.json') -Encoding utf8
        Assert-BenchmarkValue -Actual ([int] $run.Measurement.VerifiedMessages) -Expected ([int] $case.Messages)
        Assert-BenchmarkValue -Actual ([int] $run.Measurement.VerifiedAttachments) -Expected ([int] $run.Fixture.ExpectedAttachments)
        Assert-BenchmarkValue -Actual $run.Measurement.InputSha256 -Expected $run.Fixture.InputSha256
        if ($run.Measurement.VerifiedFolders -lt 3 -or $run.Measurement.FirstCheckpointMessages -lt 1 -or
            $run.Measurement.MigrationPeakWorkingSetBytes -lt 1 -or $run.Measurement.OutputBytes -lt 1 -or
            $run.Measurement.OutputItemDigest -notmatch '^[A-F0-9]{64}$') {
            throw 'The verified migration did not provide all required checkpoint, output and memory evidence.'
        }
        Remove-Item -LiteralPath $run.Bundle -Recurse -ErrorAction Stop
    }
    Add-BenchmarkMetric FirstCheckpointMs { param($case, $run) $run.Measurement.FirstCheckpointMs }
    Add-BenchmarkMetric FirstCheckpointMessages { param($case, $run) $run.Measurement.FirstCheckpointMessages }
    Add-BenchmarkMetric MigrationMs { param($case, $run) $run.Measurement.MigrationMs }
    Add-BenchmarkMetric IndependentReopenMs { param($case, $run) $run.Measurement.IndependentReopenMs }
    Add-BenchmarkMetric MigrationPeakWorkingSetBytes { param($case, $run) $run.Measurement.MigrationPeakWorkingSetBytes }
    Add-BenchmarkMetric InputBytes { param($case, $run) $run.Measurement.InputBytes }
    Add-BenchmarkMetric OutputBytes { param($case, $run) $run.Measurement.OutputBytes }
    Add-BenchmarkMetric VerifiedMessages { param($case, $run) $run.Measurement.VerifiedMessages }
    Add-BenchmarkMetric VerifiedFolders { param($case, $run) $run.Measurement.VerifiedFolders }
    Add-BenchmarkMetric VerifiedAttachments { param($case, $run) $run.Measurement.VerifiedAttachments }
    Add-BenchmarkMetric VerifiedAttachmentBytes { param($case, $run) $run.Measurement.VerifiedAttachmentBytes }
    Set-BenchmarkArtifacts Json, Csv, Markdown
}
