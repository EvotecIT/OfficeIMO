param(
    [Parameter(Mandatory = $true)]
    [string] $ProofPath
)

$ErrorActionPreference = 'Stop'

function Assert-Condition {
    param(
        [Parameter(Mandatory = $true)]
        [bool] $Condition,

        [Parameter(Mandatory = $true)]
        [string] $Message
    )

    if (-not $Condition) {
        throw $Message
    }
}

function Get-ExpectedProductProofValidators {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Profile
    )

    switch ($Profile) {
        'PdfA2B' { return @('VeraPdf') }
        'PdfA3B' { return @('VeraPdf') }
        'PdfUa1' { return @('PdfUaValidator') }
        'FacturX' { return @('VeraPdf', 'Mustang') }
        'Zugferd' { return @('VeraPdf', 'Mustang') }
        'PdfX1A2003' { return @('PdfXValidator') }
        'PdfX4' { return @('PdfXValidator') }
        default { throw "No expected external validator contract is defined for product proof profile $Profile." }
    }
}

function Assert-ProductProofContractProfile {
    param(
        [Parameter(Mandatory = $true)]
        $Entry,

        [Parameter(Mandatory = $true)]
        [string] $ExpectedProfile,

        [Parameter(Mandatory = $true)]
        [string] $SourceName
    )

    $validProductProofStatuses = @('Missing', 'NotRun', 'Passed', 'Failed', 'Error')
    $expectedValidators = @(Get-ExpectedProductProofValidators -Profile $ExpectedProfile)
    $requiredExternalValidators = @($Entry.requiredExternalValidators)
    $externalValidatorProofs = @($Entry.externalValidatorProofs)

    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($Entry.displayName)) -Message "Product proof contract row $ExpectedProfile in $SourceName is missing displayName."
    Assert-Condition -Condition ($Entry.PSObject.Properties.Name -contains 'hasRequiredExternalValidation') -Message "Product proof contract row $ExpectedProfile in $SourceName is missing hasRequiredExternalValidation."
    Assert-Condition -Condition ($Entry.PSObject.Properties.Name -contains 'canClaimConformance') -Message "Product proof contract row $ExpectedProfile in $SourceName is missing canClaimConformance."
    Assert-Condition -Condition ($Entry.PSObject.Properties.Name -contains 'failedExternalValidationCount') -Message "Product proof contract row $ExpectedProfile in $SourceName is missing failedExternalValidationCount."
    Assert-Condition -Condition ($Entry.PSObject.Properties.Name -contains 'proofStatus') -Message "Product proof contract row $ExpectedProfile in $SourceName is missing proofStatus."
    Assert-Condition -Condition ($Entry.hasArtifactEvidence -eq $true) -Message "Product proof contract row $ExpectedProfile in $SourceName must identify an exact artifact."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($Entry.artifactSha256) -and ([string] $Entry.artifactSha256).Length -eq 64) -Message "Product proof contract row $ExpectedProfile in $SourceName is missing an artifact SHA-256."
    Assert-Condition -Condition ([long] $Entry.artifactSizeBytes -gt 0) -Message "Product proof contract row $ExpectedProfile in $SourceName is missing artifact byte length."
    Assert-Condition -Condition ($requiredExternalValidators.Count -eq $expectedValidators.Count) -Message "Product proof contract row $ExpectedProfile in $SourceName has $($requiredExternalValidators.Count) required validators, expected $($expectedValidators.Count)."
    Assert-Condition -Condition ($externalValidatorProofs.Count -eq $expectedValidators.Count) -Message "Product proof contract row $ExpectedProfile in $SourceName has $($externalValidatorProofs.Count) external validator proof rows, expected $($expectedValidators.Count)."

    foreach ($expectedValidator in $expectedValidators) {
        Assert-Condition -Condition ($requiredExternalValidators -contains $expectedValidator) -Message "Product proof contract row $ExpectedProfile in $SourceName is missing required validator $expectedValidator."

        $validatorProof = @($externalValidatorProofs | Where-Object { $_.validatorKind -eq $expectedValidator })
        Assert-Condition -Condition ($validatorProof.Count -eq 1) -Message "Product proof contract row $ExpectedProfile in $SourceName must contain one $expectedValidator validator proof row."

        $row = $validatorProof[0]
        $status = [string] $row.status
        Assert-Condition -Condition ($validProductProofStatuses -contains $status) -Message "Product proof contract row $ExpectedProfile in $SourceName has invalid $expectedValidator status $status."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'isSatisfied') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing isSatisfied."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'blocksConformanceClaim') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing blocksConformanceClaim."
        Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($row.validatorName)) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing validatorName."
        Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($row.diagnostic)) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing diagnostic."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'profile') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing profile."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'exitCode') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing exitCode."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'validatorVersion') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing validatorVersion."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'artifactSha256') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing artifactSha256."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'artifactSizeBytes') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing artifactSizeBytes."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'validatedAtUtc') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing validatedAtUtc."
        Assert-Condition -Condition ($row.PSObject.Properties.Name -contains 'warnings') -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator proof is missing warnings."

        if ($status -eq 'Passed') {
            Assert-Condition -Condition ($row.isSatisfied -eq $true) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof must be satisfied."
            Assert-Condition -Condition ($row.blocksConformanceClaim -eq $false) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof must not block a claim."
            Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($row.validatorVersion)) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof is missing validator version."
            Assert-Condition -Condition ([string] $row.artifactSha256 -eq [string] $Entry.artifactSha256) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof has the wrong artifact SHA-256."
            Assert-Condition -Condition ([long] $row.artifactSizeBytes -eq [long] $Entry.artifactSizeBytes) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof has the wrong artifact byte length."
            Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($row.validatedAtUtc)) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator passed proof is missing validation timestamp."
        } else {
            Assert-Condition -Condition ($row.isSatisfied -eq $false) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator non-passing proof must not be satisfied."
            Assert-Condition -Condition ($row.blocksConformanceClaim -eq $true) -Message "Product proof contract row $ExpectedProfile in $SourceName $expectedValidator non-passing proof must block a claim."
        }
    }

    $isFormalProfile = $ExpectedProfile -in @('PdfA2B', 'PdfA3B', 'PdfUa1', 'FacturX', 'Zugferd', 'PdfX1A2003', 'PdfX4')
    if ($isFormalProfile -and @($externalValidatorProofs | Where-Object { $_.status -eq 'Passed' }).Count -eq $expectedValidators.Count) {
        Assert-Condition -Condition ($Entry.isInternallyReady -eq $true) -Message "$ExpectedProfile product proof must be internally ready."
        Assert-Condition -Condition ($Entry.hasRequiredExternalValidation -eq $true) -Message "$ExpectedProfile product proof must include passing external validation."
        Assert-Condition -Condition ($Entry.canClaimConformance -eq $true) -Message "$ExpectedProfile exact artifact should be claimable after internal and external proof pass."
        Assert-Condition -Condition ([string] $Entry.proofStatus -eq 'Claimable') -Message "$ExpectedProfile proofStatus must be Claimable after all proof passes."
        Assert-Condition -Condition (@($Entry.missingExternalValidators).Count -eq 0) -Message "$ExpectedProfile claimable proof must not list missing validators."
    } else {
        Assert-Condition -Condition ($Entry.hasRequiredExternalValidation -eq $false) -Message "Product proof contract row $ExpectedProfile in $SourceName must not have required external validation."
        Assert-Condition -Condition ($Entry.canClaimConformance -eq $false) -Message "Product proof contract row $ExpectedProfile in $SourceName must not claim conformance."
        Assert-Condition -Condition (@($Entry.missingExternalValidators).Count -ge 1) -Message "Product proof contract row $ExpectedProfile in $SourceName must list missing or blocking external validators."
    }
}

$resolvedProofPath = Resolve-Path -LiteralPath $ProofPath
$jsonPath = Join-Path $resolvedProofPath 'proof.json'
$indexPath = Join-Path $resolvedProofPath 'index.md'
$productProofContractPath = Join-Path $resolvedProofPath 'officeimo-profile-proof-contract.json'

Assert-Condition -Condition (Test-Path -LiteralPath $jsonPath) -Message "Missing proof.json in $resolvedProofPath."
Assert-Condition -Condition (Test-Path -LiteralPath $indexPath) -Message "Missing index.md in $resolvedProofPath."
Assert-Condition -Condition (Test-Path -LiteralPath $productProofContractPath) -Message "Missing officeimo-profile-proof-contract.json in $resolvedProofPath."

$proof = Get-Content -LiteralPath $jsonPath -Raw | ConvertFrom-Json
$productProofContractFile = Get-Content -LiteralPath $productProofContractPath -Raw | ConvertFrom-Json

Assert-Condition -Condition ($proof.schemaVersion -eq 4) -Message 'Unexpected proof schema version.'
Assert-Condition -Condition ([string] $proof.commit -match '^[0-9a-fA-F]{40}$|^[0-9a-fA-F]{64}$') -Message 'PDF compliance proof must record the full source Git object ID.'
Assert-Condition -Condition (@($proof.workingTreeStatus).Count -eq 0) -Message 'PDF compliance proof must be generated from a clean source worktree.'

$repositoryRoot = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '../..')).Path
$proofCommit = [string] $proof.commit
& git -C $repositoryRoot cat-file -e "$proofCommit`^{commit}"
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message "PDF compliance proof source commit $proofCommit is unavailable."
& git -C $repositoryRoot merge-base --is-ancestor $proofCommit HEAD
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message "PDF compliance proof source commit $proofCommit is not an ancestor of HEAD."

$measuredPaths = @(
    'Sources/OfficeIMO.Core',
    'Sources/OfficeIMO.Pdf',
    'Sources/OfficeIMO.Security',
    'Sources/OfficeIMO.Pdf.Tests',
    'Sources/OfficeIMO.Html',
    'Sources/OfficeIMO.Html.Pdf',
    'Sources/OfficeIMO.Mhtml',
    'Sources/OfficeIMO.Mhtml.Pdf',
    'Sources/OfficeIMO.Invoicing',
    'Sources/OfficeIMO.Invoicing.Tests',
    'Sources/OfficeIMO.Invoicing.Pdf',
    'Sources/OfficeIMO.Invoicing.Pdf.Tests',
    'Sources/OfficeIMO.SharedSource',
    'Sources/OfficeIMO.TestAssets',
    'Directory.Build.props',
    'Directory.Build.targets',
    'global.json',
    '.github/scripts/Assert-PdfComplianceProof.ps1',
    '.github/scripts/Validate-PdfStandardsProof.py',
    '.github/scripts/Validate-PdfOptimizerProof.py',
    '.github/scripts/verapdf-cli-install.xml',
    '.github/workflows/pdf-compliance-proof.yml',
    'Build/Export-PdfComplianceProof.ps1',
    'Build/Invoke-CallasPdfXValidator.ps1'
)
& git -C $repositoryRoot diff --quiet $proofCommit HEAD -- @measuredPaths
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message 'PDF compliance proof is stale relative to measured production, fixture, exporter, or validator-adapter sources.'
& git -C $repositoryRoot diff --quiet -- @measuredPaths
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message 'PDF compliance proof measured sources have uncommitted changes.'
& git -C $repositoryRoot diff --cached --quiet -- @measuredPaths
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message 'PDF compliance proof measured sources have staged changes.'
$untrackedMeasuredSources = @(& git -C $repositoryRoot ls-files --others --exclude-standard -- @measuredPaths)
Assert-Condition -Condition ($LASTEXITCODE -eq 0) -Message 'Could not classify untracked PDF compliance proof sources.'
Assert-Condition -Condition ($untrackedMeasuredSources.Count -eq 0) -Message 'PDF compliance proof measured sources have untracked files.'

Assert-Condition -Condition ($proof.testExitCode -eq 0) -Message "Expected testExitCode 0, got $($proof.testExitCode)."
Assert-Condition -Condition ($null -ne $proof.strictValidatorMode) -Message 'Missing strictValidatorMode in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration) -Message 'Missing validatorConfiguration in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.veraPdfExecutableConfigured) -Message 'Missing veraPdfExecutableConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.veraPdfArgsConfigured) -Message 'Missing veraPdfArgsConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.pdfUaValidatorExecutableConfigured) -Message 'Missing pdfUaValidatorExecutableConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.pdfUaValidatorArgsConfigured) -Message 'Missing pdfUaValidatorArgsConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.mustangExecutableConfigured) -Message 'Missing mustangExecutableConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.mustangArgsConfigured) -Message 'Missing mustangArgsConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.pdfXValidatorExecutableConfigured) -Message 'Missing pdfXValidatorExecutableConfigured in proof.json.'
Assert-Condition -Condition ($null -ne $proof.validatorConfiguration.pdfXValidatorArgsConfigured) -Message 'Missing pdfXValidatorArgsConfigured in proof.json.'
Assert-Condition -Condition ($proof.contract.unsupportedFormalProfilesFailClosed -eq $true) -Message 'Proof contract must keep unsupported formal profiles fail-closed.'
Assert-Condition -Condition ($proof.contract.formalPdfA2BGenerationEnabled -eq $true) -Message 'Proof contract must enable validator-backed PDF/A-2b generation.'
Assert-Condition -Condition ($proof.contract.formalPdfA3BGenerationEnabled -eq $true) -Message 'Proof contract must enable validator-backed PDF/A-3b generation.'
Assert-Condition -Condition ($proof.contract.formalPdfUa1GenerationEnabled -eq $true) -Message 'Proof contract must enable validator-backed PDF/UA-1 generation.'
Assert-Condition -Condition ($proof.contract.formalElectronicInvoiceGenerationEnabled -eq $true) -Message 'Proof contract must enable validator-backed Factur-X and ZUGFeRD generation.'
Assert-Condition -Condition ($proof.contract.pdfXExactArtifactReadinessEnabled -eq $true) -Message 'Proof contract must emit exact PDF/X artifacts for qualified validation.'
Assert-Condition -Condition ($proof.contract.allGeneratedPdfsAreGroundworkFixtures -eq $false) -Message 'Proof contract must distinguish formal PDF/A-2b from groundwork fixtures.'
Assert-Condition -Condition ($proof.contract.externalValidationRequiredForClaims -eq $true) -Message 'Proof contract must require external validation for claims.'
Assert-Condition -Condition ($proof.contract.externalValidationBoundToExactArtifact -eq $true) -Message 'Proof contract must bind external validation to the exact artifact.'
Assert-Condition -Condition ($null -ne $proof.productProofContract) -Message 'Missing productProofContract in proof.json.'
Assert-Condition -Condition ($proof.productProofContract.schemaVersion -eq 4) -Message 'Unexpected productProofContract schema version in proof.json.'
Assert-Condition -Condition ($productProofContractFile.schemaVersion -eq 4) -Message 'Unexpected officeimo-profile-proof-contract.json schema version.'
Assert-Condition -Condition ([string] $proof.productProofContract.generatedBy -eq [string] $productProofContractFile.generatedBy) -Message 'Product proof contract generatedBy mismatch.'
Assert-Condition -Condition ([string] $proof.productProofContract.externalEvidenceMode -eq 'ExactArtifactValidationInjectedByProofExporter') -Message 'Unexpected product proof contract externalEvidenceMode in proof.json.'
Assert-Condition -Condition ([string] $productProofContractFile.externalEvidenceMode -eq 'ExactArtifactValidationInjectedByProofExporter') -Message 'Unexpected externalEvidenceMode in officeimo-profile-proof-contract.json.'

$pdfFixtures = @($proof.pdfFixtures)
Assert-Condition -Condition ($pdfFixtures.Count -eq 11) -Message "Expected 11 PDF fixtures, got $($pdfFixtures.Count)."

$expectedPdfNames = @(
    'simple-invoice.pdf', 'invoice.pdf', 'credit-note.pdf', 'multipage.pdf',
    'officeimo-pdfa2b.pdf',
    'officeimo-pdfa3b.pdf',
    'officeimo-facturx.pdf',
    'officeimo-zugferd.pdf',
    'officeimo-pdfua1.pdf',
    'officeimo-pdfx1a2003.pdf',
    'officeimo-pdfx4.pdf'
)

foreach ($expectedName in $expectedPdfNames) {
    $entry = @($pdfFixtures | Where-Object { $_.file -eq $expectedName })
    Assert-Condition -Condition ($entry.Count -eq 1) -Message "Missing PDF fixture entry $expectedName."

    $filePath = Join-Path $resolvedProofPath $expectedName
    Assert-Condition -Condition (Test-Path -LiteralPath $filePath) -Message "Missing PDF fixture file $expectedName."
    $file = Get-Item -LiteralPath $filePath
    Assert-Condition -Condition ($file.Length -eq [long] $entry[0].sizeBytes) -Message "Size mismatch for $expectedName."

    $hash = (Get-FileHash -LiteralPath $filePath -Algorithm SHA256).Hash.ToLowerInvariant()
    Assert-Condition -Condition ($hash -eq [string] $entry[0].sha256) -Message "SHA-256 mismatch for $expectedName."
}

$validatorDiagnostics = @($proof.validatorDiagnostics)
Assert-Condition -Condition ($validatorDiagnostics.Count -eq 17) -Message "Expected 17 validator diagnostics, got $($validatorDiagnostics.Count)."

$requiredValidatorKinds = @('VeraPdf', 'PdfUaValidator', 'Mustang', 'PdfXValidator')
foreach ($validatorKind in $requiredValidatorKinds) {
    $entry = @($validatorDiagnostics | Where-Object { $_.validatorKind -eq $validatorKind })
    Assert-Condition -Condition ($entry.Count -ge 1) -Message "Missing validator diagnostic entry for $validatorKind."
}

$validStatuses = @('NotRun', 'Passed', 'Failed', 'Error')

foreach ($entry in $validatorDiagnostics) {
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.file)) -Message 'Validator diagnostic entry is missing file name.'
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.validatorKind)) -Message "Validator diagnostic entry $($entry.file) is missing validatorKind."
    Assert-Condition -Condition ($validStatuses -contains [string] $entry.status) -Message "Validator diagnostic entry $($entry.file) has invalid status $($entry.status)."
    Assert-Condition -Condition ($validStatuses -contains [string] $entry.expectedStatus) -Message "Validator diagnostic entry $($entry.file) has invalid expectedStatus $($entry.expectedStatus)."
    Assert-Condition -Condition ($entry.matchesExpectedStatus -eq $true) -Message "Validator diagnostic entry $($entry.file) status $($entry.status) did not match expected status $($entry.expectedStatus)."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.validatorVersion)) -Message "Validator diagnostic entry $($entry.file) is missing validatorVersion."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.artifactFile)) -Message "Validator diagnostic entry $($entry.file) is missing artifactFile."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.artifactSha256) -and ([string] $entry.artifactSha256).Length -eq 64) -Message "Validator diagnostic entry $($entry.file) is missing artifactSha256."
    Assert-Condition -Condition ([long] $entry.artifactSizeBytes -gt 0) -Message "Validator diagnostic entry $($entry.file) is missing artifactSizeBytes."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry.validatedAtUtc)) -Message "Validator diagnostic entry $($entry.file) is missing validatedAtUtc."
    Assert-Condition -Condition ($entry.PSObject.Properties.Name -contains 'warnings') -Message "Validator diagnostic entry $($entry.file) is missing warnings."
    $filePath = Join-Path $resolvedProofPath $entry.file
    Assert-Condition -Condition (Test-Path -LiteralPath $filePath) -Message "Missing validator diagnostic file $($entry.file)."
    $file = Get-Item -LiteralPath $filePath
    Assert-Condition -Condition ($file.Length -eq [long] $entry.sizeBytes) -Message "Size mismatch for $($entry.file)."

    $hash = (Get-FileHash -LiteralPath $filePath -Algorithm SHA256).Hash.ToLowerInvariant()
    Assert-Condition -Condition ($hash -eq [string] $entry.sha256) -Message "SHA-256 mismatch for $($entry.file)."
}

$invoiceSnapshots = @($proof.invoiceSnapshots)
Assert-Condition -Condition ($invoiceSnapshots.Count -eq 4) -Message 'Expected four typed invoice snapshot pairs.'
foreach ($name in @('simple-invoice', 'invoice', 'credit-note', 'multipage')) {
    $rows = @($invoiceSnapshots | Where-Object { $_.name -eq $name })
    Assert-Condition -Condition ($rows.Count -eq 1) -Message "Missing invoice snapshot $name."
    $row = $rows[0]
    Assert-Condition -Condition ($row.pdfFile -ceq "$name.pdf" -and $row.xmlFile -ceq "$name.xml") -Message "Unexpected files for invoice snapshot $name."
    $xmlPath = Join-Path $resolvedProofPath $row.xmlFile
    Assert-Condition -Condition (Test-Path -LiteralPath $xmlPath) -Message "Missing invoice XML $name."
    $xml = Get-Item -LiteralPath $xmlPath
    $xmlHash = (Get-FileHash -LiteralPath $xmlPath -Algorithm SHA256).Hash.ToLowerInvariant()
    Assert-Condition -Condition ($xml.Length -eq [long] $row.xmlSizeBytes -and $xmlHash -eq $row.xmlSha256) -Message "Invoice XML identity mismatch for $name."
    $pdf = @($pdfFixtures | Where-Object { $_.file -eq $row.pdfFile })[0]
    Assert-Condition -Condition ($row.pdfSha256 -eq $pdf.sha256 -and [long] $row.pdfSizeBytes -eq [long] $pdf.sizeBytes) -Message "Invoice PDF identity mismatch for $name."
    $validators = @($validatorDiagnostics | Where-Object { $_.artifactFile -eq $row.pdfFile })
    Assert-Condition -Condition ($validators.Count -eq 2 -and @($row.validatorDiagnosticFiles).Count -eq 2) -Message "Invoice snapshot $name must have two validator results."
    foreach ($kind in @('VeraPdf', 'Mustang')) {
        $matches = @($validators | Where-Object { $_.validatorKind -eq $kind })
        Assert-Condition -Condition ($matches.Count -eq 1) -Message "Invoice snapshot $name is missing $kind."
        $validator = $matches[0]
        Assert-Condition -Condition ($row.validatorDiagnosticFiles -ccontains $validator.file -and $validator.artifactSha256 -eq $pdf.sha256 -and [long] $validator.artifactSizeBytes -eq [long] $pdf.sizeBytes) -Message "Invoice snapshot $name has unbound $kind evidence."
    }
    $expectedClaim = @($validators | Where-Object { $_.status -ne 'Passed' }).Count -eq 0
    Assert-Condition -Condition ($row.canClaimConformance -eq $expectedClaim) -Message "Invoice snapshot $name has an incorrect conformance claim."
}

$profileProofs = @($proof.profileProofs)
Assert-Condition -Condition ($profileProofs.Count -eq 9) -Message "Expected 9 profile proof rows, got $($profileProofs.Count)."

$expectedProfiles = @(
    'pdfa-2b',
    'pdfa-3b',
    'pdfua-1',
    'facturx-pdfa3',
    'facturx',
    'zugferd-pdfa3',
    'zugferd',
    'pdfx-1a-2003',
    'pdfx-4'
)

foreach ($expectedProfile in $expectedProfiles) {
    $entry = @($profileProofs | Where-Object { $_.profileId -eq $expectedProfile })
    Assert-Condition -Condition ($entry.Count -eq 1) -Message "Missing profile proof row $expectedProfile."

    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].displayName)) -Message "Profile proof row $expectedProfile is missing displayName."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].fixtureFile)) -Message "Profile proof row $expectedProfile is missing fixtureFile."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].fixtureSha256)) -Message "Profile proof row $expectedProfile is missing fixtureSha256."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].validatorKind)) -Message "Profile proof row $expectedProfile is missing validatorKind."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].validatorDiagnosticFile)) -Message "Profile proof row $expectedProfile is missing validatorDiagnosticFile."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].readinessRequirementId)) -Message "Profile proof row $expectedProfile is missing readinessRequirementId."
    Assert-Condition -Condition ($validStatuses -contains [string] $entry[0].status) -Message "Profile proof row $expectedProfile has invalid status $($entry[0].status)."
    Assert-Condition -Condition ($validStatuses -contains [string] $entry[0].expectedStatus) -Message "Profile proof row $expectedProfile has invalid expectedStatus $($entry[0].expectedStatus)."
    Assert-Condition -Condition ($entry[0].matchesExpectedStatus -eq $true) -Message "Profile proof row $expectedProfile status $($entry[0].status) did not match expected status $($entry[0].expectedStatus)."
    $expectedClaim = [string] $entry[0].status -eq 'Passed'
    Assert-Condition -Condition ($entry[0].canClaimConformance -eq $expectedClaim) -Message "Profile proof row $expectedProfile claim state does not match exact-artifact validation."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].formalClaimStatus)) -Message "Profile proof row $expectedProfile is missing formalClaimStatus."
    Assert-Condition -Condition (-not [string]::IsNullOrWhiteSpace($entry[0].nextAction)) -Message "Profile proof row $expectedProfile is missing nextAction."
}

$productProofProfiles = @($proof.productProofContract.profiles)
$productProofFileProfiles = @($productProofContractFile.profiles)
Assert-Condition -Condition ($productProofProfiles.Count -eq 7) -Message "Expected 7 product proof contract rows in proof.json, got $($productProofProfiles.Count)."
Assert-Condition -Condition ($productProofFileProfiles.Count -eq 7) -Message "Expected 7 product proof contract rows in officeimo-profile-proof-contract.json, got $($productProofFileProfiles.Count)."

$expectedProductProfiles = @('PdfA2B', 'PdfA3B', 'PdfUa1', 'FacturX', 'Zugferd', 'PdfX1A2003', 'PdfX4')
foreach ($expectedProductProfile in $expectedProductProfiles) {
    $entry = @($productProofProfiles | Where-Object { $_.profile -eq $expectedProductProfile })
    $fileEntry = @($productProofFileProfiles | Where-Object { $_.profile -eq $expectedProductProfile })
    Assert-Condition -Condition ($entry.Count -eq 1) -Message "Missing product proof contract row $expectedProductProfile in proof.json."
    Assert-Condition -Condition ($fileEntry.Count -eq 1) -Message "Missing product proof contract row $expectedProductProfile in officeimo-profile-proof-contract.json."
    Assert-ProductProofContractProfile -Entry $entry[0] -ExpectedProfile $expectedProductProfile -SourceName 'proof.json'
    Assert-ProductProofContractProfile -Entry $fileEntry[0] -ExpectedProfile $expectedProductProfile -SourceName 'officeimo-profile-proof-contract.json'
}

# The extension is separate from the legacy product proof contract: each combined
# declaration requires its own exact-profile run on the same PDF bytes.
$standardsDirectory = Join-Path $resolvedProofPath 'standards'
$standards = Get-Content -LiteralPath (Join-Path $standardsDirectory 'proof.json') -Raw | ConvertFrom-Json
Assert-Condition ($standards.schemaVersion -eq 1 -and $standards.allPassed -eq $true) 'Standards proof did not pass.'
foreach ($tool in @('veraPDF', 'Mustang', 'qpdf', 'pyHanko')) {
    Assert-Condition (-not [string]::IsNullOrWhiteSpace($standards.toolVersions.$tool)) "Missing $tool version."
}
Assert-Condition ($standards.toolVersions.Mustang -eq '2.26.0') 'Wrong Mustang version in standards proof.'
Assert-Condition ($standards.toolVersions.MustangCiiRuleSet -eq 'ZF_250') 'Wrong Mustang CII ruleset in standards proof.'
Assert-Condition ($standards.toolVersions.pyHanko -eq '0.37.0') 'Wrong pyHanko version in standards proof.'

$standardsProfiles = [ordered]@{
    'pdfa2a' = @('2a')
    'pdfa2u' = @('2u')
    'pdfa3a' = @('3a')
    'pdfa3u' = @('3u')
    'pdfa4' = @('4')
    'pdfa4e' = @('4e')
    'pdfa4f' = @('4f')
    'pdfua2' = @('ua2')
    'pdfa2b-ua1' = @('2b', 'ua1')
    'pdfa3b-ua1' = @('3b', 'ua1')
    'invoice-minimum-pdfa3b' = @('3b')
    'invoice-basic-wl-pdfa3b' = @('3b')
    'invoice-basic-pdfa3b' = @('3b')
    'invoice-en16931-pdfa3a' = @('3a')
    'invoice-extended-pdfa3u' = @('3u')
    'invoice-pdfa3b-ua1' = @('3b', 'ua1')
}
$expectedStandardsRows = [System.Collections.Generic.List[string]]::new()
foreach ($name in $standardsProfiles.Keys) {
    foreach ($profile in $standardsProfiles[$name]) { $expectedStandardsRows.Add("$name.pdf|veraPDF|$profile") }
    if ($name.StartsWith('invoice-')) {
        $expectedStandardsRows.Add("$name.pdf|Mustang|pdf")
        $expectedStandardsRows.Add("$name.xml|Mustang|xml")
        $expectedStandardsRows.Add("$name.pdf|pyHanko|attachment")
    }
}
$signatureFixtures = @('pades-bb', 'pades-bt', 'pades-blt', 'pades-blta', 'certification')
foreach ($name in @($standardsProfiles.Keys) + $signatureFixtures) {
    $expectedStandardsRows.Add("$name.pdf|qpdf|syntax")
}
foreach ($name in $signatureFixtures) { $expectedStandardsRows.Add("$name.pdf|pyHanko|$name") }
Assert-Condition (@($standards.validations).Count -eq $expectedStandardsRows.Count) 'Standards proof validation matrix is incomplete.'

function Assert-StandardsFile {
    param($Entry)
    Assert-Condition ($null -ne $Entry -and [System.IO.Path]::GetFileName([string]$Entry.file) -eq [string]$Entry.file) 'Invalid standards proof filename.'
    $file = Get-Item -LiteralPath (Join-Path $standardsDirectory $Entry.file)
    Assert-Condition ($file.Length -gt 0 -and $file.Length -eq $Entry.sizeBytes) "Wrong standards artifact length: $($Entry.file)."
    $hash = (Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
    Assert-Condition ($hash -eq $Entry.sha256) "Standards artifact hash mismatch: $($Entry.file)."
}

$expectedStandardsFiles = @($standardsProfiles.Keys | ForEach-Object { "$_.pdf" }) +
    @($standardsProfiles.Keys | Where-Object { $_.StartsWith('invoice-') } | ForEach-Object { "$_.xml" }) +
    @($signatureFixtures | ForEach-Object { "$_.pdf" }) + @('signer-root.pem', 'tsa-root.pem', 'ltv-root.pem')
Assert-Condition (@($standards.artifacts).Count -eq $expectedStandardsFiles.Count) 'Wrong standards artifact count.'
foreach ($name in $expectedStandardsFiles) {
    $entries = @($standards.artifacts | Where-Object { $_.file -eq $name })
    Assert-Condition ($entries.Count -eq 1) "Missing or duplicate standards artifact $name."
    Assert-StandardsFile $entries[0]
}
foreach ($key in $expectedStandardsRows) {
    $rows = @($standards.validations | Where-Object { "$($_.artifactFile)|$($_.validator)|$($_.profile)" -eq $key })
    Assert-Condition ($rows.Count -eq 1) "Missing or duplicate independent standards validation $key."
    $row = $rows[0]
    Assert-Condition ($row.status -eq 'Passed') "Independent standards validation failed: $key."
    Assert-Condition (-not [string]::IsNullOrWhiteSpace($row.validatedUtc)) "Missing validation time: $key."
    $artifact = @($standards.artifacts | Where-Object { $_.file -eq $row.artifactFile })[0]
    Assert-Condition ($row.artifactSha256 -eq $artifact.sha256 -and $row.artifactSizeBytes -eq $artifact.sizeBytes) "Standards evidence is not bound to the exact artifact: $key."
    Assert-StandardsFile $row.diagnostic
    if ($row.validator -eq 'Mustang') {
        Assert-Condition ($row.details.validatorVersion -eq '2.26.0' -and $row.details.ruleSet -eq 'ZF_250') "Wrong Mustang version or CII ruleset: $key."
        Assert-Condition ($row.details.xmlValidated -eq $true) "Missing Mustang XML validation: $key."
        Assert-Condition ($row.details.pdfValidated -eq ($row.profile -eq 'pdf')) "Wrong Mustang PDF validation scope: $key."
    }
    if ($row.profile -eq 'attachment') {
        Assert-Condition ($row.details.embeddedXmlMatches -eq $true) "Invoice XML mismatch: $key."
        Assert-StandardsFile $row.details.xml
    }
    if ($row.validator -eq 'pyHanko' -and $row.profile -in @('pades-bb', 'pades-bt')) {
        Assert-Condition ($row.details.intact -eq $true -and $row.details.valid -eq $true -and $row.details.trusted -eq $true) "Signature integrity or synthetic trust failed: $key."
        Assert-Condition ($row.details.coverage -eq 'ENTIRE_FILE' -and $row.details.baselineAttributesPresent -eq $true) "Signature coverage or baseline attributes failed: $key."
        Assert-Condition ($row.details.cmsSigningTimeAbsent -eq $true) "PAdES contains the prohibited CMS signing_time attribute: $key."
        Assert-Condition ($row.details.signatureTimestampValid -eq ($row.profile -eq 'pades-bt')) "Signature timestamp result is wrong: $key."
    }
    if ($row.validator -eq 'pyHanko' -and $row.profile -in @('pades-blt', 'pades-blta')) {
        Assert-Condition ($row.details.intact -eq $true -and $row.details.valid -eq $true -and $row.details.trusted -eq $true) "Long-term signature integrity or synthetic trust failed: $key."
        Assert-Condition ($row.details.revocationSource -eq 'DSS' -and $row.details.modificationLevel -eq 'LTA_UPDATES') "Long-term validation data or later revisions are wrong: $key."
        Assert-Condition ($row.details.documentTimestamp -eq ($row.profile -eq 'pades-blta')) "Document time-stamp result is wrong: $key."
    }
    if ($row.validator -eq 'pyHanko' -and $row.profile -eq 'certification') {
        Assert-Condition ($row.details.intact -eq $true -and $row.details.valid -eq $true -and $row.details.trusted -eq $true) "Certification signature integrity or synthetic trust failed: $key."
        Assert-Condition ($row.details.coverage -eq 'ENTIRE_FILE' -and $row.details.docMdpLevel -eq 2 -and $row.details.docMdpOk -eq $true) "Certification DocMDP permissions are wrong: $key."
    }
}

# Recheck the complete optimizer matrix and exact file/diagnostic bindings without
# rerunning external tools or loading another project's build output.
& python (Join-Path $PSScriptRoot 'Validate-PdfOptimizerProof.py') --proof $resolvedProofPath --assert-only
Assert-Condition ($LASTEXITCODE -eq 0) 'Optimizer compliance proof is incomplete, stale or failed.'

Write-Host "PDF compliance proof is valid: $resolvedProofPath"
