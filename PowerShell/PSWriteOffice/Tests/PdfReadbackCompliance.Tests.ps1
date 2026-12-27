BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop
}

Describe 'PDF readback and compliance cmdlets' {
    It 'converts PDF logical readback to Markdown' {
        $pdfPath = Join-Path $TestDrive 'markdown-source.pdf'
        $markdownPath = Join-Path $TestDrive 'markdown-output.md'

        New-OfficePdf -Path $pdfPath {
            PdfHeading 'Markdown Source'
            PdfParagraph 'Logical readback should preserve this sentence.'
        } | Out-Null

        Convert-OfficeDocument -To Markdown -Path $pdfPath -OutputPath $markdownPath | Should -BeOfType OfficeIMO.OfficeConversionReport

        $markdown = Get-Content -Raw -Path $markdownPath
        $markdown | Should -Match 'Markdown Source'
        $markdown | Should -Match 'Logical readback'
    }

    It 'extracts image resources from generated PDFs' {
        $pdfPath = Join-Path $TestDrive 'images.pdf'
        $imagePath = Join-Path $PSScriptRoot 'Assets\CellImage.png'
        $outputDirectory = Join-Path $TestDrive 'images'

        New-OfficePdf -Path $pdfPath {
            PdfHeading 'Image Report'
            PdfImage -Path $imagePath -Width 64 -Height 64 -AltText 'Sample image'
        } | Out-Null

        $images = @(Get-OfficePdfImage -Path $pdfPath)
        $images.Count | Should -BeGreaterThan 0
        $images[0].Width | Should -BeGreaterThan 0

        $files = @(Export-OfficePdfImage -PassThru -Path $pdfPath -OutputDirectory $outputDirectory -BaseName 'asset:review?')
        $files.Count | Should -BeGreaterThan 0
        Test-Path $files[0].FullName | Should -BeTrue
        $files[0].Name | Should -Match '^asset_review_-0001\.'
    }

    It 'reserves every source before writing attachments to the same folder' {
        $first = Join-Path $TestDrive 'first.pdf'
        $next = Join-Path $TestDrive 'next.pdf'
        $payload = Join-Path $TestDrive 'example.txt'
        Set-Content -LiteralPath $payload -Value 'example' -NoNewline
        New-OfficePdf -Path $first {
            PdfHeading 'First'
            PdfAttachment -Path $payload -Name 'first.pdf'
            PdfAttachment -Path $payload -Name 'next.pdf'
        } | Out-Null
        New-OfficePdf -Path $next {
            PdfHeading 'Second'
        } | Out-Null

        $before = (Get-FileHash -LiteralPath $first, $next).Hash
        $saved = @(Export-OfficePdfAttachment -PassThru -LiteralPath $first, $next -OutputDirectory $TestDrive -ErrorAction Stop)
        $saved.Count | Should -Be 2
        (Get-FileHash -LiteralPath $first, $next).Hash | Should -Be $before
        foreach ($file in $saved) {
            Get-Content -LiteralPath $file.FullName -Raw | Should -Be 'example'
        }
    }

    It 'embeds and extracts PDF attachments' {
        $pdfPath = Join-Path $TestDrive 'attachments.pdf'
        $attachmentPath = Join-Path $TestDrive 'payload.txt'
        $outputDirectory = Join-Path $TestDrive 'attachments'
        Set-Content -Path $attachmentPath -Value 'Attachment payload' -NoNewline

        New-OfficePdf -Path $pdfPath {
            PdfHeading 'Attachment Report'
            PdfAttachment -Path $attachmentPath -Name 'payload.txt' -MimeType 'text/plain' -Relationship Data -Description 'Test payload'
        } | Out-Null

        $attachments = @(Get-OfficePdfAttachment -Path $pdfPath)
        $attachments.Count | Should -Be 1
        $attachments[0].FileName | Should -Be 'payload.txt'
        $attachments[0].Relationship | Should -Be 'Data'

        $files = @(Export-OfficePdfAttachment -PassThru -Path $pdfPath -OutputDirectory $outputDirectory)
        $files.Count | Should -Be 1
        Get-Content -Raw -Path $files[0].FullName | Should -Be 'Attachment payload'
    }

    It 'normalizes untrusted extracted file names with portable rules' {
        $pdfPath = Join-Path $TestDrive 'unsafe-names.pdf'
        $attachmentPath = Join-Path $TestDrive 'payload.txt'
        $outputDirectory = Join-Path $TestDrive 'unsafe-names'
        Set-Content -Path $attachmentPath -Value 'payload' -NoNewline
        New-OfficePdf -Path $pdfPath {
            PdfParagraph 'Attachments with unsafe names'
            PdfAttachment -Path $attachmentPath -Name 'CON.tar.gz'
            PdfAttachment -Path $attachmentPath -Name 'LPT1.backup.txt'
        } | Out-Null

        $files = @(Export-OfficePdfAttachment -PassThru -Path $pdfPath -OutputDirectory $outputDirectory)
        @($files.Name | Sort-Object) | Should -Be @('_CON.tar.gz', '_LPT1.backup.txt')
        @($files | Where-Object { $_.DirectoryName -ne (Get-Item -LiteralPath $outputDirectory).FullName }).Count | Should -Be 0
    }

    It 'keeps context attachments, metadata, and encryption in one generated document' {
        $pdfPath = Join-Path $TestDrive 'encrypted-attachment.pdf'
        $attachmentPath = Join-Path $TestDrive 'encrypted-payload.txt'
        Set-Content -Path $attachmentPath -Value 'Encrypted attachment payload' -NoNewline

        New-OfficePdf -Path $pdfPath -Password 'open' {
            PdfAttachment -Path $attachmentPath -Name 'encrypted-payload.txt' -MimeType 'text/plain'
            Set-OfficePdfDocumentProperty -Title 'Encrypted attachment report'
            PdfParagraph 'Encrypted document content'
        } | Out-Null

        { Get-OfficePdfAttachment -Path $pdfPath } | Should -Throw
        (Get-OfficePdfDiagnostic -Type Preflight -Path $pdfPath -Password 'open').CanRead | Should -BeTrue
        (Get-OfficePdfAttachment -Path $pdfPath -Password 'open').FileName | Should -Be 'encrypted-payload.txt'
        ((Get-OfficeDocumentInfo -Detailed -Path $pdfPath -Password 'open').Details).Properties.Title | Should -Be 'Encrypted attachment report'
    }

    It 'always returns the replacement document for explicit attachment rewrites' {
        $pdfPath = Join-Path $TestDrive 'explicit-attachment.pdf'
        $attachmentPath = Join-Path $TestDrive 'explicit-payload.txt'
        Set-Content -Path $attachmentPath -Value 'Explicit attachment payload' -NoNewline
        $document = New-OfficePdf
        PdfParagraph -Document $document 'Explicit attachment document'

        $updated = $document | PdfAttachment -Path $attachmentPath -Name 'explicit-payload.txt' -PassThru
        $updated | Save-OfficePdf -Path $pdfPath | Out-Null

        $updated | Should -BeOfType ($document.GetType())
        (Get-OfficePdfAttachment -Path $pdfPath).FileName | Should -Be 'explicit-payload.txt'
    }

    It 'reports generated PDF compliance readiness' {
        $path = Join-Path $TestDrive 'compliance-draft.pdf'
        New-OfficePdf -Path $path {
            Set-OfficePdfDocumentProperty -Title 'Compliance Draft'
            Set-OfficePdfCompliance -Profile PdfUa1 -Groundwork
            PdfHeading 'Compliance Draft'
            PdfParagraph 'This document can be assessed before saving.'
        } | Out-Null
        $document = Open-OfficePdf -Path $path

        $report = ($document | Test-OfficeDocument -Check Compliance -Options @{ Profile = 'PdfUa1' }).NativeReports[0]
        $report.Profile | Should -Be 'PdfUa1'
        $report.DisplayName | Should -BeLike '*PDF/UA*'
        $report.Requirements.Count | Should -BeGreaterThan 0
    }

    It 'requires artifact-bound external validator evidence for compliance claims' {
        $path = Join-Path $TestDrive 'compliance-proof-draft.pdf'
        New-OfficePdf -Path $path {
            Set-OfficePdfDocumentProperty -Title 'Compliance Proof Draft'
            Set-OfficePdfCompliance -Profile PdfA3B -Groundwork
            PdfParagraph 'Compliance proof combines readiness with external validation evidence.'
        } | Out-Null
        $document = Open-OfficePdf -Path $path

        $result = $document | Test-OfficeDocument -Check Compliance -Options @{ Profile = 'PdfA3B'; Proof = $true }
        $proof = $result.NativeReports[0]

        $result.IsValid | Should -BeFalse
        @($result.Diagnostics | Where-Object Code -EQ 'Pdf.ExternalValidation').Count | Should -BeGreaterThan 0
        $proof.Profile | Should -Be 'PdfA3B'
        $proof.RequiresExternalValidation | Should -BeTrue
        $proof.ProofStatus | Should -Be 'MissingExternalValidation'
        $proof.CanClaimConformance | Should -BeFalse

        $reported = [OfficeIMO.Pdf.PdfExternalValidationResult]::Passed('VeraPdf', 'veraPDF', 'caller reported veraPDF passed', 'PDF/A-3b')
        $unbound = ($document | Test-OfficeDocument -Check Compliance -Options @{ Profile = 'PdfA3B'; ExternalValidationResults = @($reported) }).NativeReports[0]
        $unbound.PassedExternalValidationCount | Should -Be 0
        $unbound.ExternalValidations[0].HasArtifactBinding | Should -BeFalse
        $unbound.CanClaimConformance | Should -BeFalse

        $artifact = $document.CreateComplianceArtifact($proof.Profile)
        $validation = [OfficeIMO.Pdf.PdfExternalValidationResult]::PassedForArtifact('VeraPdf', 'veraPDF', '1.26.1', 'veraPDF passed', $artifact.ToBytes(), 'PDF/A-3b', $null, $null, $null, 0, $null)
        $withEvidence = ($document | Test-OfficeDocument -Check Compliance -Options @{ Profile = 'PdfA3B'; ExternalValidationResults = @($validation) }).NativeReports[0]
        $withEvidence.PassedExternalValidationCount | Should -Be 1
        $withEvidence.HasArtifactEvidence | Should -BeTrue
        $withEvidence.ExternalValidations[0].ArtifactSha256 | Should -Be $withEvidence.ArtifactSha256
    }

    It 'reports a missing veraPDF as an error, never as proof' {
        $path = Join-Path $TestDrive 'compliance-verapdf.pdf'
        New-OfficePdf -Path $path { PdfParagraph 'Checked with veraPDF' } | Out-Null

        $result = Test-OfficeDocument -Path $path -Check Compliance -Options @{ Profile = 'PdfA3B'; VeraPdfPath = (Join-Path $TestDrive 'missing-verapdf') }

        $result.IsValid | Should -BeFalse
        $validation = $result.NativeReports[0].ExternalValidations[0]
        $validation.Status | Should -Be 'Error'
        $validation.Diagnostic | Should -BeLike 'veraPDF was not found at *missing-verapdf.'
    }

    It 'gets font diagnostics as pipeline-friendly objects' {
        (Get-Command Get-OfficePdfFont).Parameters.Keys | Should -Contain 'NeedsReview'
        $pdfPath = Join-Path $TestDrive 'font-diagnostics.pdf'

        New-OfficePdf -Path $pdfPath {
            PdfParagraph 'Font diagnostic readback'
        } | Out-Null

        $fonts = @(Get-OfficePdfFont -Path $pdfPath)
        $fonts.Count | Should -BeGreaterThan 0
        $fonts[0].PSObject.Properties.Name | Should -Contain 'RepairReadiness'
        $fonts[0].PSObject.Properties.Name | Should -Contain 'HasToUnicodeMap'
    }

    It 'gets annotation readback with action filters' {
        (Get-Command Get-OfficePdfAnnotation).Parameters.Keys | Should -Contain 'WithAction'
        Get-Command Set-OfficePdfAnnotation | Should -Not -BeNullOrEmpty
        Get-Command Remove-OfficePdfAnnotation | Should -Not -BeNullOrEmpty
        $pdfPath = Join-Path $TestDrive 'annotations.pdf'
        $updatedPath = Join-Path $TestDrive 'annotations-updated.pdf'
        $removedPath = Join-Path $TestDrive 'annotations-removed.pdf'
        @'
%PDF-1.7
1 0 obj
<< /Type /Catalog /Pages 2 0 R >>
endobj
2 0 obj
<< /Type /Pages /Count 1 /Kids [3 0 R] >>
endobj
3 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Annots [4 0 R] >>
endobj
4 0 obj
<< /Type /Annot /Subtype /Text /Rect [20 20 40 40] /Contents (Review note) /AA << /E << /S /Launch /F (tool.exe) >> >> >>
endobj
trailer
<< /Root 1 0 R /Size 5 >>
startxref
123
%%EOF
'@ | Set-Content -Path $pdfPath -NoNewline -Encoding Ascii

        $annotations = @(Get-OfficePdfAnnotation -Path $pdfPath -Subtype Text -WithAction)
        $annotations.Count | Should -Be 1
        $annotations[0].Contents | Should -Be 'Review note'
        $annotations[0].HasAdditionalActions | Should -BeTrue

        @'
%PDF-1.7
1 0 obj
<< /Type /Catalog /Pages 2 0 R >>
endobj
2 0 obj
<< /Type /Pages /Count 1 /Kids [3 0 R] >>
endobj
3 0 obj
<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Annots [4 0 R] >>
endobj
4 0 obj
<< /Type /Annot /Subtype /Text /Rect [20 20 40 40] /Contents (Editable note) >>
endobj
trailer
<< /Root 1 0 R /Size 5 >>
startxref
123
%%EOF
'@ | Set-Content -Path $pdfPath -NoNewline -Encoding Ascii

        $updateReport = Set-OfficePdfAnnotation -Path $pdfPath -OutputPath $updatedPath -ObjectNumber 4 -Contents 'Updated note' -Title 'Reviewer' -Name 'Note-2' -Color '#0080FF' -RemoveAction -PassThru
        $updateReport.Applied | Should -BeTrue
        $updated = @(Get-OfficePdfAnnotation -Path $updatedPath -Subtype Text)
        $updated.Count | Should -Be 1
        $updated[0].Contents | Should -Be 'Updated note'
        $updated[0].Title | Should -Be 'Reviewer'
        $updated[0].Name | Should -Be 'Note-2'
        $updated[0].HasAdditionalActions | Should -BeFalse

        $removeReport = Remove-OfficePdfAnnotation -Path $updatedPath -OutputPath $removedPath -Subtype Text -PassThru
        $removeReport.Applied | Should -BeTrue
        @(Get-OfficePdfAnnotation -Path $removedPath -Subtype Text).Count | Should -Be 0
    }

    It 'configures PDF/A-4 and PDF/UA-2 groundwork through compliance profiles' {
        $pdfA4Path = Join-Path $TestDrive 'pdfa4.pdf'
        $pdfUa2Path = Join-Path $TestDrive 'pdfua2.pdf'

        New-OfficePdf -Path $pdfA4Path {
            Set-OfficePdfCompliance -Profile PdfA4F -Groundwork -Language 'en-US'
            Set-OfficePdfDocumentProperty -Title 'PDF/A-4F Draft'
            PdfParagraph 'PDF/A-4F groundwork from PowerShell.'
        } | Out-Null

        New-OfficePdf -Path $pdfUa2Path {
            Set-OfficePdfCompliance -Profile PdfUa2 -Groundwork -Language 'en-US'
            Set-OfficePdfDocumentProperty -Title 'PDF/UA-2 Draft'
            PdfHeading 'PDF/UA-2 Draft'
            PdfParagraph 'PDF/UA-2 groundwork from PowerShell.'
        } | Out-Null

        $pdfA4Info = (Get-OfficeDocumentInfo -Detailed -Path $pdfA4Path).Details
        $pdfUa2Info = (Get-OfficeDocumentInfo -Detailed -Path $pdfUa2Path).Details
        $pdfA4Report = (Test-OfficeDocument -Path $pdfA4Path -Check Compliance -Options @{ Profile = 'PdfA4F' }).NativeReports[0]
        $pdfUa2Report = (Test-OfficeDocument -Path $pdfUa2Path -Check Compliance -Options @{ Profile = 'PdfUa2' }).NativeReports[0]

        $pdfA4Info.HeaderVersion | Should -Be '2.0'
        $pdfA4Info.IsPdf20OrLater | Should -BeTrue
        $pdfA4Report.FindRequirement('readback-pdfa-identification').Status | Should -Be 'Satisfied'
        $pdfA4Report.FindRequirement('readback-output-intent').Status | Should -Be 'Satisfied'

        $pdfUa2Info.HeaderVersion | Should -Be '2.0'
        $pdfUa2Info.TaggedContent.HasDocumentStructureElement | Should -BeTrue
        $pdfUa2Info.TaggedContent.MarkedContentReferenceCount | Should -BeGreaterThan 0
        $pdfUa2Report.FindRequirement('readback-pdfua-identification').Status | Should -Be 'Satisfied'
        $pdfUa2Report.FindRequirement('readback-structure-element-count').Status | Should -Be 'Satisfied'
        $pdfUa2Report.FindRequirement('readback-marked-content-references').Status | Should -Be 'Satisfied'
        $pdfUa2Report.FindRequirement('pdfua-validation').Status | Should -Be 'Unsupported'
    }

    It 'reports saved PDF compliance readback evidence by path' {
        $pdfPath = Join-Path $TestDrive 'pdfua-readback.pdf'

        New-OfficePdf -Path $pdfPath {
            Set-OfficePdfCompliance -Profile PdfUa1 -Groundwork -Language 'en-US'
            Set-OfficePdfDocumentProperty -Title 'Readback PDF/UA' -Author 'PSWriteOffice'
            PdfHeading 'Readback PDF/UA'
            PdfParagraph 'Saved PDF compliance readback evidence'
        } | Out-Null

        $report = (Test-OfficeDocument -Path $pdfPath -Check Compliance -Options @{ Profile = 'PdfUa1' }).NativeReports[0]

        $report.Profile | Should -Be 'PdfUa1'
        $report.FindRequirement('readback-pdfua-identification').Status | Should -Be 'Satisfied'
        $report.FindRequirement('readback-document-title').Status | Should -Be 'Satisfied'
        $report.FindRequirement('readback-marked-catalog').Status | Should -Be 'Satisfied'
        $report.FindRequirement('pdfua-validation').Status | Should -Be 'Unsupported'
    }

    It 'checks saved PDFs against the PDF/UA-1 Matterhorn conditions by path' {
        $taggedPath = Join-Path $TestDrive 'accessibility-tagged.pdf'
        $plainPath = Join-Path $TestDrive 'accessibility-plain.pdf'
        New-OfficePdf -Path $taggedPath {
            Set-OfficePdfCompliance -Profile PdfUa1 -Groundwork -Language 'en-US'
            Set-OfficePdfDocumentProperty -Title 'Tagged accessibility check' -Author 'PSWriteOffice'
            PdfHeading 'Tagged accessibility check'
            PdfParagraph 'Tagged content'
        } | Out-Null
        New-OfficePdf -Path $plainPath {
            PdfParagraph 'Untagged content'
        } | Out-Null

        $reports = @(Get-ChildItem -LiteralPath $taggedPath, $plainPath | Test-OfficeDocument -Check Accessibility)

        $reports.Count | Should -Be 2
        $tagged = $reports[0].NativeReports | Where-Object { $_ -is [OfficeIMO.Pdf.PdfAccessibilityReport] }
        ($tagged.Conditions | Where-Object { $_.Condition.ConditionId -eq 'UA1:7.1-11' }).Status | Should -Be 'Passed'
        @($tagged.ManualReviewConditions).Count | Should -BeGreaterThan 0
        $untagged = @($reports[1].Diagnostics | Where-Object Code -EQ 'Pdf.Accessibility.01-005')
        $untagged.Count | Should -Be 1
        $untagged[0].Location | Should -BeLike 'page 1*'
        $reports[1].IsValid | Should -BeFalse
    }

}
