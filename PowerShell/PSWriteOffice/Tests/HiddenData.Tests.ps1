BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '..\PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop

    function New-ReviewedProposal([string] $Path) {
        $document = New-OfficeWord -Path $Path
        $document.AddParagraph('Proposal for the client.').AddComment('Jane Reviewer', 'JR', 'Check the price.') | Out-Null
        Set-OfficeWordDocumentProperty -Document $document -Name Creator -Value 'Jane Reviewer'
        Save-OfficeWord -Document $document
    }
}

Describe 'Hidden-data commands' {
    It 'reports hidden data through Get-OfficeDocumentInfo without changing the file' {
        $proposal = Join-Path $TestDrive 'inspect.docx'
        New-ReviewedProposal $proposal
        $hash = (Get-FileHash -LiteralPath $proposal).Hash

        $report = (Get-ChildItem -LiteralPath $proposal | Get-OfficeDocumentInfo -HiddenData).HiddenData

        $report.Changed | Should -BeFalse
        @($report.Findings | Where-Object Kind -EQ 'Comments').Count | Should -Be 1
        @($report.Findings | Where-Object Outcome -NE 'Found').Count | Should -Be 0
        (Get-OfficeDocumentInfo -Path $proposal).HiddenData | Should -BeNullOrEmpty
        (Get-FileHash -LiteralPath $proposal).Hash | Should -Be $hash
    }

    It 'writes a cleaned copy beside the input, keeps it with NoClobber and leaves the input alone' {
        $proposal = Join-Path $TestDrive 'remove.docx'
        $cleaned = Join-Path $TestDrive 'remove.cleaned.docx'
        New-ReviewedProposal $proposal
        $hash = (Get-FileHash -LiteralPath $proposal).Hash

        Remove-OfficeHiddenData -Path $proposal -WhatIf
        Test-Path -LiteralPath $cleaned | Should -BeFalse

        $report = Remove-OfficeHiddenData -Path $proposal
        $report.OutputPath | Should -Be $cleaned
        $report.Changed | Should -BeTrue
        (Get-OfficeDocumentInfo -LiteralPath $cleaned -HiddenData).HiddenData.Findings.Count | Should -Be 0
        (Get-FileHash -LiteralPath $proposal).Hash | Should -Be $hash

        $written = (Get-Item -LiteralPath $cleaned).LastWriteTimeUtc
        Remove-OfficeHiddenData -Path $proposal -NoClobber -ErrorAction SilentlyContinue -ErrorVariable refused | Should -BeNullOrEmpty
        $refused[0].FullyQualifiedErrorId | Should -BeLike 'hidden-data-output-rejected*'
        (Get-Item -LiteralPath $cleaned).LastWriteTimeUtc | Should -Be $written
        (Remove-OfficeHiddenData -Path $proposal).OutputPath | Should -Be $cleaned
    }

    It 'removes only the categories New-OfficeHiddenDataOptions selects' {
        $proposal = Join-Path $TestDrive 'selected.docx'
        $copy = Join-Path $TestDrive 'selected-shared.docx'
        New-ReviewedProposal $proposal

        $report = Remove-OfficeHiddenData -Path $proposal -OutputPath $copy -Options (New-OfficeHiddenDataOptions -Kind Comments)

        @($report.Findings | Where-Object Kind -EQ 'Comments').Outcome | Should -Be 'Removed'
        $author = @($report.Findings | Where-Object { $_.Kind -eq 'DocumentProperties' -and $_.Value -eq 'Jane Reviewer' })
        $author.Outcome | Should -Be 'Retained'
        $author.Reason | Should -Be 'NotSelected'
        $remaining = (Get-OfficeDocumentInfo -LiteralPath $copy -HiddenData).HiddenData.Kinds.ToString() -split ', '
        $remaining | Should -Not -Contain 'Comments'
        $remaining | Should -Contain 'DocumentProperties'
    }
}
