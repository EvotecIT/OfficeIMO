Describe 'Inputs that share an output name' {
    BeforeAll {
        $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) { $env:PSWRITEOFFICE_MODULE_MANIFEST } else { Join-Path $PSScriptRoot '../PSWriteOffice.psd1' }
        Import-Module $moduleManifest -Global -ErrorAction Stop
        $script:north = Join-Path $TestDrive 'north'
        $script:south = Join-Path $TestDrive 'south'
        foreach ($folder in $north, $south) {
            New-Item -ItemType Directory -Path $folder | Out-Null
            New-OfficePdf -Path (Join-Path $folder 'report.pdf') {
                PdfParagraph "From $folder"
                PdfPageBreak
                PdfParagraph 'Page two'
            } | Out-Null
            Set-Content -LiteralPath (Join-Path $folder 'notes.txt') -Value "From $folder"
        }
        $script:pdfs = (Join-Path $north 'report.pdf'), (Join-Path $south 'report.pdf')
        $script:notes = (Join-Path $north 'notes.txt'), (Join-Path $south 'notes.txt')
    }

    It 'refuses to <Name> before anything is written and names both inputs' -TestCases @(
        @{ Name = 'split'; Run = { param($out) Split-OfficeDocument -Path $pdfs -OutputDirectory $out } }
        @{ Name = 'split with one prefix'; Run = { param($out) Split-OfficeDocument -Path $pdfs -Prefix part -OutputDirectory $out } }
        @{ Name = 'export images'; Run = { param($out) Export-OfficeDocumentImage -Path $pdfs -Format Svg -OutputDirectory $out } }
    ) {
        param($Run)
        $out = Join-Path $TestDrive ([guid]::NewGuid())
        $failure = { & $Run $out } | Should -Throw -PassThru
        $failure.Exception.Message | Should -BeLike "*$($pdfs[0])*$($pdfs[1])*AutoRename*"
        Test-Path -LiteralPath $out | Should -BeFalse
    }

    It 'numbers the whole set of an input with AutoRename and reports the real names' {
        $out = Join-Path $TestDrive 'split-renamed'
        $first = @(Split-OfficeDocument -Path $pdfs -OutputDirectory $out -AutoRename)
        ($first.Name | Sort-Object) -join '|' | Should -Be ((@('report-1.pdf', 'report-2.pdf', 'report (1)-1.pdf', 'report (1)-2.pdf') | Sort-Object) -join '|')
        $again = @(Split-OfficeDocument -Path $pdfs[0] -OutputDirectory $out -AutoRename)
        ($again.Name | Sort-Object) -join '|' | Should -Be 'report (2)-1.pdf|report (2)-2.pdf'

        $images = @(Export-OfficeDocumentImage -PassThru -Path $pdfs -Format Svg -OutputDirectory (Join-Path $TestDrive 'images-renamed') -AutoRename)
        @($images.OutputPath | Sort-Object -Unique).Count | Should -Be 4
        $images.OutputPath | ForEach-Object { Test-Path -LiteralPath $_ | Should -BeTrue }
    }

    It 'does not let a split part replace another selected document' {
        $folder = Join-Path $TestDrive 'split-sources'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $source = Join-Path $folder 'report.pdf'
        $other = Join-Path $folder 'report-1.pdf'
        Copy-Item -LiteralPath $pdfs[0] -Destination $source
        Copy-Item -LiteralPath $pdfs[1] -Destination $other
        $before = (Get-FileHash -LiteralPath $other).Hash

        Split-OfficeDocument -Path $source, $other -OutputDirectory $folder -ErrorAction SilentlyContinue -ErrorVariable failure | Out-Null
        "$failure" | Should -BeLike '*would overwrite an input document*report-1.pdf*'
        (Get-FileHash -LiteralPath $other).Hash | Should -Be $before
    }

    It 'does not let a split part replace a document selected through a link' {
        $folder = Join-Path $TestDrive 'split-links'
        New-Item -ItemType Directory -Path $folder | Out-Null
        $target = Join-Path $folder 'report-1.pdf'
        Copy-Item -LiteralPath $pdfs[0] -Destination $target
        $link = Join-Path $folder 'report.pdf'
        try { New-Item -ItemType SymbolicLink -Path $link -Target $target -ErrorAction Stop | Out-Null }
        catch { Set-ItResult -Skipped -Because 'this account cannot create symbolic links'; return }
        $before = (Get-FileHash -LiteralPath $target).Hash

        Split-OfficeDocument -Path $link -OutputDirectory $folder -ErrorAction SilentlyContinue -ErrorVariable failure | Out-Null
        "$failure" | Should -BeLike '*would overwrite an input document*report-1.pdf*'
        (Get-FileHash -LiteralPath $target).Hash | Should -Be $before
    }

    It 'gives a conversion plan and its run the same answer' {
        $out = Join-Path $TestDrive 'converted'
        $plan = Convert-OfficeDocument -Path $notes -To Pdf -OutputDirectory $out -Plan -ErrorAction SilentlyContinue
        $plan.CanRun | Should -BeFalse
        Convert-OfficeDocument -Path $notes -To Pdf -OutputDirectory $out -ErrorAction SilentlyContinue -ErrorVariable failure | Out-Null
        "$($failure[0])" | Should -BeLike "*$($notes[0])*$($notes[1])*"
        Test-Path -LiteralPath $out | Should -BeFalse

        $plan = Convert-OfficeDocument -Path $notes -To Pdf -OutputDirectory $out -AutoRename -Plan
        $results = @(Convert-OfficeDocument -Path $notes -To Pdf -OutputDirectory $out -AutoRename)
        ($results.OutputPath | Sort-Object) -join '|' | Should -Be (($plan.Items.OutputPath | Sort-Object) -join '|')
    }
}
