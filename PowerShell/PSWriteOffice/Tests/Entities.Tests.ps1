BeforeAll {
    $manifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) { $env:PSWRITEOFFICE_MODULE_MANIFEST } else { Join-Path $PSScriptRoot '../PSWriteOffice.psd1' }
    Import-Module $manifest -Global -ErrorAction Stop
}

Describe 'Entity commands' {
    It 'checks a field without exposing the supplied or normalized identifier by default' {
        $scheme = Get-OfficeEntityScheme -Country PL -Kind NationalId
        $scheme.Id | Should -Contain 'PL.PESEL'
        $checked = '44051401359' | Test-OfficeEntity -Scheme PL.PESEL
        $checked.IsValid | Should -BeTrue
        ($checked | ConvertTo-Json -Depth 8) | Should -Not -Match '44051401359'
        (Test-OfficeEntity -Scheme PL.PESEL -Value '44051401358').IsValid | Should -BeFalse
        (Test-OfficeEntity -Scheme PL.PESEL -Value '44051401359' -IncludeValue).Normalized | Should -Be '44051401359'
        Test-OfficeEntity -Scheme PL.PESEL -Value '44051401358' -Quiet | Should -BeExactly $false
        { Test-OfficeEntity -Scheme PL.PESEL -Value '44051401359' -Quiet -IncludeValue } | Should -Throw -ErrorId 'AmbiguousParameterSet,*'
    }

    It 'finds document and text matches and discloses a value only on request' {
        $source = Join-Path $TestDrive 'records[1].docx'
        New-OfficeWord -Path $source { WordSection { WordParagraph -Text 'PESEL: 44051401359' } } | Out-Null
        $found = Find-OfficeEntity -LiteralPath $source -Kind NationalId
        $found.Scheme | Should -Be 'PL.PESEL'
        ($found | ConvertTo-Json -Depth 8) | Should -Not -Match '44051401359'
        ('PESEL: 44051401359' | Find-OfficeEntity -Scheme PL.PESEL -IncludeValue).Value | Should -Be '44051401359'
    }

    It 'reports an unreadable document and searches the remaining files unless Stop is requested' {
        $bad = Join-Path $TestDrive 'broken.docx'
        $good = Join-Path $TestDrive 'records.txt'
        [IO.File]::WriteAllText($bad, 'Invalid document')
        [IO.File]::WriteAllText($good, 'PESEL: 44051401359')
        $found = Find-OfficeEntity -LiteralPath $bad, $good -Scheme PL.PESEL -ErrorAction SilentlyContinue -ErrorVariable readErrors
        $readErrors[0].FullyQualifiedErrorId | Should -Match '^input-unreadable,'
        $readErrors[0].TargetObject | Should -Be $bad
        $found.Path | Should -Be $good
        $found.Scheme | Should -Be 'PL.PESEL'
        { Find-OfficeEntity -Path $bad, $good -ErrorAction Stop } | Should -Throw -ErrorId 'input-unreadable,*'
    }

    It 'finds and masks a spaced <scheme> under its own label' -TestCases @(
        @{ scheme = 'PL.PASSPORT'; label = 'Polish passport'; number = 'ZS4 001107' }
        @{ scheme = 'PL.IDCARD'; label = 'Polish identity card'; number = 'ABA 300000' }
    ) {
        param($scheme, $label, $number)
        $text = "$($label): $number"
        $match = Find-OfficeEntity -Text $text -Entity $scheme -IncludeValue
        $match.Value | Should -Be $number
        $match.Scheme | Should -Be $scheme
        (Protect-OfficeText -Text $text -Entity $scheme) | Should -Not -Match ([regex]::Escape($number))
    }

    It 'masks selected identifiers and rejects misspelled selectors' {
        $masked = 'NIP: 5260001246 person@example.org' | Protect-OfficeText -Entity PL.NIP
        $masked | Should -Not -Match '5260001246'
        $masked | Should -Match 'person@example.org'
        { Protect-OfficeText -Text 'abc' -Entity UnknownScheme } | Should -Throw
    }
}
