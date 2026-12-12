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
    }

    It 'finds document and text matches and discloses a value only on request' {
        $source = Join-Path $TestDrive 'records[1].docx'
        New-OfficeWord -Path $source { WordSection { WordParagraph -Text 'PESEL: 44051401359' } } | Out-Null
        $found = Find-OfficeEntity -LiteralPath $source -Kind NationalId
        $found.Scheme | Should -Be 'PL.PESEL'
        ($found | ConvertTo-Json -Depth 8) | Should -Not -Match '44051401359'
        ('PESEL: 44051401359' | Find-OfficeEntity -Scheme PL.PESEL -IncludeValue).Value | Should -Be '44051401359'
    }

    It 'masks selected identifiers and rejects misspelled selectors' {
        $masked = 'NIP: 5260001246 person@example.org' | Protect-OfficeText -Entity PL.NIP
        $masked | Should -Not -Match '5260001246'
        $masked | Should -Match 'person@example.org'
        { Protect-OfficeText -Text 'abc' -Entity UnknownScheme } | Should -Throw
    }
}
