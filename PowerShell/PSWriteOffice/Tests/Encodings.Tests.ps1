Describe 'Text encoding parameters' {
    BeforeAll {
        $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) { $env:PSWRITEOFFICE_MODULE_MANIFEST } else { Join-Path $PSScriptRoot '../PSWriteOffice.psd1' }
        Import-Module $moduleManifest -Global -ErrorAction Stop
        $script:Rows = [pscustomobject]@{ City = 'Gda' + [char]0x144 + 'sk' }
    }

    It 'writes and reads CSV with -Encoding <Name>' -TestCases @(
        @{ Name = 'utf8'; Start = '67' }
        @{ Name = 'utf-8'; Start = '67' }
        @{ Name = 'utf8BOM'; Start = '239,187,191' }
        @{ Name = 'unicode'; Start = '255,254' }
        @{ Name = 65001; Start = '67' }
        @{ Name = [Text.Encoding]::BigEndianUnicode; Start = '254,255' }
    ) {
        param($Name, $Start)
        $path = Join-Path $TestDrive 'city.csv'
        $script:Rows | Export-OfficeCsv -Path $path -Encoding $Name
        $bytes = [IO.File]::ReadAllBytes($path)
        $bytes[0..(($Start -split ',').Count - 1)] -join ',' | Should -Be $Start
        (Import-OfficeCsv -Path $path -Encoding $Name).City | Should -BeExactly $script:Rows.City
    }

    It 'takes the same names on <Command> -<Parameter>' -TestCases @(
        @{ Command = 'ConvertTo-OfficeCompressedData'; Parameter = 'Encoding' }
        @{ Command = 'ConvertFrom-OfficeCompressedData'; Parameter = 'Encoding' }
        @{ Command = 'Export-OfficeCsv'; Parameter = 'Encoding' }
        @{ Command = 'Get-OfficeArchiveEntryContent'; Parameter = 'Encoding' }
        @{ Command = 'Import-OfficeCsv'; Parameter = 'Encoding' }
        @{ Command = 'New-OfficeDocumentReaderOptions'; Parameter = 'Encoding' }
        @{ Command = 'New-OfficeEmailStoreReaderOptions'; Parameter = 'PasswordEncoding' }
        @{ Command = 'New-OfficeTextPdfOptions'; Parameter = 'Encoding' }
        @{ Command = 'Set-OfficeArchiveEntry'; Parameter = 'Encoding' }
    ) {
        param($Command, $Parameter)
        $definition = (Get-Command $Command).Parameters[$Parameter]
        $definition.ParameterType | Should -Be ([Text.Encoding])
        $definition.Attributes.TypeId.Name | Should -Contain 'OfficeEncodingTransformationAttribute'
    }

    It 'names an unknown encoding' {
        { $script:Rows | Export-OfficeCsv -Path (Join-Path $TestDrive 'bad.csv') -Encoding nothing } | Should -Throw '*encoding: nothing*'
    }
}
