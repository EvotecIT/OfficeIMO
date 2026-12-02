BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Archive member selection' {
    It 'rejects an empty selection before publishing any files' {
        $file = Join-Path $TestDrive 'member.txt'
        [IO.File]::WriteAllText($file, 'archive member')
        $archive = Join-Path $TestDrive 'documents.zip'
        Compress-Archive -LiteralPath $file -DestinationPath $archive -ErrorAction Stop

        $selected = Join-Path $TestDrive 'selected'
        $result = Expand-OfficeArchive -LiteralPath $archive -Destination $selected -Entry 'member.txt' -ErrorAction Stop
        $result.Files.RelativePath | Should -Be 'member.txt'

        $empty = Join-Path $TestDrive 'empty-selection'
        { Expand-OfficeArchive -LiteralPath $archive -Destination $empty -Entry @() -ErrorAction Stop } |
            Should -Throw -ExceptionType ([System.Management.Automation.ParameterBindingException])
        Test-Path -LiteralPath $empty | Should -BeFalse
    }
}
