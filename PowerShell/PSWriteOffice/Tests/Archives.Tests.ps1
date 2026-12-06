BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
    $archiveFixtures = Join-Path $PSScriptRoot '../../../Sources/OfficeIMO.Archives.Tests/Fixtures'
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

Describe 'Ordered archive volumes' {
    It 'binds an explicit ZIP format and intersects named entries with caller options' {
        $parts = 1..5 | ForEach-Object {
            Join-Path $archiveFixtures ('IndependentZipVolumePrefix/native-byte/bytes.zip.{0:d3}' -f $_)
        }
        $inventory = Get-Item -LiteralPath $parts[0] |
            Get-OfficeArchive -AdditionalVolume $parts[1..4] -VolumeFormat Zip -ErrorAction Stop
        ($inventory.RawName -join ',') | Should -Be 'large.bin,late.bin'

        $verified = Get-OfficeArchive -LiteralPath $parts[0] -AdditionalVolume $parts[1..4] -VolumeFormat Zip -Verify -Ordinal 1 -ErrorAction Stop
        $verified.Entry.RawName | Should -Be 'late.bin'
        $verified.Status.ToString() | Should -Be 'Verified'

        $destination = Join-Path $TestDrive 'split-zip'
        $extract = @{
            LiteralPath      = $parts[0]
            AdditionalVolume = $parts[1..4]
            VolumeFormat    = 'Zip'
            Destination     = $destination
            Entry           = 'large.bin', 'late.bin'
            ErrorAction     = 'Stop'
        }
        Expand-OfficeArchive @extract -WhatIf
        Test-Path -LiteralPath $destination | Should -BeFalse

        $optionsType = (Get-Command Expand-OfficeArchive).Parameters['Options'].ParameterType
        $options = [Activator]::CreateInstance($optionsType)
        $options.IncludeFile = [Func[string, bool]] { param($path) $path -ne 'large.bin' }
        $result = Expand-OfficeArchive @extract -Options $options
        $result.Files.RelativePath | Should -Be 'late.bin'
        $options.IncludeFile.Invoke('unrelated.txt') | Should -BeTrue
        $member = Join-Path $destination 'late.bin'
        (Get-FileHash -LiteralPath $member -Algorithm SHA256).Hash |
            Should -Be '25534EC8163182716FD13AA5D729EC9CAA21F6A9AFF3E79B7ADBDE89F6D52A51'
    }

    It 'keeps RAR5 as the default for multiple paths' {
        $parts = 1..3 | ForEach-Object {
            Join-Path $archiveFixtures "IndependentRar5/split-crc.part$_.rar"
        }
        $verified = Get-OfficeArchive -LiteralPath $parts[0] -AdditionalVolume $parts[1..2] -Verify -Ordinal 0 -ErrorAction Stop
        $verified.Entry.RawName | Should -Be 'piece.bin'
        $verified.Status.ToString() | Should -Be 'Verified'
    }
}
