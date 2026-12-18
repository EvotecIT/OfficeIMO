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
        $result = Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $selected -Entry 'member.txt' -ErrorAction Stop
        $result.Files.RelativePath | Should -Be 'member.txt'

        $empty = Join-Path $TestDrive 'empty-selection'
        { Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $empty -Entry @() -ErrorAction Stop } |
            Should -Throw -ExceptionType ([System.Management.Automation.ParameterBindingException])
        Test-Path -LiteralPath $empty | Should -BeFalse
    }
}

Describe 'Ordered archive volumes' {
    It 'detects split ZIP volumes and intersects named entries with caller options' {
        $parts = 1..5 | ForEach-Object {
            Join-Path $archiveFixtures ('IndependentZipVolumePrefix/native-byte/bytes.zip.{0:d3}' -f $_)
        }
        $inventory = Get-Item -LiteralPath $parts[0] |
            Get-OfficeArchiveEntry -AdditionalVolume $parts[1..4] -ErrorAction Stop
        ($inventory.RawName -join ',') | Should -Be 'large.bin,late.bin'
        $summary = Get-OfficeArchive -LiteralPath $parts[0] -AdditionalVolume $parts[1..4] -ErrorAction Stop
        $summary.Format.ToString() | Should -Be 'Zip'
        $summary.VolumeCount | Should -Be 5
        $summary.FileCount | Should -Be 2

        $verified = Get-OfficeArchive -LiteralPath $parts[0] -AdditionalVolume $parts[1..4] -Verify -Ordinal 1 -ErrorAction Stop
        $verified.Entry.RawName | Should -Be 'late.bin'
        $verified.Status.ToString() | Should -Be 'Verified'

        $destination = Join-Path $TestDrive 'split-zip'
        $extract = @{
            LiteralPath      = $parts[0]
            AdditionalVolume = $parts[1..4]
            OutputDirectory = $destination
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

    It 'writes <Name> volumes that read back as one archive' -ForEach @(
        @{ Name = 'split.zip'; First = 'split.z01' }, @{ Name = 'split.tar.gz'; First = 'split.tar.gz.001' }
    ) {
        $payload = Join-Path $TestDrive 'payload.bin'
        $bytes = [byte[]]::new(200000)
        [Random]::new(11).NextBytes($bytes)
        [IO.File]::WriteAllBytes($payload, $bytes)
        $root = Join-Path $TestDrive ([IO.Path]::GetFileNameWithoutExtension($Name))
        New-Item -ItemType Directory -Path $root | Out-Null

        $volumes = @(Compress-OfficeArchive -Path $payload -OutputPath (Join-Path $root $Name) -VolumeSize 64KB -ErrorAction Stop)
        $volumes.Count | Should -BeGreaterThan 2
        $volumes[0].Name | Should -Be $First
        $volumes | ForEach-Object { $_.Length | Should -BeLessOrEqual 64KB }

        $destination = Join-Path $root 'out'
        $volumePaths = @($volumes.FullName)
        Expand-OfficeArchive -LiteralPath $volumePaths[0] -AdditionalVolume $volumePaths[1..($volumePaths.Count - 1)] `
            -OutputDirectory $destination -ErrorAction Stop | Out-Null
        (Get-FileHash -LiteralPath (Join-Path $destination 'payload.bin')).Hash | Should -Be (Get-FileHash -LiteralPath $payload).Hash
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

Describe 'Archive authoring and editing' {
    BeforeAll {
        $source = Join-Path $TestDrive 'source'
        New-Item -ItemType Directory -Path (Join-Path $source 'docs') -Force | Out-Null
        Set-Content -LiteralPath (Join-Path $source 'docs/readme.md') -Value '# Readme' -NoNewline
        Set-Content -LiteralPath (Join-Path $source 'notes.txt') -Value 'notes' -NoNewline
        $extra = Join-Path $TestDrive 'extra.txt'
        Set-Content -LiteralPath $extra -Value 'extra' -NoNewline
    }

    It 'creates <Name> archives from folders and files and reads them back' -ForEach @(
        @{ Name = 'tree.zip' }, @{ Name = 'tree.tar.gz' }, @{ Name = 'tree.7z' }, @{ Name = 'tree.cab' }
    ) {
        $archive = Join-Path $TestDrive $Name
        $created = Compress-OfficeArchive -Path $source, $extra -OutputPath $archive -ErrorAction Stop
        $created.FullName | Should -Be $archive

        $files = Get-OfficeArchiveEntry -LiteralPath $archive -Kind File -ErrorAction Stop
        ($files.Path | Sort-Object) -join ',' | Should -Be 'extra.txt,source/docs/readme.md,source/notes.txt'
        (Get-OfficeArchiveEntry -Path $archive -Entry 'source/*.txt').Path | Should -Be 'source/notes.txt'
        Get-OfficeArchiveEntryContent -LiteralPath $archive -Entry 'source/docs/readme.md' | Should -Be '# Readme'

        { Compress-OfficeArchive -Path $extra -OutputPath $archive -NoClobber -ErrorAction Stop } | Should -Throw
        Get-Item -LiteralPath $extra | Compress-OfficeArchive -OutputPath $archive -ErrorAction Stop | Out-Null
        (Get-OfficeArchiveEntry -Path $archive).Path | Should -Be 'extra.txt'
    }

    It 'creates an LZX cabinet and expands its nested files' {
        $archive = Join-Path $TestDrive 'lz.cab'
        Compress-OfficeArchive -Path $source -OutputPath $archive -CabCompression Lzx -ErrorAction Stop
        [BitConverter]::ToUInt16([IO.File]::ReadAllBytes($archive), 42) | Should -Be 0x0f03
        $output = Join-Path $TestDrive 'expanded-cab'
        Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $output -ErrorAction Stop
        [IO.File]::ReadAllText((Join-Path $output 'source/docs/readme.md')) | Should -Be '# Readme'

        $zip = Join-Path $TestDrive 'invalid.zip'
        { Compress-OfficeArchive -Path $extra -OutputPath $zip -CabCompression Lzx -ErrorAction Stop } | Should -Throw
        Test-Path -LiteralPath $zip | Should -BeFalse
    }

    It 'sets, renames and removes members in place' {
        $archive = Join-Path $TestDrive 'edit.tar'
        Compress-OfficeArchive -Path $source -OutputPath $archive -ErrorAction Stop | Out-Null

        Set-OfficeArchiveEntry -LiteralPath $archive -Entry 'source/notes.txt' -Value 'changed' -ErrorAction Stop
        Set-OfficeArchiveEntry -LiteralPath $archive -Entry 'added.bin' -Value ([byte[]](1, 2, 3)) -ErrorAction Stop
        Set-OfficeArchiveEntry -Path $archive -Entry 'copied.txt' -ContentPath $extra -ErrorAction Stop
        Rename-OfficeArchiveEntry -LiteralPath $archive -Entry 'source/docs/readme.md' -NewName 'README.md' -ErrorAction Stop
        Remove-OfficeArchiveEntry -LiteralPath $archive -Entry 'source/docs' -ErrorAction Stop
        Remove-OfficeArchiveEntry -LiteralPath $archive -Entry 'missing.txt' -WhatIf

        ((Get-OfficeArchiveEntry -LiteralPath $archive).Path | Sort-Object) -join ',' |
            Should -Be 'added.bin,copied.txt,README.md,source,source/notes.txt'
        Get-OfficeArchiveEntryContent -LiteralPath $archive -Entry 'source/notes.txt' | Should -Be 'changed'
        Get-OfficeArchiveEntry -Path $archive -Entry 'copied.txt' | Get-OfficeArchiveEntryContent -Path $archive | Should -Be 'extra'
        $bytes = Get-OfficeArchiveEntryContent -LiteralPath $archive -Entry 'added.bin' -AsByteStream
        $bytes | Should -Be ([byte[]](1, 2, 3))
        { Remove-OfficeArchiveEntry -LiteralPath $archive -Entry 'missing.txt' -ErrorAction Stop } | Should -Throw
    }

    It 'merges into an existing folder only when asked' {
        $archive = Join-Path $TestDrive 'merge.zip'
        Compress-OfficeArchive -Path $extra -OutputPath $archive -ErrorAction Stop | Out-Null
        $destination = Join-Path $TestDrive 'merge'
        New-Item -ItemType Directory -Path $destination | Out-Null
        Set-Content -LiteralPath (Join-Path $destination 'extra.txt') -Value 'local' -NoNewline

        { Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $destination -ErrorAction Stop } | Should -Throw
        $kept = Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $destination -Options @{ FileConflict = 'Skip' } -ErrorAction Stop
        $kept.SkippedFiles | Should -Be 'extra.txt'
        Get-Content -LiteralPath (Join-Path $destination 'extra.txt') -Raw | Should -Be 'local'
        Expand-OfficeArchive -LiteralPath $archive -OutputDirectory $destination -Options @{ FileConflict = 'Overwrite' } -ErrorAction Stop | Out-Null
        Get-Content -LiteralPath (Join-Path $destination 'extra.txt') -Raw | Should -Be 'extra'
    }
}

Describe 'Archive recovery' {
    It 'rebuilds a ZIP whose central directory is gone and keeps an existing file with NoClobber' {
        $file = Join-Path $TestDrive 'kept.txt'
        Set-Content -LiteralPath $file -Value 'kept member' -NoNewline
        $archive = Join-Path $TestDrive 'whole.zip'
        Compress-OfficeArchive -Path $file -OutputPath $archive -ErrorAction Stop | Out-Null
        $bytes = [IO.File]::ReadAllBytes($archive)
        $directory = [BitConverter]::ToInt32($bytes, $bytes.Length - 22 + 16)
        $damaged = Join-Path $TestDrive 'damaged.zip'
        [IO.File]::WriteAllBytes($damaged, $bytes[0..($directory - 1)])

        $original = (Get-FileHash -LiteralPath $damaged).Hash
        { Repair-OfficeArchive -LiteralPath $damaged -OutputPath $damaged -ErrorAction Stop } | Should -Throw '*separate output*'
        (Get-FileHash -LiteralPath $damaged).Hash | Should -Be $original
        $recovered = Join-Path $TestDrive 'recovered.zip'
        $report = Repair-OfficeArchive -LiteralPath $damaged -OutputPath $recovered -ErrorAction Stop
        $report.Members.Path | Should -Be 'kept.txt'
        $report.OutputFormat.ToString() | Should -Be 'Zip'
        Get-OfficeArchiveEntryContent -LiteralPath $recovered -Entry 'kept.txt' | Should -Be 'kept member'
        { Repair-OfficeArchive -LiteralPath $damaged -OutputPath $recovered -NoClobber -ErrorAction Stop } | Should -Throw
        Repair-OfficeArchive -LiteralPath $damaged -OutputPath $recovered -ErrorAction Stop | Out-Null
    }
}

Describe 'Compressed data' {
    It 'round-trips text through <Method>' -ForEach @(
        @{ Method = 'GZip' }, @{ Method = 'Zstandard' }, @{ Method = 'Xz' }, @{ Method = 'Brotli' }
    ) {
        # Non-ASCII text built from code points keeps this file readable by Windows PowerShell 5.1.
        $text = -join [char[]] @(0x7A, 0x61, 0x17C, 0xF3, 0x142, 0x107, 0x20, 0x67, 0x119, 0x15B, 0x6C, 0x105)
        $bytes = ConvertTo-OfficeCompressedData -InputObject $text -Method $Method -ErrorAction Stop
        $bytes.GetType() | Should -Be ([byte[]])
        $from = @{ InputObject = $bytes; AsString = $true; ErrorAction = 'Stop' }
        if ($Method -eq 'Brotli') { $from.Method = 'Brotli' }
        ConvertFrom-OfficeCompressedData @from | Should -Be $text
    }

    It 'gives the same <Method> bytes for any -ThrottleLimit when -PartSize splits the data' -ForEach @(
        @{ Method = 'Xz' }, @{ Method = 'Zstandard' }
    ) {
        $text = (1..40000 | ForEach-Object { "line $_ of the parts check" }) -join "`n"
        $one = ConvertTo-OfficeCompressedData -InputObject $text -Method $Method -PartSize 64KB -ErrorAction Stop
        $four = ConvertTo-OfficeCompressedData -InputObject $text -Method $Method -PartSize 64KB -ThrottleLimit 4 -ErrorAction Stop
        [Convert]::ToBase64String($four) | Should -Be ([Convert]::ToBase64String($one))
        ConvertFrom-OfficeCompressedData -InputObject $four -AsString -ErrorAction Stop | Should -Be $text
    }

    It 'ends Zstandard with a seek table that lists every part with -SeekTable' {
        $text = (1..40000 | ForEach-Object { "line $_ of the seek table check" }) -join "`n"
        $bytes = ConvertTo-OfficeCompressedData -InputObject $text -Method Zstandard -PartSize 64KB -ThrottleLimit 4 -SeekTable -ErrorAction Stop
        # The footer holds the frame count, the checksum flag and the seekable magic number.
        $parts = [Math]::Ceiling([Text.Encoding]::UTF8.GetByteCount($text) / 64KB)
        [BitConverter]::ToUInt32($bytes, $bytes.Length - 9) | Should -Be $parts
        $bytes[$bytes.Length - 5] | Should -Be 0x80
        # 0x8F92EAB1, which PowerShell would read as a negative Int32 literal.
        [BitConverter]::ToUInt32($bytes, $bytes.Length - 4) | Should -Be ([uint32]2408770225)
        ConvertFrom-OfficeCompressedData -InputObject $bytes -AsString -ErrorAction Stop | Should -Be $text
    }

    It 'compresses and decompresses files' {
        $plain = Join-Path $TestDrive 'data.json'
        Set-Content -LiteralPath $plain -Value '{"a":1}' -NoNewline
        ConvertTo-OfficeCompressedData -LiteralPath $plain -OutputPath "$plain.gz" -WhatIf
        Test-Path -LiteralPath "$plain.gz" | Should -BeFalse
        $packed = ConvertTo-OfficeCompressedData -LiteralPath $plain -OutputPath "$plain.gz" -ErrorAction Stop
        $restored = Join-Path $TestDrive 'restored.json'
        ConvertFrom-OfficeCompressedData -LiteralPath $packed.FullName -OutputPath $restored -WhatIf
        Test-Path -LiteralPath $restored | Should -BeFalse
        ConvertFrom-OfficeCompressedData -LiteralPath $packed.FullName -OutputPath $restored -ErrorAction Stop | Out-Null
        Get-Content -LiteralPath $restored -Raw | Should -Be '{"a":1}'
        { ConvertFrom-OfficeCompressedData -LiteralPath $packed.FullName -OutputPath $restored -NoClobber -ErrorAction Stop } | Should -Throw
        { ConvertFrom-OfficeCompressedData -InputObject ([byte[]](1, 2, 3, 4)) -ErrorAction Stop } | Should -Throw
    }

    It 'trains a Zstandard dictionary from sample files and compresses with it' {
        $samples = Join-Path $TestDrive 'samples'
        New-Item -ItemType Directory -Path $samples | Out-Null
        foreach ($index in 1..200) {
            $record = '{"id":' + $index + ',"status":"active","region":"region-' + ($index % 5) + '","notes":"customer requested an invoice copy"}'
            Set-Content -LiteralPath (Join-Path $samples "$index.json") -Value $record -NoNewline
        }
        $saved = Join-Path $TestDrive 'records.dict'
        $dictionary = New-OfficeZstandardDictionary -Path (Join-Path $samples '*.json') -MaxSize 4KB -Id 4242 -OutputPath $saved -ErrorAction Stop
        $dictionary.Id | Should -Be 4242
        # The saved file is an RFC 8878 dictionary: its magic number, then the ID.
        $file = [IO.File]::ReadAllBytes($saved)
        [BitConverter]::ToUInt32($file, 0) | Should -Be 3962610743  # 0xEC30A437
        [BitConverter]::ToUInt32($file, 4) | Should -Be 4242

        $record = '{"id":9001,"status":"active","region":"region-3","notes":"customer requested an invoice copy"}'
        $plain = ConvertTo-OfficeCompressedData -InputObject $record -Method Zstandard -ErrorAction Stop
        $small = ConvertTo-OfficeCompressedData -InputObject $record -Method Zstandard -ZstandardDictionary $dictionary -ErrorAction Stop
        $small.Length | Should -BeLessThan $plain.Length
        ConvertFrom-OfficeCompressedData -InputObject $small -AsString -ZstandardDictionary $dictionary -ErrorAction Stop |
            Should -Be $record
        ConvertFrom-OfficeCompressedData -InputObject $small -AsString -ZstandardDictionary $saved -ErrorAction Stop | Should -Be $record
        $fromFile = ConvertTo-OfficeCompressedData -InputObject $record -Method Zstandard -ZstandardDictionary $saved -ErrorAction Stop
        [Convert]::ToBase64String($fromFile) | Should -Be ([Convert]::ToBase64String($small))
        { ConvertFrom-OfficeCompressedData -InputObject $small -ErrorAction Stop } | Should -Throw
    }
}
