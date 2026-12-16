BeforeAll {
    $ModuleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        $sourceRoot = Join-Path (Join-Path (Join-Path $PSScriptRoot '..') 'Sources') 'PSWriteOffice'

        if (-not $env:PSWRITEOFFICE_USE_DEVELOPMENT_BINARIES) {
            $env:PSWRITEOFFICE_USE_DEVELOPMENT_BINARIES = 'true'
        }

        if (-not $env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION) {
            $releasePath = Join-Path (Join-Path $sourceRoot 'bin') 'Release'
            $env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION = if (Test-Path $releasePath) { 'Release' } else { 'Debug' }
        }

        Join-Path (Join-Path $PSScriptRoot '..') 'PSWriteOffice.psd1'
    }
    Import-Module $ModuleManifest -Global -ErrorAction Stop

    function Join-TomlLines([string] $NewLine, [string[]] $Lines) { ($Lines -join $NewLine) + $NewLine }
}

Describe 'TOML document commands' {
    It 'reports case collisions and preserves both keys as a dictionary' {
        $text = "Foo = 1`nfoo = 2"
        { $text | ConvertFrom-OfficeToml -ErrorAction Stop } | Should -Throw '*AsHashtable*'
        $map = $text | ConvertFrom-OfficeToml -AsHashtable
        $map['Foo'] | Should -Be 1
        $map['foo'] | Should -Be 2
    }

    It 'keeps the untrusted nesting ceiling when Depth is higher' {
        $deep = 'a = ' + ('[' * 70) + '1' + (']' * 70)
        { $deep | ConvertFrom-OfficeToml -Depth 128 } | Should -Not -Throw
        { $deep | ConvertFrom-OfficeToml -Depth 128 -Untrusted -ErrorAction Stop } | Should -Throw -ErrorId 'toml-Toml.Limit.Exceeded,*'
        $path = Join-Path $TestDrive 'deep.toml'
        [System.IO.File]::WriteAllText($path, $deep)
        { Import-OfficeToml -Path $path -Depth 128 -Untrusted -ErrorAction Stop } | Should -Throw -ErrorId 'toml-Toml.Limit.Exceeded,*'
    }

    It 'preserves TOML offsets outside the CLR range' {
        $data = 'date = 2000-01-01T00:00:00+15:00' | ConvertFrom-OfficeToml
        $data.date.ToString() | Should -BeExactly '2000-01-01T00:00:00+15:00'
        ($data | ConvertTo-OfficeToml) | Should -Match '2000-01-01T00:00:00\+15:00'
    }

    It 'saves an edit inside an Open block and keeps every other byte, including CRLF, comments and spelling' {
        $path = Join-Path $TestDrive 'Cargo.toml'
        $lines = @(
            '# Crate manifest'
            '[package]'
            'name    = "core"   # crate name'
            'version = "0.3.0"'
            'flags   = 0xFF'
            ''
            '[dependencies]'
            "serde = { version = '1', features = ['derive'] }"
        )
        [IO.File]::WriteAllText($path, (Join-TomlLines "`r`n" $lines))

        Open-OfficeToml -Path $path {
            Set-OfficeTomlNode -Select 'package.version' -Value '0.4.0'
            Set-OfficeTomlNode -Select 'package.flags' -Value 255
        }

        $lines[3] = 'version = "0.4.0"'
        [IO.File]::ReadAllText($path) | Should -BeExactly (Join-TomlLines "`r`n" $lines)
    }

    It 'removes a key with its comment line, adds a table section and reports missing paths and nulls' {
        $text = Join-TomlLines "`n" @(
            'title = "Site"'
            '# temporary override'
            'debug = true'
            ''
            '[params]'
            'theme = "dark"'
        )
        $document = Open-OfficeToml -Text $text
        try {
            Remove-OfficeTomlNode -Document $document -Select 'debug'
            $node = Set-OfficeTomlNode -Document $document -Select 'menu.weight' -Value 10 -PassThru
            $node.Path | Should -Be 'menu.weight'
            $node.Value | Should -Be 10

            $document.ToString() | Should -BeExactly (Join-TomlLines "`n" @(
                    'title = "Site"'
                    ''
                    '[params]'
                    'theme = "dark"'
                    ''
                    '[menu]'
                    'weight = 10'
                ))

            Remove-OfficeTomlNode -Document $document -Select 'params.missing' -ErrorAction SilentlyContinue -ErrorVariable missing
            $missing[0].FullyQualifiedErrorId | Should -Match '^toml-node-not-found'
            Set-OfficeTomlNode -Document $document -Select 'title' -Value $null -ErrorAction SilentlyContinue -ErrorVariable nullError
            $nullError[0].Exception.Message | Should -Match 'TOML has no null'
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'reports node values with 1-based positions and returns the root table without Select' {
        $document = Open-OfficeToml -Text (Join-TomlLines "`n" @('[server]', 'port = 8080', 'hosts = ["a", "b"]'))
        try {
            $port = Get-OfficeTomlNode -Document $document -Select 'server.port'
            $port.Value | Should -Be 8080
            $port.Value | Should -BeOfType [long]
            $port.Line | Should -Be 2
            $port.Column | Should -Be 8

            (Get-OfficeTomlNode -Document $document -Select 'server.hosts[1]').Value | Should -Be 'b'
            $root = Get-OfficeTomlNode -Document $document -AsHashtable
            $root.Path | Should -Be '$'
            $root.Value.server.port | Should -Be 8080
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'creates a live document, saves it to the path it names later and saves it there again' {
        $path = Join-Path $TestDrive 'live.toml'
        $document = New-OfficeToml
        Set-OfficeTomlNode -Document $document -Select 'name' -Value 'web'
        (Save-OfficeToml -Document $document -Path $path -PassThru).FullName | Should -Be $path
        Set-OfficeTomlNode -Document $document -Select 'replicas' -Value 3
        Save-OfficeToml -Document $document
        Close-OfficeToml -Document $document

        [IO.File]::ReadAllText($path) | Should -BeExactly "name = `"web`"`nreplicas = 3`n"
    }

    It 'writes a new file from a content block and refuses to replace it without Force' {
        $path = Join-Path $TestDrive 'pyproject.toml'
        New-OfficeToml -Path $path {
            Set-OfficeTomlNode -Select 'project.name' -Value 'reporting'
        }
        (Import-OfficeToml -Path $path).project.name | Should -Be 'reporting'
        { New-OfficeToml -Path $path { Set-OfficeTomlNode -Select 'a' -Value 1 } -ErrorAction Stop } | Should -Throw
    }

    It 'fails on invalid TOML with the engine code in the error ID' {
        { Open-OfficeToml -Text "a = 1`na = 2`n" -ErrorAction Stop } | Should -Throw -ErrorId 'toml-Toml.Load.DuplicateKey*'
    }

    It 'merges overlays through Merge-OfficeDocument, keeping the base comments, and reports what changed' {
        $base = Join-Path $TestDrive 'pyproject.toml'
        $overlay = Join-Path $TestDrive 'pyproject.local.toml'
        $output = Join-Path $TestDrive 'pyproject.merged.toml'
        [IO.File]::WriteAllText($base, (Join-TomlLines "`n" @('# shared settings', '[tool.ruff]', 'line-length = 88 # team default', 'exclude = ["build"]')))
        [IO.File]::WriteAllText($overlay, (Join-TomlLines "`n" @('[tool.ruff]', 'line-length = 100', '', '[tool.ruff.lint]', 'select = ["E"]')))

        $report = Merge-OfficeDocument -Path $base, $overlay -OutputPath $output -PassThruReport

        @($report).Count | Should -Be 1
        @($report.Replaced) | Should -Be @('tool.ruff.line-length')
        @($report.Added) | Should -Be @('tool.ruff.lint')
        [IO.File]::ReadAllText($output) | Should -BeExactly (Join-TomlLines "`n" @('# shared settings', '[tool.ruff]', 'line-length = 100 # team default', 'exclude = ["build"]', '', '[tool.ruff.lint]', 'select = ["E"]'))
    }

    It 'merges arrays of tables by key into a live document through the Lists option' {
        $overlay = Join-Path $TestDrive 'plugins.local.toml'
        [IO.File]::WriteAllText($overlay, (Join-TomlLines "`n" @('[[plugin]]', 'name = "lint"', 'version = "2.0"', '', '[[plugin]]', 'name = "docs"', 'version = "1.0"')))
        $document = Open-OfficeToml -Text (Join-TomlLines "`n" @('[[plugin]]', 'name = "lint"', 'version = "1.0"'))
        try {
            $report = Merge-OfficeDocument -Document $document -Path $overlay -Options @{ Lists = @{ MergeByKey = 'name' } } -PassThruReport
            @($report.Replaced) | Should -Be @('plugin[0].version')
            @($report.Added) | Should -Be @('plugin[1]')
            $document.ToString() | Should -BeExactly (Join-TomlLines "`n" @('[[plugin]]', 'name = "lint"', 'version = "2.0"', '', '[[plugin]]', 'name = "docs"', 'version = "1.0"'))
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'reports kind conflicts in the merge report and rejects passwords' {
        $base = Join-Path $TestDrive 'conflict.toml'
        $overlay = Join-Path $TestDrive 'conflict.local.toml'
        $output = Join-Path $TestDrive 'conflict.merged.toml'
        [IO.File]::WriteAllText($base, "log = `"info`"`n")
        [IO.File]::WriteAllText($overlay, "[log]`nlevel = `"debug`"`n")

        $report = Merge-OfficeDocument -Path $base, $overlay -OutputPath $output -PassThruReport
        @($report.Diagnostics.Code) | Should -Be @('toml-merge-kind-conflict')
        (Import-OfficeToml -Path $output).log.level | Should -Be 'debug'
        { Merge-OfficeDocument -Path $base, $overlay -OutputPath (Join-Path $TestDrive 'other.toml') -Password 'x' } | Should -Throw '*no password*'
    }
}

Describe 'Test-OfficeToml' {
    It 'returns a report with the error code and position per file, and Booleans with Quiet' {
        $good = Join-Path $TestDrive 'good.toml'
        $bad = Join-Path $TestDrive 'bad.toml'
        [IO.File]::WriteAllText($good, "[server]`nport = 8080`n")
        [IO.File]::WriteAllText($bad, "[server]`nport = 8080`nport = 9090`n")

        Test-OfficeToml -Path $bad, $good -Quiet | Should -Be @($false, $true)
        @(Get-ChildItem -LiteralPath $TestDrive -Filter '*.toml' | Where-Object Name -in 'good.toml', 'bad.toml' | Sort-Object Name | Test-OfficeToml -Quiet) | Should -Be @($false, $true)

        $result = Test-OfficeToml -LiteralPath $bad
        $result | Should -BeOfType OfficeIMO.OfficeValidationReport
        $result.IsValid | Should -BeFalse
        $failure = $result.Diagnostics[0]
        $failure.Code | Should -Be 'toml-load-duplicate-key'
        $failure.Details.Path | Should -Be $bad
        $failure.Details.Line | Should -Be '3'
        $failure.Details.Column | Should -Be '1'
        $failure.Message | Should -Not -BeLike '*line 3*'

        $valid = Test-OfficeToml -Text 'a = 1'
        $valid.IsValid | Should -BeTrue
        $valid.Diagnostics.Count | Should -Be 0
    }

    It 'reports a file it cannot read and tests the rest' {
        $locked = Join-Path $TestDrive 'locked.toml'
        $good = Join-Path $TestDrive 'readable.toml'
        [IO.File]::WriteAllText($locked, "a = 1`n")
        [IO.File]::WriteAllText($good, "a = 1`n")
        $stream = [IO.File]::Open($locked, 'Open', 'ReadWrite', 'None')
        try {
            $results = @(Test-OfficeToml -LiteralPath $locked, $good -Quiet -ErrorVariable failures -ErrorAction SilentlyContinue)
        } finally {
            $stream.Dispose()
        }
        $results | Should -Be @($true)
        @($failures).Count | Should -Be 1
        $failures[0].TargetObject | Should -Be $locked
    }

    It 'applies the untrusted limits with Untrusted' {
        $deep = ('a' + ('.a' * 70)) + " = 1`n"
        Test-OfficeToml -Text $deep -Quiet | Should -BeTrue
        $untrusted = Test-OfficeToml -Text $deep -Untrusted
        $untrusted.IsValid | Should -BeFalse
        $untrusted.Diagnostics[0].Code | Should -BeLike 'toml-limit*'
    }

    It 'validates TOML text against an explicit local JSON Schema and reports the finding' {
        $jsonSchema = Join-Path $TestDrive 'project.schema.json'
        [IO.File]::WriteAllText($jsonSchema, '{"type":"object","properties":{"port":{"type":"integer"}}}')

        Test-OfficeToml -Text 'port = 80' -JsonSchemaPath $jsonSchema -Quiet | Should -BeTrue

        $result = Test-OfficeToml -Text 'port = "eighty"' -JsonSchemaPath $jsonSchema
        $result.IsValid | Should -BeFalse
        $finding = $result.Diagnostics[0]
        $finding.Code | Should -Be 'json-schema-validation-failed'
        $finding.Location | Should -Be '1:8'
        $finding.Details.InstancePath | Should -BeExactly '/port'
        $finding.Details.Keyword | Should -BeExactly 'type'
        $result.NativeReports[0].IsValid | Should -BeFalse
    }

    It 'reports an invalid JSON Schema as a command argument error' {
        $jsonSchema = Join-Path $TestDrive 'invalid.schema.json'
        [IO.File]::WriteAllText($jsonSchema, '{"type":')

        { Test-OfficeToml -Text 'port = 80' -JsonSchemaPath $jsonSchema } |
            Should -Throw -ErrorId 'json-schema-load-failed,*'
    }
}

Describe 'Update-OfficeToml' {
    It 'previews a TOML merge patch without changing the live document or file' {
        $text = Join-TomlLines "`n" @('[project]', 'name = "demo"', 'version = "1.4.0" # bumped by CI')
        $path = Join-Path $TestDrive 'preview-project.toml'
        [IO.File]::WriteAllText($path, $text)
        $document = Open-OfficeToml -LiteralPath $path
        try {
            $diff = Update-OfficeToml -Document $document -MergePatch @{ project = @{ version = '1.5.0' } } -Preview
            $diff | Should -BeOfType ([string])
            $diff | Should -Match '(?m)^-version = "1\.4\.0" # bumped by CI\r?$'
            $diff | Should -Match '(?m)^\+version = "1\.5\.0" # bumped by CI\r?$'
            $document.ToString() | Should -BeExactly $text
            [IO.File]::ReadAllText($path) | Should -BeExactly $text
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'applies a JSON Patch of hashtables in an Open block and changes only the patched lines' {
        $path = Join-Path $TestDrive 'pyproject.toml'
        [IO.File]::WriteAllText($path, "[project]`nname = `"demo`"`nversion = `"1.4.0`" # bumped by CI`ndependencies = [`"httpx`"]`n")

        Open-OfficeToml -Path $path {
            Update-OfficeToml -JsonPatch @(
                @{ op = 'test'; path = '/project/version'; value = '1.4.0' }
                @{ op = 'replace'; path = '/project/version'; value = '1.5.0' }
                @{ op = 'add'; path = '/project/dependencies/-'; value = 'click' }
            )
        }

        [IO.File]::ReadAllText($path) | Should -BeExactly "[project]`nname = `"demo`"`nversion = `"1.5.0`" # bumped by CI`ndependencies = [`"httpx`", `"click`"]`n"
    }

    It 'removes keys with merge patch nulls and returns the report' {
        $document = Open-OfficeToml -Text "[server]`nhost = `"localhost`"`nport = 8080`ndebug = true`n"
        try {
            $report = Update-OfficeToml -Document $document -MergePatch @{ server = [ordered]@{ port = 9090; debug = $null } } -PassThru
            $report.Removed | Should -Be @('server.debug')
            $report.Replaced | Should -Be @('server.port')
            $document.ToString() | Should -BeExactly "[server]`nhost = `"localhost`"`nport = 9090`n"
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'keeps a whole-number double a float' {
        $document = Open-OfficeToml -Text "rate = 0.5`n"
        try {
            Update-OfficeToml -Document $document -MergePatch @{ rate = [double]1 }
            $document.ToString() | Should -BeExactly "rate = 1.0`n"
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'rejects NaN and infinity and leaves the document unchanged' {
        $text = "rate = 0.5`n"
        $document = Open-OfficeToml -Text $text
        try {
            foreach ($value in [double]::NaN, [double]::PositiveInfinity) {
                Update-OfficeToml -Document $document -MergePatch @{ rate = $value } -ErrorAction SilentlyContinue -ErrorVariable failed
                $failed[0].FullyQualifiedErrorId | Should -Match '^toml-patch-failed'
                $failed[0].Exception | Should -BeOfType ([ArgumentException])
                $document.ToString() | Should -BeExactly $text
            }
        } finally {
            Close-OfficeToml -Document $document
        }
    }

    It 'writes a toml-patch-failed error and leaves the document unchanged for a null value' {
        $text = "name = `"demo`"`n"
        $document = Open-OfficeToml -Text $text
        try {
            Update-OfficeToml -Document $document -JsonPatch '[{ "op": "add", "path": "/name", "value": null }]' -ErrorAction SilentlyContinue -ErrorVariable failed
            $failed[0].FullyQualifiedErrorId | Should -Match '^toml-patch-failed'
            $document.ToString() | Should -BeExactly $text
        } finally {
            Close-OfficeToml -Document $document
        }
    }
}
