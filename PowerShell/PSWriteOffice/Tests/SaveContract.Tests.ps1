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
}

Describe 'Save-Office commands' {
    It 'share one set of output parameters' {
        $commands = @(Get-Command -Module PSWriteOffice -Name 'Save-Office*' -CommandType Cmdlet)
        $commands.Count | Should -BeGreaterThan 15

        foreach ($command in $commands) {
            $command.Parameters['PassThru'].SwitchParameter | Should -BeTrue -Because "$command returns the saved file"
            $command.Parameters['ReportVariable'].ParameterType | Should -Be ([string]) -Because "$command stores its report"
            $command.Parameters.Keys | Should -Not -Contain 'AsReport' -Because "$command stores its report in a variable"
            $command.OutputType.Type | Should -Contain ([IO.FileInfo]) -Because "$command returns the saved file"
            $command.Parameters.Keys | Should -Contain 'WhatIf' -Because "$command can be previewed"
            # A TOML save has no loss to accept, and an RTF save keeps going and warns about it.
            if ($command.Name -notin 'Save-OfficeToml', 'Save-OfficeRtf') {
                $command.Parameters.Keys | Should -Contain 'AllowLoss' -Because "$command refuses loss by default"
            }
        }
    }

    It 'write nothing by default, the file with PassThru and the report to the named variable' {
        $path = Join-Path $TestDrive 'report.md'
        $document = New-OfficeMarkdown

        @($document | Save-OfficeMarkdown -Path $path) | Should -HaveCount 0
        $file = $document | Save-OfficeMarkdown -Path $path -PassThru -ReportVariable report
        $file | Should -BeOfType ([IO.FileInfo])
        $file.FullName | Should -Be $path
        $report.OutputPath | Should -Be $path
        $report.HasLoss | Should -BeFalse
    }

    It 'set the variable of the calling script module and leave the global scope alone' {
        $document = New-OfficeMarkdown
        $module = New-Module -Name SaveReportCaller -ArgumentList $document, (Join-Path $TestDrive 'module.md') {
            param($Document, $Path)
            function Save-FromModule { $Document | Save-OfficeMarkdown -Path $Path -ReportVariable moduleReport; $moduleReport }
        }
        try {
            (& $module { Save-FromModule }).Source | Should -Be 'Markdown'
            Get-Variable -Name moduleReport -Scope Global -ErrorAction Ignore | Should -BeNullOrEmpty
        } finally { Remove-Module $module }
    }

    It 'keep the report of every document on the pipeline, in order' {
        $documents = (New-OfficeToml), (New-OfficeToml)
        $documents | Save-OfficeToml -Path (Join-Path $TestDrive 'last.toml') -ReportVariable reports
        $reports | Should -HaveCount 2
    }

    It 'leave the variable alone with WhatIf' {
        $report = 'unchanged'
        $path = Join-Path $TestDrive 'preview.md'
        New-OfficeMarkdown | Save-OfficeMarkdown -Path $path -ReportVariable report -WhatIf
        $report | Should -Be 'unchanged'
        Test-Path -LiteralPath $path | Should -BeFalse
    }

    It 'refuse loss with the reason and store the report, and warn when the loss is accepted' {
        $path = Join-Path $TestDrive 'journal.emlx'
        $type = (Get-Command Save-OfficeEmail).Parameters['Document'].ParameterType
        $message = [Activator]::CreateInstance($type)
        $message.Subject = 'Journal entry'
        $message.OutlookItemKind = 'Journal'

        try { $message | Save-OfficeEmail -Path $path -ReportVariable refused -ErrorAction Stop } catch { $reason = $_.Exception.Message }
        $reason | Should -BeLike '*was not saved*-AllowLoss*'
        $refused.HasLoss | Should -BeTrue
        Test-Path -LiteralPath $path | Should -BeFalse

        $message | Save-OfficeEmail -Path $path -AllowLoss -ReportVariable accepted -WarningVariable warnings -WarningAction SilentlyContinue
        $accepted.HasLoss | Should -BeTrue
        "$warnings" | Should -BeLike '*-ReportVariable*'
        Test-Path -LiteralPath $path | Should -BeTrue
    }

    It 'save an ordinary Word RTF file without a warning, and name real loss once with its count' {
        $source = Join-Path $TestDrive 'word.rtf'
        $path = Join-Path $TestDrive 'edited.rtf'
        $rtf = '{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\stylesheet{\ql\lin0\rin0\kerning0\ltrch\lang1033 Normal;}{\s1\kerning0 heading 1;}{\s2\kerning0 heading 2;}}' +
            '{\*\latentstyles\lsdstimax376}{\*\themedata 504b}\pard\plain Plain text\par}'

        foreach ($real in $false, $true) {
            Set-Content -LiteralPath $source -NoNewline -Encoding ascii -Value $(if ($real) { $rtf.Replace('\kerning0 heading', '\scaps heading') } else { $rtf })
            $document = Open-OfficeRtf -Path $source
            $null = $document.AddParagraph('Added')
            $warnings = $null
            Save-OfficeRtf -Document $document -Path $path -ReportVariable report -WarningVariable warnings -WarningAction SilentlyContinue
            $report.HasLoss | Should -Be $real
            @($warnings).Count | Should -Be ([int] $real)
        }
        "$warnings" | Should -BeLike "*'scaps'*(2 times)*-ReportVariable*"
    }
}
