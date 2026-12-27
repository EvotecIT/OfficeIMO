BeforeAll {
    . (Join-Path $PSScriptRoot 'TestHelpers.ps1')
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
    It 'honors an explicit save policy without changing the caller options' {
        $path = Join-Path $TestDrive 'policy.ipynb'
        Set-Content -LiteralPath $path -Value 'keep' -NoNewline
        $notebook = New-OfficeJupyter
        try {
            $type = (Get-Command Save-OfficeJupyter).Parameters['SaveOptions'].ParameterType
            $options = [Activator]::CreateInstance($type)
            $options.FileConflict = 'Fail'
            { $notebook | Save-OfficeJupyter -Path $path -SaveOptions $options -ErrorAction Stop } | Should -Throw
            Get-Content -LiteralPath $path -Raw | Should -Be 'keep'
            $notebook | Save-OfficeJupyter -Path $path -SaveOptions $options -NoClobber:$false -ErrorAction Stop
            (Get-Content -LiteralPath $path -Raw | ConvertFrom-Json).nbformat | Should -Be 4
            $options.FileConflict.ToString() | Should -Be 'Fail'
        } finally {
            $notebook.Dispose()
        }
    }

    It 'saves a live <Format> document to its associated file' -ForEach @(
        @{ Format = 'AsciiDoc'; Name = 'live.adoc' }
        @{ Format = 'Email'; Name = 'live.eml' }
        @{ Format = 'EmailMailbox'; Name = 'live.mbox' }
    ) {
        $path = Join-Path $TestDrive $Name
        $document = & "New-Office$Format" -Path $path
        try {
            Test-Path -LiteralPath $path | Should -BeFalse
            $saved = $document | & "Save-Office$Format" -PassThru -ErrorAction Stop
            $saved.FullName | Should -Be $path
            $saved.Exists | Should -BeTrue
        } finally {
            $document.Dispose()
        }
    }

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

    It 'refuse FileConflict Rename and keep the existing file' {
        $path = Join-Path $TestDrive 'existing.xlsx'
        Set-Content -LiteralPath $path -Value 'keep' -NoNewline
        $workbook = New-OfficeExcel
        try {
            $null = $workbook.AddSheet('Data')
            { $workbook | Save-OfficeExcel -Path $path -SaveOptions @{ FileConflict = 'Rename' } -ErrorAction Stop } | Should -Throw '*Rename*'
        } finally { $workbook.Dispose() }
        Get-Content -LiteralPath $path -Raw | Should -Be 'keep'
        @(Get-ChildItem -LiteralPath $TestDrive -Filter 'existing*') | Should -HaveCount 1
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

    It 'clear the variable when a save fails without a report' {
        New-OfficeMarkdown | Save-OfficeMarkdown -Path (Join-Path $TestDrive 'ok.md') -ReportVariable report
        $report | Should -Not -BeNullOrEmpty
        $large = New-OfficeMarkdown
        $large | Add-OfficeMarkdownParagraph 'More than one byte'
        $large | Save-OfficeMarkdown -Path (Join-Path $TestDrive 'large.md') -SaveOptions @{ MaxOutputBytes = 1 } -ReportVariable report -ErrorAction SilentlyContinue -ErrorVariable failed
        $failed | Should -Not -BeNullOrEmpty
        $report | Should -BeNullOrEmpty
    }

    It 'keep the pipeline position of a save that fails without a report' {
        $first = New-OfficeMarkdown
        $first | Add-OfficeMarkdownParagraph 'One'
        $large = New-OfficeMarkdown
        $large | Add-OfficeMarkdownParagraph ('Far more than the limit allows. ' * 10)
        $third = New-OfficeMarkdown
        $third | Add-OfficeMarkdownParagraph 'Three'
        $first, $large, $third | Save-OfficeMarkdown -Path (Join-Path $TestDrive 'mixed.md') -SaveOptions @{ MaxOutputBytes = 100 } -ReportVariable reports -ErrorAction SilentlyContinue -ErrorVariable failed
        $failed | Should -HaveCount 1
        $reports | Should -HaveCount 3
        $reports[0] | Should -Not -BeNullOrEmpty
        $reports[1] | Should -BeNullOrEmpty
        $reports[2] | Should -Not -BeNullOrEmpty
    }

    It 'not report a failed save when the next command stops the pipeline' {
        $path = Join-Path $TestDrive 'stopped.md'
        $document = New-OfficeMarkdown
        $count = $Error.Count
        foreach ($attempt in 1) { $document | Save-OfficeMarkdown -Path $path -PassThru -ErrorAction Stop | ForEach-Object { break } }
        $Error.Count | Should -Be $count
        { $document | Save-OfficeMarkdown -Path $path -PassThru | ForEach-Object { throw 'next command' } } | Should -Throw 'next command'
        Test-Path -LiteralPath $path | Should -BeTrue
    }

    It 'refuse loss with the reason and store the report, and warn when the loss is accepted' {
        $path = Join-Path $TestDrive 'journal.emlx'
        $type = (Get-Command Save-OfficeEmail).Parameters['Document'].ParameterType
        $message = $type::Create()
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

    It 'save received mail without its DKIM signature and name that, unless the caller chose to refuse loss' {
        $source = Join-Path $TestDrive 'received.eml'
        $lines = 'DKIM-Signature: v=1; a=rsa-sha256; d=example.com; s=s; h=from:subject; bh=AAAA; b=AAAA', 'From: ada@example.com',
            'To: bob@example.net', 'Subject: Received', 'Date: Mon, 02 Mar 2026 10:00:00 +0000', 'Message-ID: <1@example.com>', '', 'Text', ''
        [IO.File]::WriteAllText($source, $lines -join "`r`n")
        $message = Open-OfficeEmail -Path $source
        $mailbox = New-OfficeEmailMailbox
        $mailbox.AddMessage([Activator]::CreateInstance((Get-TestPSWriteOfficeType -AssemblyName 'OfficeIMO.Email' -TypeName 'OfficeIMO.Email.EmailMailboxEntry' -CommandName 'Save-OfficeEmailMailbox'), $message))
        $save = @{
            'message.eml' = { param($Path, $More) $message | Save-OfficeEmail -Path $Path @More }
            'options.eml' = { param($Path, $More) $message | Save-OfficeEmail -Path $Path -SaveOptions (New-OfficeEmailSaveOptions @More) }
            'mail.mbox' = { param($Path, $More) $mailbox | Save-OfficeEmailMailbox -Path $Path @More }
            'options.mbox' = { param($Path, $More) $mailbox | Save-OfficeEmailMailbox -Path $Path -SaveOptions (New-OfficeEmailSaveOptions @More | New-OfficeEmailMailboxSaveOptions) }
            'edited.eml' = { param($Path, $More) Copy-Item -LiteralPath $source -Destination $Path; Open-OfficeEmail -Path $Path -Content { $_.Subject = 'Edited' } @More }
        }

        foreach ($name in $save.Keys) {
            $path = Join-Path $TestDrive $name
            $warnings = & $save[$name] $path @{} 3>&1
            "$warnings" | Should -BeLike '*signature headers*removed*' -Because $name
            Get-Content -LiteralPath $path -Raw | Should -Not -BeLike '*DKIM-Signature*' -Because $name

            $refusedPath = Join-Path $TestDrive "refused-$name"
            { & $save[$name] $refusedPath @{ AllowLoss = $false; ErrorAction = 'Stop' } } | Should -Throw -Because $name
            if ($name -ne 'edited.eml') { Test-Path -LiteralPath $refusedPath | Should -BeFalse -Because $name }
        }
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

Describe 'New-Office and Open-Office content blocks' {
    BeforeAll {
        $edits = @{
            Excel    = @{ Extension = '.xlsx'; Parameter = 'SaveOptions'; Create = { param($Path) New-OfficeExcel $Path { Add-OfficeExcelSheet -Name 'Data' } } }
            Markdown = @{ Extension = '.md'; Parameter = 'SaveOptions'; Create = { param($Path) Set-Content -LiteralPath $Path -Value '# Title' } }
            Yaml     = @{ Extension = '.yaml'; Parameter = 'SaveOptions'; Create = { param($Path) Set-Content -LiteralPath $Path -Value 'a: 1' } }
        }
    }

    It 'follow FileConflict when <Format> is saved' -ForEach @{ Format = 'Excel' }, @{ Format = 'Markdown' }, @{ Format = 'Yaml' } {
        $edit = $edits[$Format]
        $path = Join-Path $TestDrive ('source' + $edit.Extension)
        & $edit.Create $path
        $before = (Get-FileHash -LiteralPath $path).Hash
        $command = "Open-Office$Format"

        $options = @{ $edit.Parameter = @{ FileConflict = 'Rename' } }
        $file = & $command $path -Content { } -PassThru @options
        (Get-FileHash -LiteralPath $path).Hash | Should -Be $before
        $file.FullName | Should -Not -Be $path
        $file.Exists | Should -BeTrue

        $file = & "New-Office$Format" $path -Content { } -PassThru @options
        (Get-FileHash -LiteralPath $path).Hash | Should -Be $before
        $file.FullName | Should -Not -Be $path
        $file.Exists | Should -BeTrue

        $options = @{ $edit.Parameter = @{ FileConflict = 'Fail' } }
        { & $command $path -Content { } @options -ErrorAction Stop } | Should -Throw
        (Get-FileHash -LiteralPath $path).Hash | Should -Be $before
    }
}

Describe 'Convert-OfficeDocument' {
    It 'follows FileConflict from a complete options object unless a switch decides' {
        $source = Join-Path $TestDrive 'convert.md'
        $target = Join-Path $TestDrive 'convert.html'
        Set-Content -LiteralPath $source -Value '# Title'
        Set-Content -LiteralPath $target -Value 'keep' -NoNewline
        $options = [Activator]::CreateInstance((Get-TestPSWriteOfficeType -AssemblyName OfficeIMO -TypeName OfficeIMO.OfficeConversionOptions -CommandName Convert-OfficeDocument))

        $options.FileConflict = 'Rename'
        $report = Convert-OfficeDocument -Path $source -OutputPath $target -Options $options
        Get-Content -LiteralPath $target -Raw | Should -Be 'keep'
        $report.OutputPath | Should -Not -Be $target
        Test-Path -LiteralPath $report.OutputPath | Should -BeTrue

        $options.FileConflict = 'Fail'
        { Convert-OfficeDocument -Path $source -OutputPath $target -Options $options -ErrorAction Stop } | Should -Throw
        Get-Content -LiteralPath $target -Raw | Should -Be 'keep'

        $options.FileConflict = 'Replace'
        (Convert-OfficeDocument -Path $source -OutputPath $target -Options $options -AutoRename).OutputPath | Should -Not -Be $target
        Get-Content -LiteralPath $target -Raw | Should -Be 'keep'

        $null = Convert-OfficeDocument -Path $source -OutputPath $target
        Get-Content -LiteralPath $target -Raw | Should -Match 'Title'
    }

    It 'reports a character no font covers in the PDF it returns, and -FailOnLoss keeps the old file' {
        $source = Join-Path $TestDrive 'uncovered.md'
        $target = Join-Path $TestDrive 'uncovered.pdf'
        [IO.File]::WriteAllText($source, "Before $([char]0x0378) after")

        $report = Convert-OfficeDocument -Path $source -OutputPath $target
        $report.HasLoss | Should -BeTrue
        $report.Diagnostics.Code | Should -Contain 'text-glyph-replaced'

        Set-Content -LiteralPath $target -Value 'keep' -NoNewline
        { Convert-OfficeDocument -Path $source -OutputPath $target -FailOnLoss -ErrorAction Stop } | Should -Throw
        Get-Content -LiteralPath $target -Raw | Should -Be 'keep'
    }
}
