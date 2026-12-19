BeforeAll {
    $moduleManifest = if ($env:PSWRITEOFFICE_MODULE_MANIFEST) {
        $env:PSWRITEOFFICE_MODULE_MANIFEST
    } else {
        $env:PSWRITEOFFICE_USE_DEVELOPMENT_BINARIES = 'true'
        if (-not $env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION) {
            $release = Join-Path $PSScriptRoot '../Sources/PSWriteOffice/bin/Release'
            $env:PSWRITEOFFICE_DEVELOPMENT_CONFIGURATION = if (Test-Path $release) { 'Release' } else { 'Debug' }
        }
        Join-Path $PSScriptRoot '../PSWriteOffice.psd1'
    }
    Import-Module $moduleManifest -Global -ErrorAction Stop
}

Describe 'Jupyter command workflows' {
    It 'opens a literal FileInfo from the pipeline and saves in-memory edits through the associated path' {
        $path = Join-Path $TestDrive 'Lab[review].ipynb'
        $notebook = New-OfficeJupyter -Path $path
        try {
            Test-Path -LiteralPath $path | Should -BeFalse
            $notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Review notes'
            $cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date' -PassThru
            $cell | Set-OfficeJupyterCell -ExecutionCount 7
            $cell | Add-OfficeJupyterOutput -Text 'recorded result'
            $notebook | Add-OfficeJupyterCell -Kind Raw -Source 'scratch'
            $notebook | Move-OfficeJupyterCell -Index 2 -Position 1
            $notebook | Remove-OfficeJupyterCell -Index 3
            $notebook | Remove-OfficeJupyterCell -Index 1 -WhatIf
            $notebook | Save-OfficeJupyter -WhatIf
            Test-Path -LiteralPath $path | Should -BeFalse
            ($notebook | Save-OfficeJupyter -PassThru).FullName | Should -Be $path
        } finally {
            $notebook | Close-OfficeJupyter
        }

        $loaded = Get-Item -LiteralPath $path | Open-OfficeJupyter
        try {
            @($loaded | Get-OfficeJupyterCell).Count | Should -Be 2
            $code = $loaded | Get-OfficeJupyterCell -Index 1 -Kind Code
            $code.Language | Should -Be 'PowerShell'
            $code.ExecutionCount | Should -Be 7
            ($code | Get-OfficeJupyterOutput -Index 1).Text | Should -Be 'recorded result'
            $code | Set-OfficeJupyterCell -Source 'Get-Location' -ExecutionCount $null
            @($code | Get-OfficeJupyterOutput).Count | Should -Be 1
            $code | Clear-OfficeJupyterOutput -WhatIf
            @($code | Get-OfficeJupyterOutput).Count | Should -Be 1
            $code | Clear-OfficeJupyterOutput
            $loaded | Save-OfficeJupyter
        } finally {
            $loaded | Close-OfficeJupyter
        }

        $saved = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        $saved.cells[0].source | Should -Be 'Get-Location'
        $saved.cells[0].execution_count | Should -BeNullOrEmpty
        $saved.cells[0].outputs | Should -BeNullOrEmpty
        $saved.cells[1].source | Should -Be '# Review notes'
    }

    It 'honors strict open and explicit archival save through the notebook commands' {
        $path = Join-Path $TestDrive 'historical.ipynb'
        $destination = Join-Path $TestDrive 'archived.ipynb'
        [IO.File]::WriteAllText($path, '{"nbformat":4,"nbformat_minor":5,"metadata":"legacy metadata","cells":[]}')
        [IO.File]::WriteAllText($destination, 'Existing destination')
        { Open-OfficeJupyter -LiteralPath $path -LoadOptions @{ RequireValidStructure = $true } -ErrorAction Stop } |
            Should -Throw

        $notebook = Open-OfficeJupyter -LiteralPath $path
        try {
            { $notebook | Save-OfficeJupyter -Path $destination -AllowLoss -ErrorAction Stop } | Should -Throw
            [IO.File]::ReadAllText($destination) | Should -Be 'Existing destination'

            $notebook | Save-OfficeJupyter -Path $destination -PreserveMalformedSource -ErrorAction Stop
            $archived = Get-Content -LiteralPath $destination -Raw | ConvertFrom-Json
            $archived.metadata | Should -Be 'legacy metadata'
        } finally {
            $notebook | Close-OfficeJupyter
        }
    }

    It 'matches a caller-selected companion through the explicit Jupytext profile and reports a mismatched file' {
        $source = Join-Path $TestDrive 'paired.py'
        $companion = Join-Path $TestDrive 'saved.ipynb'
        [IO.File]::WriteAllText($source, "# %%`nprint(42)`n")
        [IO.File]::WriteAllText($companion, @'
{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[{"id":"result","cell_type":"code","metadata":{},"source":"print(42)","execution_count":2,"outputs":[{"output_type":"stream","name":"stdout","text":"saved forty-two"}]}]}
'@)

        { Open-OfficeJupyter -LiteralPath $source -ErrorAction Stop } | Should -Throw '*Specify -Format*'
        $notebook = Open-OfficeJupyter -LiteralPath $source -Format JupytextPercent -CompanionPath $companion -FailOnLoss
        try {
            ($notebook | Get-OfficeJupyterCell -Index 1 | Get-OfficeJupyterOutput -Index 1).Text |
                Should -Be 'saved forty-two'
            { $notebook | Save-OfficeJupyter -ErrorAction Stop } | Should -Throw '*Supply Path*'
        } finally {
            $notebook | Close-OfficeJupyter
        }

        [IO.File]::WriteAllText($source, "# %%`nprint(43)`n")
        { Open-OfficeJupyter -LiteralPath $source -Format JupytextPercent -CompanionPath $companion -FailOnLoss -ErrorAction Stop } |
            Should -Throw -ErrorId 'notebook-companion-mismatch,*'
    }

    It 'pipes one saved structured data resource to the CSV and Excel file adapters' {
        $source = Join-Path $TestDrive 'table.ipynb'
        $csv = Join-Path $TestDrive 'table.csv'
        $xlsx = Join-Path $TestDrive 'table.xlsx'
        [IO.File]::WriteAllText($source, @'
{"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[{"id":"data","cell_type":"code","metadata":{},"source":"data","execution_count":1,"outputs":[{"output_type":"display_data","metadata":{},"data":{"application/vnd.dataresource+json":{"schema":{"fields":[{"name":"City","type":"string"},{"name":"Count","type":"integer"}]},"data":[{"City":"Krakow","Count":42}]}}}]}]}
'@)

        $notebook = Open-OfficeJupyter -LiteralPath $source
        try {
            $result = $notebook | Get-OfficeJupyterCell -Index 1 | Get-OfficeJupyterOutput -Index 1
            ($result | Export-OfficeJupyter -PassThru -Path $csv).FullName | Should -Be $csv
            $result | Export-OfficeJupyter -Path $xlsx -ReportVariable report | Should -BeNullOrEmpty
            $report.ItemsWritten | Should -Be 1
        } finally {
            $notebook | Close-OfficeJupyter
        }

        $csvRow = Import-Csv -LiteralPath $csv
        $csvRow.City | Should -Be 'Krakow'
        $csvRow.Count | Should -Be '42'
        $sheetRow = Import-OfficeExcel -Path $xlsx -Sheet 'Notebook data'
        $sheetRow.City | Should -Be 'Krakow'
        $sheetRow.Count | Should -Be 42
    }

    It 'builds and edits a notebook in content blocks and leaves the file unchanged when a block fails' {
        $path = Join-Path $TestDrive 'block.ipynb'
        New-OfficeJupyter -Path $path {
            JupyterCell -Kind Markdown -Source '# Block notes'
            Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date'
        }
        { New-OfficeJupyter -Path $path { JupyterCell -Kind Raw -Source 'x' } -ErrorAction Stop } | Should -Throw
        $file = Open-OfficeJupyter -Path $path {
            JupyterCell -Kind Raw -Source 'appended'
            Move-OfficeJupyterCell -Index 3 -Position 1
        } -PassThru
        $file.FullName | Should -Be $path
        { Open-OfficeJupyter -Path $path { JupyterCell -Kind Raw -Source 'lost'; throw 'stop' } } | Should -Throw '*stop*'

        $saved = Get-Content -LiteralPath $path -Raw | ConvertFrom-Json
        @($saved.cells).Count | Should -Be 3
        $saved.cells[0].source | Should -Be 'appended'
        $saved.cells[1].source | Should -Be '# Block notes'
    }

    It 'writes only PowerShell scripts from a live notebook and keeps an existing script with -NoClobber' {
        $script = Join-Path $TestDrive 'kept.ps1'
        $notebook = New-OfficeJupyter
        try {
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'Get-Date'
            ($notebook | Export-OfficeJupyter -PassThru -Path $script).FullName | Should -Be $script
            $before = [IO.File]::ReadAllText($script)
            { $notebook | Export-OfficeJupyter -Path $script -NoClobber -ErrorAction Stop } | Should -Throw '*already exists*'
            [IO.File]::ReadAllText($script) | Should -BeExactly $before
            { $notebook | Export-OfficeJupyter -Path (Join-Path $TestDrive 'report.html') -ErrorAction Stop } | Should -Throw
            Test-Path -LiteralPath (Join-Path $TestDrive 'report.html') | Should -BeFalse
        } finally {
            $notebook | Close-OfficeJupyter
        }
    }

    It 'round trips static PowerShell source and rejects saved output loss in strict mode' {
        $script = Join-Path $TestDrive 'work.ps1'
        $marker = Join-Path $TestDrive 'execution-witness.txt'
        $notebook = New-OfficeJupyter
        $source = "[IO.File]::WriteAllText('$($marker.Replace("'", "''"))', 'Executed')"
        try {
            $notebook | Add-OfficeJupyterCell -Kind Markdown -Source '# Lab notes'
            $cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source $source -PassThru
            $cell | Add-OfficeJupyterOutput -Text 'stored output'
            [IO.File]::WriteAllText($script, 'original')
            { $notebook | Export-OfficeJupyter -Path $script -FailOnLoss -ErrorAction Stop } | Should -Throw
            (Get-Content -LiteralPath $script -Raw) | Should -BeExactly 'original'
            $notebook | Export-OfficeJupyter -Path $script -ReportVariable report
            $report.HasLoss | Should -BeTrue
        } finally {
            $notebook | Close-OfficeJupyter
        }

        $loaded = Open-OfficeJupyter -LiteralPath $script -Format PowerShellScript
        try {
            ($loaded | Get-OfficeJupyterCell -Index 1).Source | Should -BeExactly '# Lab notes'
            ($loaded | Get-OfficeJupyterCell -Index 2).Source | Should -BeExactly $source
            Test-Path -LiteralPath $marker | Should -BeFalse
        } finally {
            $loaded | Close-OfficeJupyter
        }
    }

    It 'runs a literal notebook in document order and saves the selected outputs' {
        $source = Join-Path $TestDrive 'Lab[execution].ipynb'
        $destination = Join-Path $TestDrive 'executed.ipynb'
        $notebook = New-OfficeJupyter -Path $source
        try {
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source '$shared = 41'
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source 'throw "This cell was not selected"'
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source '$shared + 1; "$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)"'
            $notebook | Save-OfficeJupyter
        } finally {
            $notebook | Close-OfficeJupyter
        }
        $inputHash = (Get-FileHash -LiteralPath $source).Hash

        $items = @(Get-Item -LiteralPath $source |
            Invoke-OfficeJupyter -CellIndex 3, 1 -StreamOutput -OutputPath $destination -NoClobber -ErrorAction Stop)
        $report = $items[-1]
        try {
            $items[0].GetType().Name | Should -Be 'JupyterExecutionEvent'
            $report.Cells.Count | Should -Be 2
            $saved = Get-Content -LiteralPath $destination -Raw | ConvertFrom-Json
            $saved.cells[0].execution_count | Should -Be 1
            $saved.cells[1].execution_count | Should -BeNullOrEmpty
            $saved.cells[2].execution_count | Should -Be 2
            $saved.cells[2].outputs[0].output_type | Should -Be 'execute_result'
            $saved.cells[2].outputs[0].data.'text/plain' | Should -BeExactly '42'
            $workerVersion = $saved.cells[2].outputs[1].data.'text/plain'
            $workerVersion | Should -BeExactly "$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)"
            Write-Host "Notebook worker verified as $workerVersion"
            (Get-FileHash -LiteralPath $source).Hash | Should -BeExactly $inputHash
        } finally {
            $report.Notebook | Close-OfficeJupyter
        }
    }

    It 'runs cells in this process unless a separate process is requested' {
        $notebook = New-OfficeJupyter
        try {
            $cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source '$PID' -PassThru
            $null = $notebook | Invoke-OfficeJupyter -ErrorAction Stop
            ($cell | Get-OfficeJupyterOutput -Index 1).Data['text/plain'].GetString() | Should -BeExactly "$PID"

            $null = $notebook | Invoke-OfficeJupyter -Isolation Process -ErrorAction Stop
            ($cell | Get-OfficeJupyterOutput -Index 1).Data['text/plain'].GetString() | Should -Not -Be "$PID"

            { $notebook | Invoke-OfficeJupyter -Isolation Runspace -PowerShellPath (Get-Process -Id $PID).Path -ErrorAction Stop } |
                Should -Throw '*separate process*'
        } finally {
            $notebook | Close-OfficeJupyter
        }
    }

    It 'protects live notebooks and destinations before executing trusted code' {
        $destination = Join-Path $TestDrive 'existing.ipynb'
        $marker = Join-Path $TestDrive 'invoked.txt'
        $notebook = New-OfficeJupyter
        $code = "[IO.File]::WriteAllText('$($marker.Replace("'", "''"))', 'ran'); 'fresh result'"
        [IO.File]::WriteAllText($destination, 'original destination')
        try {
            $cell = $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source $code -PassThru
            $cell | Add-OfficeJupyterOutput -Text 'stored result'
            $notebook | Invoke-OfficeJupyter -OutputPath $destination -WhatIf
            { $notebook | Invoke-OfficeJupyter -OutputPath $destination -NoClobber -ErrorAction Stop } |
                Should -Throw '*already exists*'
            Test-Path -LiteralPath $marker | Should -BeFalse
            [IO.File]::ReadAllText($destination) | Should -BeExactly 'original destination'
            ($cell | Get-OfficeJupyterOutput -Index 1).Text | Should -BeExactly 'stored result'

            $report = $notebook | Invoke-OfficeJupyter -ErrorAction Stop
            [object]::ReferenceEquals($notebook, $report.Notebook) | Should -BeTrue
            [IO.File]::ReadAllText($marker) | Should -BeExactly 'ran'
            ($cell | Get-OfficeJupyterOutput -Index 1).Data['text/plain'].GetString() | Should -BeExactly 'fresh result'
        } finally {
            $notebook | Close-OfficeJupyter
        }
    }

    It 'saves captured output when a cell times out' {
        $destination = Join-Path $TestDrive 'timed-out.ipynb'
        $notebook = New-OfficeJupyter
        try {
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source '"before deadline"; Start-Sleep -Seconds 10'
            $notebook | Add-OfficeJupyterCell -Kind Code -Language PowerShell -Source '"later cell"'
            $report = $notebook | Invoke-OfficeJupyter -TimeoutSeconds 3 -ContinueOnError -OutputPath $destination -ErrorAction Stop

            $report.Cells.Count | Should -Be 1
            $report.Cells[0].Status.ToString() | Should -Be 'TimedOut'
            $saved = Get-Content -LiteralPath $destination -Raw | ConvertFrom-Json
            $saved.cells[0].outputs[0].data.'text/plain' | Should -BeExactly 'before deadline'
            $saved.cells[0].outputs[-1].ename | Should -Be 'NotebookCellTimeout'
            $saved.cells[1].execution_count | Should -BeNullOrEmpty
        } finally {
            $notebook | Close-OfficeJupyter
        }
    }
}
