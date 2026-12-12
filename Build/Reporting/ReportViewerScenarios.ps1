# Only the repository fixture checked by New-ReportViewerReference and fixed built-in expressions are executed.
function Write-ReportViewerScenarios {
    param([string] $Folder, [string] $Template, [string] $Version)
    $cases = @(
        @{ Name = 'net-sales'; Rows = "North,12.25;South,5.25;North,-4.75" }
        @{ Name = 'credits'; Rows = "West,-11.20;East,-0.01;West,0.02" }
        @{ Name = 'four-places'; Rows = "Euro,0.0001;Euro,0.0002;USD,4.1250" }
        @{ Name = 'zero'; Rows = "Central,22;Central,-22" }
        @{ Name = 'sparse'; Rows = "North,;North,17;South,0" }
        @{ Name = 'accents'; Rows = "München,3;Łódź,7;München,8" }
        @{ Name = 'landscape'; Landscape = $true }
        @{ Name = 'narrow-margins'; Margins = $true }
        @{ Name = 'legacy-2008'; Legacy = '2008' }
        @{ Name = 'legacy-2010'; Legacy = '2010' }
        @{ Name = 'all-rows-in-group'; Scope = 'Sales' }
        @{ Name = 'implicit-group'; Scope = '' }
        @{ Name = 'repeat-groups'; Rows = "Alpha,1;Beta,2;Gamma,3;Beta,4;Alpha,5" }
        @{ Name = 'count-null'; Operation = 'Count'; Rows = "North,;North,2;South,;South,7;South,8" }
        @{ Name = 'count-all'; Operation = 'CountRows'; Rows = "North,;North,2;South,;South,7;South,8" }
        @{ Name = 'distinct'; Operation = 'CountDistinct'; Rows = "North,2;South,3;North,2;South,2;South," }
        @{ Name = 'average'; Operation = 'Avg'; Rows = "North,1;South,5;North,4;South,9" }
        @{ Name = 'minimum'; Operation = 'Min'; Rows = "North,-2;South,4;North,-3;South,1" }
        @{ Name = 'maximum'; Operation = 'Max'; Rows = "North,-2;South,4;North,-3;South,1" }
        @{ Name = 'first'; Operation = 'First'; Rows = "North,10;North,9;South,5;South,4" }
        @{ Name = 'last'; Operation = 'Last'; Rows = "North,10;North,9;South,5;South,4" }
        @{ Name = 'long-groups'; Rows = ((1..40 | ForEach-Object { "Group$_,$_" }) -join ';') }
        @{ Name = 'keep-groups'; Keep = $true; Rows = ((1..40 | ForEach-Object { "Group$_,$_" }) -join ';') }
    )

    $results = foreach ($case in $cases) {
        $path = (New-Item -ItemType Directory -Path (Join-Path $Folder $case.Name)).FullName
        $xml = $Template
        if ($case.Keep) {
            $xml = $xml.Replace('<Group Name="RegionGroup">','<KeepTogether>true</KeepTogether><Group Name="RegionGroup">')
        }
        if ($case.Operation) {
            $xml = $xml.Replace('Sum(', $case.Operation + '(').Replace('Grand total ', $case.Operation + ' ')
            if ($case.Operation -eq 'CountRows') { $xml = $xml.Replace('Fields!Amount.Value, ', '') }
        }
        if ($case.ContainsKey('Scope')) {
            $replacement = if ($case.Scope) { ', "Sales"' } else { '' }
            $xml = $xml.Replace(', "RegionGroup"', $replacement)
        }
        if ($case.Landscape) {
            $xml = $xml.Replace('11in</PageHeight>', '8.5in</PageHeight>').Replace('8.5in</PageWidth>', '11in</PageWidth>')
        }
        if ($case.Margins) { $xml = $xml.Replace('Margin>1in<', 'Margin>0.5in<') }
        if ($case.Legacy) {
            $xml = $xml.Replace('/reporting/2016/', '/reporting/' + $case.Legacy + '/')
            if ($case.Legacy -eq '2008') { $xml = $xml -replace '</?ReportSections?>', '' }
        }
        $definition = Join-Path $path 'Report.rdlc'
        [IO.File]::WriteAllText($definition, $xml)
        $rows = if ($case.Rows) { $case.Rows } else { 'North,10;South,7.5;North,27.5' }
        [IO.File]::WriteAllLines((Join-Path $path 'sales.txt'), [string[]]$rows.Split(';'))
        $data = [Data.DataTable]::new('Sales')
        $report = [Microsoft.Reporting.WinForms.LocalReport]::new()
        try {
            [void]$data.Columns.Add('Region', [string])
            [void]$data.Columns.Add('Amount', [decimal])
            foreach ($pair in $rows.Split(';')) {
                $region, $amount = $pair.Split(',')
                $number = if ($amount) { [decimal]::Parse($amount, [Globalization.CultureInfo]::InvariantCulture) } else { [DBNull]::Value }
                [void]$data.Rows.Add($region, $number)
            }
            $report.ReportPath = $definition
            $report.DataSources.Add([Microsoft.Reporting.WinForms.ReportDataSource]::new('Sales', $data))
            $pdf = Join-Path $path 'Reference.pdf'
            $xlsx = Join-Path $path 'Reference.xlsx'
            [IO.File]::WriteAllBytes($pdf, $report.Render('PDF'))
            [IO.File]::WriteAllBytes($xlsx, $report.Render('EXCELOPENXML'))
            [pscustomobject]@{
                Scenario = $case.Name
                Producer = $Version
                Definition = (Get-FileHash -LiteralPath $definition).Hash
                Data = (Get-FileHash -LiteralPath (Join-Path $path 'sales.txt')).Hash
                Pdf = (Get-FileHash -LiteralPath $pdf).Hash
                Workbook = (Get-FileHash -LiteralPath $xlsx).Hash
            }
        } finally {
            $report.Dispose()
            $data.Dispose()
        }
    }
    $results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Folder 'scenarios.json') -Encoding UTF8
}
