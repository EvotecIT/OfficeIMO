# Only the repository fixture checked by New-ReportViewerReference and fixed built-in expressions are executed.
# Construct both ledger definitions from fixed expressions. Never interpolate caller input.
function Get-ReportViewerLedger {
    param([switch] $Grouped, [switch] $Sorted, [switch] $ByRegion)
    $member = '<TablixMember><Group Name="Transactions" /></TablixMember>'
    if ($Sorted) {
        $member = @'
<TablixMember>
  <Group Name="Transactions" />
  <SortExpressions><SortExpression><Value>=Fields!Amount.Value</Value><Direction>Descending</Direction></SortExpression></SortExpressions>
</TablixMember>
'@
    }
    if ($ByRegion) {
        $member = $member.Replace('Fields!Amount.Value', 'Fields!Region.Value').Replace('<Direction>Descending</Direction>', '')
    }
    $subtotal = ''
    $height = '0.5in'
    if ($Grouped) {
        $height = '0.75in'
        $member = @"
<TablixMember>
  <Group Name="ByRegion"><GroupExpressions><GroupExpression>=Fields!Region.Value</GroupExpression></GroupExpressions></Group>
  <TablixMembers>$member<TablixMember /></TablixMembers>
</TablixMember>
"@
        $subtotal = @'
<TablixRow><Height>0.25in</Height><TablixCells>
  <TablixCell><CellContents><Textbox Name="Label"><Paragraphs><Paragraph><TextRuns>
    <TextRun><Value>Subtotal</Value></TextRun>
  </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
  <TablixCell><CellContents><Textbox Name="Subtotal"><Paragraphs><Paragraph><TextRuns>
    <TextRun><Value>=Sum(Fields!Amount.Value, "ByRegion")</Value></TextRun>
  </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
</TablixCells></TablixRow>
'@
    }
    return @"
<Tablix Name="Ledger">
  <TablixBody>
    <TablixColumns>
      <TablixColumn><Width>2in</Width></TablixColumn>
      <TablixColumn><Width>1in</Width></TablixColumn>
    </TablixColumns>
    <TablixRows>
      <TablixRow><Height>0.25in</Height><TablixCells>
        <TablixCell><CellContents><Textbox Name="RegionHeading"><Paragraphs><Paragraph><TextRuns>
          <TextRun><Value>Region</Value></TextRun>
        </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
        <TablixCell><CellContents><Textbox Name="AmountHeading"><Paragraphs><Paragraph><TextRuns>
          <TextRun><Value>Amount</Value></TextRun>
        </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
      </TablixCells></TablixRow>
      <TablixRow><Height>0.25in</Height><TablixCells>
        <TablixCell><CellContents><Textbox Name="TransactionRegion"><Paragraphs><Paragraph><TextRuns>
          <TextRun><Value>=Fields!Region.Value</Value></TextRun>
        </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
        <TablixCell><CellContents><Textbox Name="TransactionAmount"><Paragraphs><Paragraph><TextRuns>
          <TextRun><Value>=Fields!Amount.Value</Value></TextRun>
        </TextRuns></Paragraph></Paragraphs></Textbox></CellContents></TablixCell>
      </TablixCells></TablixRow>
      $subtotal
    </TablixRows>
  </TablixBody>
  <TablixColumnHierarchy><TablixMembers><TablixMember /><TablixMember /></TablixMembers></TablixColumnHierarchy>
  <TablixRowHierarchy><TablixMembers><TablixMember />$member</TablixMembers></TablixRowHierarchy>
  <DataSetName>Sales</DataSetName>
  <Top>0.35in</Top><Left>0in</Left><Height>$height</Height><Width>3in</Width>
</Tablix>
"@
}

function Write-ReportViewerScenarios {
    param([string] $Folder, [string] $Template, [string] $Version)
    $cases = @(
        @{ Name = 'transactions'; Ledger = $true; Rows = 'East,2.25;West,-7;East,8.5;West,0' }
        @{ Name = 'subtotals'; Ledger = $true; Grouped = $true; Rows = 'East,2.25;West,-7;East,8.5;West,0' }
        @{ Name = 'sorted-transactions'; Ledger = $true; Sorted = $true; Rows = 'East,2.25;West,-7;East,8.5;West,2.25;North,;South,0' }
        @{ Name = 'sorted-subtotals'; Ledger = $true; Sorted = $true; Grouped = $true; Rows = 'East,2.25;West,-7;East,8.5;West,0' }
        @{ Name = 'sorted-regions'; Ledger = $true; Sorted = $true; ByRegion = $true; Rows = 'Zulu,1;East,2;east,3;Able,4;East,5;Beta,6' }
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
        if ($case.Ledger) {
            $start = $Template.IndexOf('<Tablix Name="Regional">', [StringComparison]::Ordinal)
            $end = $Template.IndexOf('<Textbox Name="GrandTotal">', [StringComparison]::Ordinal)
            if ($start -lt 0 -or $end -le $start) { throw 'Expected the pinned RegionalSales body.' }
            $ledger = Get-ReportViewerLedger -Grouped:([bool]$case.Grouped) -Sorted:([bool]$case.Sorted) -ByRegion:([bool]$case.ByRegion)
            $xml = $Template.Remove($start, $end - $start).Insert($start, $ledger)
        }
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
