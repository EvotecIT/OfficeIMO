# Independent inputs for named Access imports. No designer bytes or exported
# definitions from the OfficeIMO application participate in their construction.
function Get-SalesReferencePicture([bool]$Edited, [switch]$FormLogo) {
    $scale = if ($FormLogo) { 2 } else { 1 }
    $size = 24 * $scale
    $background = if ($Edited) { 90,94,0 } else { 88,49,26 }
    $bytes = [IO.MemoryStream]::new()
    $writer = [IO.BinaryWriter]::new($bytes)
    try {
        foreach ($n in 40,$size,$size,0x180001,0,($size * $size * 3),3780,3780,0,0) { $writer.Write([int]$n) }
        for ($row = $size - 1; $row -ge 0; $row--) {
            $y = [Math]::Floor($row / $scale)
            for ($pixel = 0; $pixel -lt $size; $pixel++) {
                $x = [Math]::Floor($pixel / $scale)
                $bar = $y -lt 20 -and (($x -in 4..7 -and $y -ge 14) -or
                    ($x -in 10..13 -and $y -ge 9) -or ($x -in 16..19 -and $y -ge 4))
                if ($bar) { $writer.Write([byte[]](72,195,255)) }
                else { $writer.Write([byte[]]$background) }
            }
        }
        $hex = [BitConverter]::ToString($bytes.ToArray()).Replace('-','').ToLowerInvariant()
        $lines = foreach ($part in [regex]::Matches($hex,'.{1,64}')) { '                        0x' + $part.Value }
        $lines -join " ,`r`n"
    } finally { $writer.Dispose(); $bytes.Dispose() }
}

function Get-SalesReportDefinitions([bool]$Ace, [bool]$Edited) {
    function New-ReferenceControl($Kind, $Name, $Value, $X, $Y, $Width) {
        "                Begin $Kind"
        if ($Kind -eq 'Image') {
            '                    OldBorderStyle =0'
            '                    SizeMode =1'
        }
        "                    Left =$X"
        if ($Y) { "                    Top =$Y" }
        "                    Width =$Width"
        '                    Height =360'
        '                    Name ="' + $Name + '"'
        if ($Kind -eq 'Image') {
            '                    PictureData = Begin'
            Get-SalesReferencePicture $Edited
            '                    End'
        } else {
            $property = if ($Kind -eq 'Label') { 'Caption' } else { 'ControlSource' }
            '                    ' + $property + ' ="' + $Value.Replace('"','\"') + '"'
        }
        '                End'
    }
    function New-ReferenceSection($Kind, $Name, $Height, [scriptblock]$Controls) {
        "        Begin $Kind"
        if ($Kind -in 'BreakHeader','BreakFooter') { '            KeepTogether = NotDefault' }
        "            Height =$Height"
        '            Name ="' + $Name + '"'
        $items = if ($Controls) { & $Controls }
        if ($items) {
            '            Begin'
            $items
            '            End'
        }
        '        End'
    }
    function New-ReferenceLevel($Field, [switch]$Header, [switch]$Footer, [switch]$Whole) {
        '        Begin BreakLevel'
        if ($Header) { '            GroupHeader = NotDefault' }
        if ($Footer) { '            GroupFooter = NotDefault' }
        if ($Whole) { '            KeepTogether =1' }
        '            ControlSource ="' + $Field + '"'
        '        End'
    }
    function New-ReferenceReport($Caption, $Source, $Width, [scriptblock]$Sections) {
        $lines = @(
            if ($Ace) { 'Version =21'; 'VersionRequired =20' } else { 'Version =19'; 'VersionRequired =19' }
            'Begin Report'
            '    PrtMip = Begin'
            '        0x6801000068010000680100006801000000000000201c0000e010000001000000 ,'
            '        0x010000006801000000000000a10700000100000001000000'
            '    End'
            "    Width =$Width"
            '    RecordSource ="' + $Source + '"'
            '    Caption ="' + $Caption + '"'
            '    Begin'
            & $Sections
            '    End'
            'End'
        )
        ($lines -join "`r`n") + "`r`n"
    }
    $invoice = New-ReferenceReport 'Invoice' 'InvoiceLines' 7200 {
        New-ReferenceLevel OrderId -Header -Footer -Whole
        New-ReferenceLevel Sku
        New-ReferenceSection BreakHeader GroupHeader0 900 {
            New-ReferenceControl Label InvoiceTitle Invoice 100 0 1200
            New-ReferenceControl TextBox InvoiceNumber OrderId 1500 0 1800
            New-ReferenceControl Label CodeHeading SKU 100 450 1200
            New-ReferenceControl Label UnitsHeading Units 1500 450 1000
            New-ReferenceControl Label PriceHeading 'Unit price' 2700 450 2000
            New-ReferenceControl Label AmountHeading Amount 5000 450 2000
            if ($Ace) {
                $left = if ($Edited) { 6040 } else { 6640 }
                New-ReferenceControl Image InvoiceLogo $null $left 0 360
            }
        }
        New-ReferenceSection Section Detail 500 {
            New-ReferenceControl TextBox ItemCode Sku 100 0 1200
            New-ReferenceControl TextBox ItemUnits Units 1500 0 1000
            New-ReferenceControl TextBox ItemPrice UnitPrice 2700 0 2000
            New-ReferenceControl TextBox LineTotal '=Format([Units]*[UnitPrice],"Currency")' 5000 0 2000
        }
        New-ReferenceSection BreakFooter GroupFooter1 600 {
            New-ReferenceControl Label TotalLabel Total 2700 0 2000
            New-ReferenceControl TextBox InvoiceTotal '=Format(Sum([Units]*[UnitPrice]),"Currency")' 5000 0 2000
        }
    }
    $monthly = New-ReferenceReport 'Monthly sales' Orders 7200 {
        New-ReferenceLevel SalesMonth -Header -Footer
        New-ReferenceLevel OrderId
        New-ReferenceSection BreakHeader GroupHeader0 420 {
            New-ReferenceControl TextBox Period SalesMonth 100 0 1800
        }
        New-ReferenceSection Section Detail 500 {
            New-ReferenceControl TextBox Sale Amount 100 0 1800
        }
        New-ReferenceSection BreakFooter GroupFooter1 420 {
            New-ReferenceControl TextBox MonthlyTotal '=Format(Sum([Amount]),"Currency")' 100 0 1800
        }
    }
    $directory = New-ReferenceReport Customers Customers 7200 {
        New-ReferenceLevel Company
        New-ReferenceSection Section Detail 500 {
            New-ReferenceControl TextBox Business Company 100 0 3000
            New-ReferenceControl TextBox Location City 3200 0 2600
            New-ReferenceControl CheckBox ActiveCustomer Active 6000 100 360
        }
    }
    $title = if ($Edited) { 'Sales summary' } else { 'Sales overview' }
    $count = if ($Edited) { 'PricedCount' } else { 'OrderCount' }
    $cover = New-ReferenceReport $title MonthlyRevenue 7800 {
        New-ReferenceLevel PricedCount -Header
        New-ReferenceLevel Revenue
        New-ReferenceSection FormHeader ReportHeader 870 {
            New-ReferenceControl Label TitleText 'Sales Management' 100 0 3600
            New-ReferenceControl Label MonthTitle Month 100 450 1400
            New-ReferenceControl Label RevenueTitle Revenue 1600 450 1600
            New-ReferenceControl Label CountTitle Count 3300 450 900
            New-ReferenceControl Label LowestTitle Lowest 4300 450 1600
            New-ReferenceControl Label HighestTitle Highest 6000 450 1600
        }
        New-ReferenceSection BreakHeader GroupHeader0 60
        New-ReferenceSection Section Detail 420 {
            New-ReferenceControl TextBox Period SalesMonth 100 0 1400
            New-ReferenceControl TextBox GrossAmount Revenue 1600 0 1600
            New-ReferenceControl TextBox OrderTally $count 3300 0 900
            New-ReferenceControl TextBox MinimumPrice LowAmount 4300 0 1600
            New-ReferenceControl TextBox MaximumPrice HighAmount 6000 0 1600
        }
        New-ReferenceSection FormFooter ReportFooter 60
    }
    [ordered]@{ Invoice = $invoice; MonthlySales = $monthly; CustomerDirectory = $directory; SalesCover = $cover }
}

function New-SalesReportInputs($Engine, $Folder, $Fixture, $Extension, $FixtureHash) {
    $base = Join-Path $Folder "Base.$Extension"
    [IO.File]::Copy($Fixture, $base)
    if ((Get-FileHash -LiteralPath $base).Hash -cne $FixtureHash) { throw 'Changed empty Access fixture.' }
    New-DaoSales $Engine $base -Desktop -ReportsOnly
    $db = Open-AccessFixture $Engine $base
    try {
        foreach ($kind in 'Forms','Reports','Modules','Scripts') {
            if ($db.Containers.Item($kind).Documents.Count) { throw "Unexpected $kind in $base." }
        }
        if ($db.QueryDefs.Count -ne 2) { throw "Unexpected stored queries in $base." }
        Test-SalesReportQueries $db.QueryDefs
        Test-SalesMonthlyAmounts $db
    } finally { $db.Close() }
    $baseHash = (Get-FileHash -LiteralPath $base).Hash
    foreach ($edited in $false,$true) {
        $file = if ($edited) { "EditedSales.$Extension" } else { "Sales.$Extension" }
        $definitions = Get-SalesReportDefinitions ($Extension -eq 'accdb') $edited
        $reports = foreach ($name in $definitions.Keys) {
            $inputFile = Join-Path $Folder "$file-$name.txt"
            [IO.File]::WriteAllText($inputFile, $definitions[$name], [Text.Encoding]::Unicode)
            [pscustomobject]@{
                Name = $name
                Sha256 = (Get-FileHash -LiteralPath $inputFile).Hash
            }
        }
        [pscustomobject]@{
            File = $file; FixtureSha256 = $FixtureHash; BaseSha256 = $baseHash
            DaoVersion = $Engine.Version; Reports = $reports
        }
    }
}

# Run only on an isolated, supervised desktop. Import fresh, named reports
# into copies of the event-free DAO inputs, without opening them in preview.
function New-SalesReferenceReports($Application, $Engine, $Folder, $Inputs, $PrintFolder, $Probe) {
    $output = (New-Item -ItemType Directory -Path (Join-Path $Folder 'databases')).FullName
    $saved = foreach ($entry in $Inputs) {
        $file = $entry.File
        $base = Join-Path $Folder ('Base' + [IO.Path]::GetExtension($file))
        $copy = Join-Path $output $file
        [IO.File]::Copy($base, $copy)
        if ((Get-FileHash -LiteralPath $copy).Hash -cne $entry.BaseSha256 -or [int]$Application.AutomationSecurity -ne 3) {
            throw "Cannot verify isolated reference database $file."
        }
        $Application.OpenCurrentDatabase($copy, $true)
        try {
            if ($Application.CurrentProject.FullName -ine $copy) { throw "Unexpected current database for $file." }
            $exports = foreach ($report in $entry.Reports) {
                $name = $report.Name
                $text = Join-Path $Folder "$file-$name.txt"
                if ((Get-FileHash -LiteralPath $text).Hash -cne $report.Sha256) { throw "Changed $text." }
                $Application.LoadFromText(3, $name, $text)
                $export = Join-Path $output "$file-$name.txt"
                $Application.SaveAsText(3, $name, $export)
                if ((Get-Item -LiteralPath $export).Length -lt 10) { throw "Missing $export." }
                [pscustomobject]@{ Name = $name; Sha256 = (Get-FileHash -LiteralPath $export).Hash }
            }
        } finally { $Application.CloseCurrentDatabase() }
        $hash = Test-SalesPrintCatalog $Engine $copy
        dotnet $Probe --verify-reference-reports (Join-Path $PrintFolder $file) $copy | Out-Host
        if ($LASTEXITCODE) { throw "Desktop report comparison failed for $file." }
        if ((Get-FileHash -LiteralPath $base).Hash -cne $entry.BaseSha256 -or
            (Get-FileHash -LiteralPath $copy).Hash -cne $hash) { throw "Changed reference input or output for $file." }
        [pscustomobject]@{ File = $file; Sha256 = $hash; BaseSha256 = $entry.BaseSha256; Exports = $exports }
    }
    if ($saved.Count -ne 4) { throw 'Missing Sales reference databases.' }
    [pscustomobject]@{
        AccessVersion = $Application.Version; AutomationSecurity = $Application.AutomationSecurity; Files = $saved
    } | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $output 'results.json') -Encoding UTF8
}
