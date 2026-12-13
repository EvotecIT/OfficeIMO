param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory,
    [switch] $ExportNativeReports,
    [switch] $VerifyNativeDesigners
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
. (Join-Path $PSScriptRoot 'Test-ScriptStorage.ps1')
. (Join-Path $PSScriptRoot 'Test-SalesPrint.ps1')
. (Join-Path $PSScriptRoot 'Test-SalesDesigners.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent query verification needs Windows DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic query evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'

$directory = Join-Path $root 'applications'
dotnet $probe --write-sales-application $directory
if ($LASTEXITCODE) { throw 'Sales application authoring or reopen failed.' }

function Test-SalesTotals($Database, $Sql, $ExpectedKeys, $ExpectedAmounts) {
    $rows = $Database.OpenRecordset($Sql, 4)
    try {
        for ($i = 0; $i -lt $ExpectedKeys.Count; $i++) {
            if ($rows.EOF -or $rows.Fields.Item(0).Value -ne $ExpectedKeys[$i] -or
                $rows.Fields.Item(1).Value -ne $ExpectedAmounts[$i]) {
                throw "Incorrect sales group $i for $Sql"
            }
            $rows.MoveNext()
        }
        if (!$rows.EOF) { throw "Extra sales groups for $Sql" }
    } finally { $rows.Close() }
}

function Test-SalesMonthlyAmounts($Database) {
    $rows = $Database.OpenRecordset('SELECT [SalesMonth], Sum([Amount]), Count([OrderId]), Count([Amount]), Min([Amount]), Max([Amount]) FROM [Orders] GROUP BY [SalesMonth] ORDER BY [SalesMonth]', 4)
    try {
        foreach ($month in 202601,202602) {
            $sum = if ($month -eq 202601) { 17 } else { 21 }
            $low = if ($month -eq 202601) { 5 } else { 21 }
            $high = if ($month -eq 202601) { 12 } else { 21 }
            $priced = if ($month -eq 202601) { 2 } else { 1 }
            if ($rows.EOF -or $rows.Fields.Item(0).Value -ne $month -or $rows.Fields.Item(1).Value -ne $sum -or
                $rows.Fields.Item(2).Value -ne 2 -or $rows.Fields.Item(3).Value -ne $priced -or
                $rows.Fields.Item(4).Value -ne $low -or $rows.Fields.Item(5).Value -ne $high) {
                throw "Incorrect revenue, range or order counts for $month."
            }
            $rows.MoveNext()
        }
        if (!$rows.EOF) { throw 'Extra sales months.' }
    } finally { $rows.Close() }
}

function Test-MonthlyRevenue($queries) {
    $totals = $queries.Item('MonthlyRevenue')
    $totals.Fields.Refresh()
    if ($totals.Type -ne 0 -or $totals.Fields.Count -ne 6 -or $totals.Fields.Item('SalesMonth').Type -ne 4 -or
        $totals.Fields.Item('Revenue').Type -ne 5 -or $totals.Fields.Item('OrderCount').Type -ne 4 -or
        $totals.Fields.Item('PricedCount').Type -ne 4 -or
        $totals.Fields.Item('LowAmount').Type -ne 5 -or $totals.Fields.Item('HighAmount').Type -ne 5 -or
        $totals.SQL -notlike '*Sum(*Amount*) AS Revenue*Count(*OrderId*) AS OrderCount*Count(*Amount*) AS PricedCount*Min(*Amount*) AS LowAmount*Max(*Amount*) AS HighAmount*GROUP BY*SalesMonth*') {
        throw "Unexpected grouped query definition $($totals.SQL)"
    }
}

function New-DaoSales($Engine, $Path, $Format) {
    $db = $Engine.CreateDatabase($Path, ';LANGID=0x0409;CP=1252;COUNTRY=0', $Format)
    try {
        $db.Execute('CREATE TABLE Customers (CustomerId COUNTER PRIMARY KEY, Company TEXT(80), City TEXT(40), Active YESNO)')
        $db.Execute('CREATE TABLE Employees (EmployeeId COUNTER PRIMARY KEY, FullName TEXT(80))')
        $db.Execute('CREATE TABLE Products (ProductId COUNTER PRIMARY KEY, Sku TEXT(20), Price CURRENCY, Stock LONG)')
        $db.Execute('CREATE TABLE Orders (OrderId COUNTER PRIMARY KEY, CustomerId LONG REFERENCES Customers (CustomerId), EmployeeId LONG REFERENCES Employees (EmployeeId), OrderedOn DATETIME, SalesMonth LONG, OrderStatus TEXT(20), Amount CURRENCY)')
        $db.Execute('CREATE TABLE OrderLines (LineId COUNTER PRIMARY KEY, OrderId LONG REFERENCES Orders (OrderId), ProductId LONG REFERENCES Products (ProductId), Units LONG, UnitPrice CURRENCY)')
        $db.Execute("INSERT INTO Customers (Company, City, Active) VALUES ('Atelier','Łódź',True)")
        $db.Execute("INSERT INTO Customers (Company, Active) VALUES ('Bakery',False)")
        $db.Execute("INSERT INTO Employees (FullName) VALUES ('Anna Nowak')")
        $db.Execute("INSERT INTO Products (Sku,Price,Stock) VALUES ('P01',2.50,40)")
        $db.Execute("INSERT INTO Products (Sku,Price,Stock) VALUES ('P02',7,16)")
        foreach ($values in "1,1,#2026-01-10#,202601,'Open',12","2,1,#2026-01-10#,202601,'Open',5","1,1,#2026-02-10#,202602,'Open',21","2,1,#2026-02-10#,202602,'Open',Null") {
            $db.Execute("INSERT INTO Orders (CustomerId,EmployeeId,OrderedOn,SalesMonth,OrderStatus,Amount) VALUES ($values)")
        }
        foreach ($values in '1,1,2,2.50','1,2,1,7','2,1,2,2.50','3,2,3,7') {
            $db.Execute("INSERT INTO OrderLines (OrderId,ProductId,Units,UnitPrice) VALUES ($values)")
        }
        $queries = @{
            OrderSearch = 'PARAMETERS Buyer Long; SELECT [Orders].[OrderId], [Orders].[OrderedOn], [Orders].[Amount] FROM Orders WHERE [Orders].[CustomerId] = [Buyer] ORDER BY [Orders].[OrderId] DESC;'
            InvoiceLines = 'SELECT [OrderLines].[OrderId], [Products].[Sku], [OrderLines].[Units] FROM OrderLines INNER JOIN Products ON [OrderLines].[ProductId] = [Products].[ProductId];'
            MonthlyRevenue = 'SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS Gross, Count([Orders].[Amount]) AS Priced, Min([Orders].[Amount]) AS Smallest, Max([Orders].[Amount]) AS Largest FROM Orders GROUP BY [Orders].[SalesMonth];'
            OrdersByMonth = 'TRANSFORM Count([OrderId]) SELECT [SalesMonth] FROM Orders GROUP BY [SalesMonth] PIVOT [CustomerId];'
            ChangeStatus = 'PARAMETERS IdToChange Long, StatusText Text(255); UPDATE Orders SET OrderStatus = [StatusText] WHERE [Orders].[OrderId] = [IdToChange];'
        }
        foreach ($name in $queries.Keys) {
            $query = $db.CreateQueryDef($name, $queries[$name])
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
        }
    } finally { $db.Close() }
}

function Test-DaoSalesRoundTrip($Engine, $Extension, $Format, $Folder, $Copies, $Probe) {
    $source = Join-Path $Folder "DaoSales.$Extension"
    $edited = Join-Path $Folder "EditedDaoSales.$Extension"
    New-DaoSales $Engine $source $Format
    $before = (Get-FileHash -LiteralPath $source).Hash
    $app = Join-Path $Folder "DaoApplication.$Extension"
    dotnet $Probe --edit-dao-sales $source $edited $app | Out-Host
    if ($LASTEXITCODE) { throw "Cannot edit DAO Sales definitions in $source." }
    if ($before -ne (Get-FileHash -LiteralPath $source).Hash) { throw "Editing changed $source." }
    $hash = (Get-FileHash -LiteralPath $edited).Hash
    $copy = Join-Path $Copies "EditedDaoSales.$Extension"
    Copy-CompactedSales $Engine $edited $copy $hash
    $views = @(Get-ChildItem -LiteralPath $Folder -Filter "Sales.$Extension-*.svg" -File)
    if ($views.Count -ne 10) { throw "Expected ten Sales previews for $Extension." }
    foreach ($view in $views) {
        $counterpart = Join-Path $Folder ($view.Name -replace '^Sales', 'DaoApplication')
        if ((Get-FileHash -LiteralPath $view.FullName).Hash -ne (Get-FileHash -LiteralPath $counterpart).Hash) {
            throw "DAO-derived application differs from the original Sales preview in $counterpart."
        }
    }
    $appHash = (Get-FileHash -LiteralPath $app).Hash
    $appCopy = Join-Path $Copies "DaoApplication.$Extension"
    Copy-CompactedSales $Engine $app $appCopy $appHash
    foreach ($path in $edited,$copy,$app,$appCopy) {
        $db = Open-AccessFixture $Engine $path
        try {
            Test-SalesQueries $db.QueryDefs
            if ($path -in $app,$appCopy) {
                Test-SalesModules $db $false
                $null = Test-SalesDesigners $db ($Extension -eq 'mdb') $false
            }
            Test-SalesMonthlyAmounts $db
            Test-SalesTotals $db 'SELECT [OrderId], Sum([Units]*[UnitPrice]) FROM [OrderLines] GROUP BY [OrderId] ORDER BY [OrderId]' @(1,2,3) @(12,5,21)
            $rows = $db.OpenRecordset("SELECT Count(*) FROM Orders WHERE OrderStatus='Open'", 4)
            try {
                if ($rows.Fields.Item(0).Value -ne 4) { throw "Unexpected order status in $path." }
            } finally { $rows.Close() }
        } finally { $db.Close() }
    }
    if ($appHash -ne (Get-FileHash -LiteralPath $app).Hash) { throw "DAO changed $app." }
    if ($hash -ne (Get-FileHash -LiteralPath $edited).Hash) { throw "DAO changed $edited." }
    [pscustomobject]@{
        Format = $Extension; DaoVersion = $Engine.Version; SourceSha256 = $before
        ApplicationSha256 = $appHash; CompactedApplicationSha256 = (Get-FileHash -LiteralPath $appCopy).Hash
        EditedSha256 = $hash; CompactedSha256 = (Get-FileHash -LiteralPath $copy).Hash
    }
}

function Test-SalesBindings($Blobs, [bool]$Compact, [bool]$Edited) {
    # Compare DAO bytes directly. Compact Jet uses the property slot and byte length.
    # Expanded ACE also stores the event code, string type, width and 32-bit length.
    function StringRecord([byte]$Slot, [byte]$Code, [string]$Target) {
        $text = [Text.Encoding]::Unicode.GetBytes($Target)
        $header = if ($Compact) { $Slot, $text.Length }
            else { $Slot,0,0,0,$Code,0,12,0,0,0,4,0,0,0,$text.Length,0,0,0 }
        return [BitConverter]::ToString([byte[]]($header + $text))
    }
    function HostBlob([string]$Control) {
        $marker = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes($Control))
        $matchesFound = @($Blobs.Values | Where-Object { $_.Contains($marker) })
        if ($matchesFound.Count -ne 1) { throw "Expected one designer containing $Control." }
        return $matchesFound[0]
    }
    $invoice = HostBlob 'InvoiceNumber'
    $monthly = HostBlob 'MonthlyTotal'
    if (!$invoice.Contains((StringRecord 221 27 '=Format([Units]*[UnitPrice],"Currency")')) -or
        !$invoice.Contains((StringRecord 221 27 '=Format(Sum([Units]*[UnitPrice]),"Currency")')) -or
        !$monthly.Contains((StringRecord 221 27 '=Format(Sum([Amount]),"Currency")'))) {
        throw 'Missing Currency expression in the Invoice or MonthlySales text box sources.'
    }
    $customer = HostBlob 'CompanyText'
    $cover = HostBlob 'TitleText'
    $tally = if ($Edited) { 'PricedCount' } else { 'OrderCount' }
    $group = if ($Compact) { '9F-00-01' } else { '9F-00-01-00-00-00-AF-00-01-00-00-00-01-00-00-00-00-00-00-00' }
    $end = if ($Compact) { 'FD' } else { 'FD-00-00-00' }
    $levels = $group, (StringRecord 220 27 'PricedCount'), $end, '9F-00', (StringRecord 220 27 'Revenue'), $end
    if (!$cover.Contains((StringRecord 220 156 'MonthlyRevenue')) -or !$cover.Contains(($levels -join '-'))) {
        throw 'Missing grouped SalesCover record source or changed sort level.'
    }
    # Text box sources have a different slot from the two group-level sources.
    foreach ($output in 'SalesMonth','Revenue','OrderCount','PricedCount','LowAmount','HighAmount') {
        $expected = $output -in 'SalesMonth','Revenue','LowAmount','HighAmount',$tally
        if ($cover.Contains((StringRecord 221 27 $output)) -ne $expected) { throw "Unexpected SalesCover binding for $output." }
    }
    $procedure = '[Event Procedure]'
    $open = StringRecord 227 77 $procedure
    $before = StringRecord 226 85 $procedure
    $after = StringRecord 227 86 $procedure
    $company = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes('CompanyText'))
    $city = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes('CityText'))
    if ($customer -cnotmatch "$open.*$company.*$before.*$city.*$after" -or !$cover.Contains($open)) {
        throw 'Missing or misplaced customer or report procedure marker.'
    }
    $message = if ($Edited) { 'Confirm the order details.' } else { 'Check the order details.' }
    $scriptBlob = HostBlob $message
    if (!$scriptBlob.StartsWith('00-00-00-00-FF-FF-FF-FF-FF-FF-FF-FF-00-00-02-00')) {
        throw 'Unexpected ReviewOrder action storage.'
    }
    $order = HostBlob 'ReviewOrder'
    $click = StringRecord 223 126 'ReviewOrder'
    $doubleClick = StringRecord 226 224 'ReviewOrder'
    if ($order.Contains($click) -eq $Edited -or $order.Contains($doubleClick) -ne $Edited) {
        throw 'Unexpected Review button macro binding.'
    }
    # Reversing the event change must reproduce the entire original OrderEditor Blob.
    return $order.Replace($doubleClick, $click)
}

function Test-SalesDesigners($Database, [bool]$Compact, [bool]$Edited) {
    # DAO exposes the carrier bytes without opening a form or running a lookup.
    $expected = @{
        CustomerKey = 'SELECT [CustomerId], [Company] FROM [Customers]; '
        EmployeeKey = 'SELECT [EmployeeId], [FullName] FROM [Employees]; '
        ProductKey = 'SELECT [ProductId], [Sku] FROM [Products]; '
    }
    $rows = $Database.OpenRecordset("SELECT [ParentId], [Name], [Lv] FROM [MSysAccessStorage] WHERE [Name] IN ('Blob','TypeInfo') AND [Lv] IS NOT NULL", 4)
    $blobs = @{}
    $pictures = @{}
    $pictureTypes = @{}
    $found = @{}
    $types = @{}
    try {
        $count = 0
        while (!$rows.EOF) {
            if (++$count -gt 64) { throw 'Unexpected sales storage row count.' }
            $id = [int]$rows.Fields.Item(0).Value
            $field = $rows.Fields.Item(2)
            $length = [int]$field.FieldSize()
            if ($length -gt 1MB) { throw 'Oversized sales storage record.' }
            if ($length -gt 0) {
                $bytes = [byte[]]$field.GetChunk(0, $length)
                $hex = [BitConverter]::ToString($bytes)
                if ($rows.Fields.Item(1).Value -eq 'Blob') { $blobs.Add($id, $hex) }
                if (!$Compact) {
                    foreach ($picture in 'InvoiceLogo','LineLogo') {
                        $invoice = $picture -eq 'InvoiceLogo'
                        if ($rows.Fields.Item(1).Value -eq 'Blob') {
                            $tag = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes($picture))
                            if ($hex.Contains($tag)) {
                                $size = if ($invoice) { 24 } else { 48 }
                                $color = if ($invoice -and $Edited) { '5A-5E-00' } else { '58-31-1A' }
                                $prefix = [byte[]](223,0,0,0,188,0,11,0,0,0,0,0,255,255)
                                $length = $size * $size * 3
                                foreach ($number in @(($length + 40),40,$size,$size,0x180001,0,$length,3780,3780,0,0)) {
                                    $prefix += [BitConverter]::GetBytes([int]$number)
                                }
                                $marker = [BitConverter]::ToString($prefix)
                                if (!$hex.Contains("$tag-$marker-$color")) { throw "Unexpected bitmap for $picture." }
                                $pictures.Add($picture, $id)
                            }
                        } else {
                            $type = if ($invoice) { '1B' } else { '0F' }
                            $tag = [BitConverter]::ToString([Text.Encoding]::ASCII.GetBytes($picture))
                            if ($hex -match "67-$type-00-00-(?:[0-9A-F]{2}-){4}$tag-00-00") { $pictureTypes.Add($picture, $id) }
                        }
                    }
                }
                foreach ($name in $expected.Keys) {
                    if ($rows.Fields.Item(1).Value -eq 'Blob') {
                        $pattern = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes($expected[$name]))
                        if ($hex.Contains($pattern)) { $found.Add($name, $id) }
                    } else {
                        $pattern = [BitConverter]::ToString([Text.Encoding]::ASCII.GetBytes($name))
                        if ($hex -match "6F-13-00-00-(?:[0-9A-F]{2}-){4}$pattern-00-00") { $types.Add($name, $id) }
                    }
                }
            }
            $rows.MoveNext()
        }
    } finally { $rows.Close() }
    foreach ($name in $expected.Keys) {
        if (!$found.ContainsKey($name) -or $found[$name] -ne $types[$name]) {
            throw "Missing or mismatched native lookup records for $name."
        }
    }
    if ($found.CustomerKey -ne $found.EmployeeKey -or $found.ProductKey -eq $found.CustomerKey) {
        throw 'Lookup records belong to the wrong forms.'
    }
    if (!$Compact) {
        foreach ($picture in 'InvoiceLogo','LineLogo') {
            if (!$pictures.ContainsKey($picture) -or $pictures[$picture] -ne $pictureTypes[$picture]) {
                throw "Missing or mismatched native bitmap records for $picture."
            }
        }
        if ($pictures.LineLogo -ne $found.ProductKey -or $pictures.InvoiceLogo -eq $pictures.LineLogo) {
            throw 'Unexpected image ownership.'
        }
    }
    Test-SalesBindings $blobs $Compact $Edited
}

function Test-SalesCatalog($Database) {
    $objects = @{
        Forms = 'CustomerEditor','OrderEditor','LineEditor'
        Reports = 'Invoice','MonthlySales','CustomerDirectory','SalesCover'
        Scripts = @('ReviewOrder')
        Modules = 'SalesConstants','SalesItem'
    }
    foreach ($kind in $objects.Keys) {
        $items = $Database.Containers.Item($kind).Documents
        if ($items.Count -ne $objects[$kind].Count) { throw "Unexpected number of $kind." }
        foreach ($name in $objects[$kind]) {
            if ($items.Item($name).Name -cne $name) { throw "Missing $kind object $name." }
        }
    }
    foreach ($link in 'Customers Orders CustomerId','Employees Orders EmployeeId','Orders OrderLines OrderId','Products OrderLines ProductId') {
        $parent, $child, $key = $link.Split(' ')
        $relation = $Database.Relations.Item($parent + $child)
        if ($relation.Table -cne $parent -or $relation.ForeignTable -cne $child -or
            $relation.Fields.Count -ne 1 -or $relation.Fields.Item(0).Name -cne $key -or
            $relation.Fields.Item(0).ForeignName -cne $key -or ($relation.Attributes -band 2)) {
            throw "Unexpected relationship $link."
        }
    }
    Test-SalesQueries $Database.QueryDefs
}

function Test-SalesQueries($queries) {
    # Read QueryDef metadata only, including the parameterized UPDATE.
    $search = $queries.Item('OrderSearch')
    $join = $queries.Item('InvoiceLines')
    $pivot = $queries.Item('OrdersByMonth')
    $change = $queries.Item('ChangeStatus')
    Test-SalesReportQueries $queries
    Test-MonthlyRevenue $queries
    $join.Fields.Refresh()
    $searchSql = 'PARAMETERS CustomerKey Long; SELECT [Orders].[OrderId], [Orders].[OrderedOn], [Orders].[Amount] FROM Orders WHERE [Orders].[CustomerId] = [CustomerKey] ORDER BY [Orders].[OrderId];'
    $pivotSql = 'TRANSFORM Count([OrderId]) SELECT [SalesMonth] FROM Orders GROUP BY [SalesMonth] PIVOT [OrderStatus];'
    $changeSql = 'PARAMETERS OrderKey Long, NewStatus Text ( 255 ); UPDATE Orders SET OrderStatus = [NewStatus] WHERE [Orders].[OrderId] = [OrderKey];'
    if ($queries.Count -ne 5 -or ($search.SQL.Trim() -replace '\s+', ' ') -cne $searchSql -or
        ($pivot.SQL.Trim() -replace '\s+', ' ') -cne $pivotSql -or ($change.SQL.Trim() -replace '\s+', ' ') -cne $changeSql) {
        throw 'Unexpected search, crosstab or update query definition.'
    }
    if ($search.Type -ne 0 -or $search.Parameters.Count -ne 1 -or $search.Parameters.Item('CustomerKey').Type -ne 4 -or
        $join.Fields.Count -ne 4 -or $join.Fields.Item('Sku').Type -ne 10 -or $pivot.Type -ne 16 -or
        $change.Type -ne 48 -or $change.Parameters.Count -ne 2 -or $change.Parameters.Item('OrderKey').Type -ne 4 -or
        $change.Parameters.Item('NewStatus').Type -ne 10) {
        throw 'Unexpected sales query metadata.'
    }
}

# The four synthetic modules have one compressed MS-OVBA chunk at offset zero.
# Read their literal and copy tokens directly from DAO without loading the VBA project.
function Expand-SalesModule([byte[]]$Bytes) {
    $header = [BitConverter]::ToUInt16($Bytes, 1)
    if ($Bytes[0] -ne 1 -or ($header -band 0xf000) -ne 0xb000 -or
        ($header -band 0xfff) + 4 -ne $Bytes.Length) { throw 'Expected one compressed Sales source chunk.' }
    $output = [Collections.Generic.List[byte]]::new()
    $i = 3
    while ($i -lt $Bytes.Length) {
        $flags = $Bytes[$i++]
        if ($i -eq $Bytes.Length) { throw 'Empty VBA token group.' }
        for ($bit = 0; $bit -lt 8 -and $i -lt $Bytes.Length; $bit++) {
            if (($flags -band (1 -shl $bit)) -eq 0) {
                if ($output.Count -ge 4096) { throw 'Oversized Sales source.' }
                $output.Add($Bytes[$i++])
                continue
            }
            $token = [BitConverter]::ToUInt16($Bytes, $i)
            $i += 2
            $offsetBits = 4
            while ((1 -shl $offsetBits) -lt $output.Count) { $offsetBits++ }
            $shift = 16 - $offsetBits
            $distance = ($token -shr $shift) + 1
            $length = ($token -band ((1 -shl $shift) - 1)) + 3
            if ($distance -gt $output.Count -or $output.Count + $length -gt 4096) { throw 'Invalid Sales source copy.' }
            for ($n = 0; $n -lt $length; $n++) { $output.Add($output[$output.Count - $distance]) }
        }
    }
    return [Text.Encoding]::ASCII.GetString($output.ToArray())
}

function Test-SalesModules($Database, [bool]$Edited) {
    $version = if ($Edited) { 2 } else { 1 }
    $modifier = if ($Edited) { 'ByRef ' } else { '' }
    $expected = @{
        SalesConstants = "Public Const VersionNumber As Long = $version`r`n"
        SalesItem = "Option Explicit`r`n"
        Report_SalesCover = "Private Sub Report_Open($($modifier)Cancel As Integer)`r`nEnd Sub`r`n"
        Form_CustomerEditor = "Option Explicit`r`nPrivate Sub Form_Open(ByRef Cancel As Integer)`r`nEnd Sub`r`n" +
            "Private Sub CompanyText_BeforeUpdate(ByRef Cancel As Integer)`r`nEnd Sub`r`n" +
            "Private Sub CityText_AfterUpdate()`r`nEnd Sub`r`n"
    }
    if ($Edited) { $expected.SalesItem += "Private ItemNumber As Long`r`n" }
    $rows = $Database.OpenRecordset("SELECT [Name], [Lv] FROM [MSysAccessStorage] WHERE [Name] IN ('SalesConstants','SalesItem','Report_SalesCover','Form_CustomerEditor')", 4)
    try {
        while (!$rows.EOF) {
            $name = $rows.Fields.Item(0).Value
            $field = $rows.Fields.Item(1)
            $size = [int]$field.FieldSize()
            if (!$expected.ContainsKey($name) -or $size -lt 5 -or $size -gt 4099) { throw "Unexpected source stream $name." }
            $source = Expand-SalesModule ($field.GetChunk(0, $size))
            if (!$source.StartsWith("Attribute VB_Name = `"$name`"`r`n", [StringComparison]::Ordinal) -or
                ($source -creplace '\A(?:Attribute VB_[^\r\n]+\r\n)+','') -cne $expected[$name]) {
                throw "Unexpected inert VBA source for $name."
            }
            $expected.Remove($name)
            $rows.MoveNext()
        }
        if ($expected.Count) { throw 'Missing Sales source streams.' }
    } finally { $rows.Close() }
}

function Test-SalesFiles($Engine, $Folder, $Files, [switch]$Rewritten) {
    $orderBlobs = @{}
    foreach ($file in $Files) {
        $path = Join-Path $Folder $file
        $before = (Get-FileHash -LiteralPath $path).Hash
        $db = Open-AccessFixture $engine $path
        try {
            Test-SalesCatalog $db
            $status = if ($Rewritten) { 'Reviewed' } else { 'Open' }
            $rows = $db.OpenRecordset('SELECT [OrderId], [OrderStatus] FROM [Orders] ORDER BY [OrderId]', 4)
            try {
                foreach ($id in 1,2,3,4) {
                    $expected = if ($id -eq 2) { $status } else { 'Open' }
                    if ($rows.EOF -or $rows.Fields.Item(0).Value -ne $id -or $rows.Fields.Item(1).Value -cne $expected) {
                        throw "Unexpected order $id in $file."
                    }
                    $rows.MoveNext()
                }
                if (!$rows.EOF) { throw "Extra orders in $file." }
            } finally { $rows.Close() }
            $extension = [IO.Path]::GetExtension($file)
            $edited = $file.StartsWith('Edited') -or $file.StartsWith('After')
            Test-SalesModules $db $edited
            $order = Test-SalesDesigners $db ($extension -eq '.mdb') $edited
            if (!$edited) { $orderBlobs.Add($extension, $order) }
            elseif ($order -cne $orderBlobs[$extension]) { throw "Unrelated OrderEditor bytes changed in $file." }
            Test-SalesTotals $db 'SELECT [OrderId], Sum([Units]*[UnitPrice]) FROM [OrderLines] GROUP BY [OrderId] ORDER BY [OrderId]' @(1,2,3) @(12,5,21)
            Test-SalesMonthlyAmounts $db
            $rows = $db.OpenRecordset('SELECT [City], [Active] FROM [Customers] ORDER BY [CustomerId]', 4)
            try {
                if ($rows.Fields.Item(0).Value -cne 'Łódź' -or $rows.Fields.Item(1).Value -isnot [bool] -or
                    !$rows.Fields.Item(1).Value) { throw 'Expected an active customer in Łódź.' }
                $rows.MoveNext()
                if (![Convert]::IsDBNull($rows.Fields.Item(0).Value) -or $rows.Fields.Item(1).Value -isnot [bool] -or
                    $rows.Fields.Item(1).Value) { throw 'Expected an inactive customer with a null city.' }
            } finally { $rows.Close() }
        } finally { $db.Close() }
        if ($before -ne (Get-FileHash -LiteralPath $path).Hash) { throw "DAO changed $file." }
        [pscustomobject]@{ File = $file; Sha256 = $before; DaoVersion = $engine.Version
            ReviewEvent = if ($edited) { 'DoubleClick' } else { 'Click' } }
    }
}

function Test-SalesMacroStorage($Engine, $Directory, $Copies, $Probe) {
    $fixture = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/Designer/designer-ace12.accdb'
    $copy = Join-Path $Copies 'DesignerSource.accdb'
    Copy-Item -LiteralPath $fixture -Destination $copy
    $sourceHash = (Get-FileHash -LiteralPath $copy).Hash
    $reference = Read-ScriptStorage $Engine (Join-Path $Directory 'Sales.accdb')
    $actions = $reference.Blobs.ReviewOrder.Bytes
    $original = Join-Path $Directory 'SalesMacros.accdb'
    $compact = Join-Path $Copies 'SalesMacros.accdb'
    dotnet $Probe --write-sales-macros $Directory $copy | Out-Host
    if ($LASTEXITCODE) { throw 'ACE 14 combined macro authoring failed.' }
    $hash = (Get-FileHash -LiteralPath $original).Hash
    Copy-CompactedSales $Engine $original $compact $hash
    dotnet $Probe --verify-sales-macros $Directory $Copies | Out-Host
    if ($LASTEXITCODE) { throw 'ACE 14 macro verification after compaction failed.' }
    $baseline = Read-ScriptStorage $Engine $copy -WithTheme
    $results = foreach ($file in $original, $compact) {
        $before = (Get-FileHash -LiteralPath $file).Hash
        $storage = Read-ScriptStorage $Engine $file -WithTheme
        if (!$baseline.ThemeSha256 -or $baseline.ThemeSha256 -cne $storage.ThemeSha256 -or
            ![Linq.Enumerable]::SequenceEqual($actions, $storage.Blobs.ReviewOrder.Bytes)) {
            throw "Changed theme or ReviewOrder definition in $file."
        }
        foreach ($scriptName in 'AutoExec','StopHere') {
            if (![Linq.Enumerable]::SequenceEqual($baseline.Blobs[$scriptName].Bytes, $storage.Blobs[$scriptName].Bytes)) {
                throw "Changed original script $scriptName in $file."
            }
        }
        foreach ($label in 'Title1','Title2') {
            $marker = [BitConverter]::ToString([Text.Encoding]::Unicode.GetBytes($label))
            $blobs = @($storage.Entries.Values | Where-Object Name -ceq 'Blob' |
                ForEach-Object { [BitConverter]::ToString($_.Bytes) } | Where-Object { $_.Contains($marker) })
            $event = if ($label -eq 'Title1') { '[Embedded Macro]' } else { 'ReviewOrder' }
            $text = [Text.Encoding]::Unicode.GetBytes($event)
            $click = [byte[]](223,0,0,0,126,0,12,0,0,0,4,0,0,0,$text.Length,0,0,0) + $text
            $payload = [byte[]](19,1,0,0,235,1,17,0,0,0,4,0,0,0) + [BitConverter]::GetBytes([int]$actions.Length) + $actions
            if ($blobs.Count -ne 1 -or !$blobs[0].Contains([BitConverter]::ToString([byte[]]$click)) -or
                $blobs[0].Contains([BitConverter]::ToString([byte[]]$payload)) -ne ($label -eq 'Title1')) {
                throw "Unexpected Click storage for $label in $file."
            }
        }
        if ($before -ne (Get-FileHash -LiteralPath $file).Hash) { throw "DAO changed $file during inspection." }
        [pscustomobject]@{
            File = [IO.Path]::GetFileName($file)
            Compacted = $file -eq $compact
            Sha256 = $before
            SourceSha256 = $sourceHash
            DaoVersion = $Engine.Version
            ReviewOrderBytes = $actions.Length
            ThemeSha256 = $storage.ThemeSha256
        }
    }
    if ($sourceHash -ne (Get-FileHash -LiteralPath $copy).Hash) { throw 'Changed the designer fixture.' }
    $results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $Directory 'sales-macros.json') -Encoding UTF8
}

function Copy-CompactedSales($Engine, $Source, $Destination, $ExpectedHash) {
    $ErrorActionPreference = 'Stop'
    if ($Source -notmatch '^[A-Za-z]:[\\/]' -or $Destination -notmatch '^[A-Za-z]:[\\/]' -or
        [IO.Path]::GetExtension($Source) -notin '.mdb', '.accdb' -or
        [IO.Path]::GetFileName($Destination) -cne [IO.Path]::GetFileName($Source) -or
        [IO.File]::Exists($Destination) -or (Get-FileHash -LiteralPath $Source).Hash -ne $ExpectedHash) {
        throw 'Compaction requires the generated local Sales fixture and a new destination.'
    }
    $Engine.CompactDatabase($Source, $Destination)
    if (![IO.File]::Exists($Destination) -or (Get-FileHash -LiteralPath $Source).Hash -ne $ExpectedHash) {
        throw "DAO failed to preserve the original $Source."
    }
}

$engine = New-Object -ComObject DAO.DBEngine.120
try {
    $compacted = Join-Path $root 'compacted'
    $copies = Join-Path $compacted 'applications'
    New-Item -ItemType Directory -Path $copies | Out-Null
    $daoSales = @(
        Test-DaoSalesRoundTrip $engine 'mdb' 64 $directory $copies $probe
        Test-DaoSalesRoundTrip $engine 'accdb' 128 $directory $copies $probe
    )
    $daoSales | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'dao-sales.json') -Encoding UTF8
    $files = 'Sales.mdb','Sales.accdb','EditedSales.mdb','EditedSales.accdb'
    $results = Test-SalesFiles $engine $directory $files
    Test-SalesMacroStorage $engine $directory $copies $probe
    $printFiles = Test-SalesPrintCopies $engine $directory $copies $files
    $printFiles | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'print.json') -Encoding UTF8
    foreach ($result in $results) {
        $copy = Join-Path $copies $result.File
        Copy-CompactedSales $engine (Join-Path $directory $result.File) $copy $result.Sha256
        dotnet $probe --verify-sales-copy (Join-Path $directory $result.File) $copy | Out-Host
        if ($LASTEXITCODE) { throw "Sales definitions changed during compaction of $copy." }
        # Only the fresh Jet 4 and ACE 12 copies accept this local row edit.
        # The saved parameterized ChangeStatus query stays inert.
        $db = Open-AccessFixture $engine $copy -Writable -Exclusive
        try {
            $db.Execute("UPDATE [Orders] SET [OrderStatus]='Reviewed' WHERE [OrderId]=2 AND [OrderStatus]='Open'", 128)
            if ($db.RecordsAffected -ne 1) { throw "Expected one changed order in $copy." }
        } finally { $db.Close() }
    }
    dotnet $probe --verify-sales-compaction $directory $copies | Out-Host
    if ($LASTEXITCODE) { throw 'Sales application verification after DAO compaction failed.' }
    $checked = Test-SalesFiles $engine $copies ($files + @('AfterSales.mdb','AfterSales.accdb')) -Rewritten
    foreach ($entry in $checked) {
        $original = $entry.File -replace '^After','Edited'
        foreach ($view in 'CustomerEditor','OrderEditor','LineEditor','Invoice','Invoice-1','Invoice-2','Invoice-3','MonthlySales','SalesCover','CustomerDirectory') {
            $reference = Join-Path $directory "$original-$view.svg"
            $candidate = Join-Path $copies "$($entry.File)-$view.svg"
            if ((Get-FileHash -LiteralPath $reference).Hash -ne (Get-FileHash -LiteralPath $candidate).Hash) {
                throw "Changed $view preview in $($entry.File)."
            }
        }
    }
    $checked | Where-Object { $_.File -in $files } | ConvertTo-Json |
        Set-Content -LiteralPath (Join-Path $compacted 'sales.json') -Encoding UTF8
    $checked | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $compacted 'rewrites.json') -Encoding UTF8
    $results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'sales.json') -Encoding UTF8
    $results
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }

if ($ExportNativeReports -or $VerifyNativeDesigners) {
    if (Get-Process MSACCESS -ErrorAction SilentlyContinue) { throw 'Use an isolated desktop without another Access instance.' }
    if ($ExportNativeReports -and [Globalization.CultureInfo]::CurrentCulture.Name -ne 'pl-PL') { throw 'Sales PDF comparison requires pl-PL formatting.' }
    $application = New-Object -ComObject Access.Application
    try {
        $application.AutomationSecurity = 3
        if ($ExportNativeReports) {
            Export-SalesPrintFiles $application $directory (Join-Path $root 'native') $printFiles
        }
        if ($VerifyNativeDesigners) {
            Test-SalesDesignerResave $application $directory (Join-Path $root 'designers') $results $probe
        }
    } finally {
        try { $application.Quit(2) }
        finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) }
    }
}
