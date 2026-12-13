param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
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

function Test-MonthlyRevenue($queries) {
    $totals = $queries.Item('MonthlyRevenue')
    $totals.Fields.Refresh()
    if ($totals.Type -ne 0 -or $totals.Fields.Count -ne 4 -or $totals.Fields.Item('SalesMonth').Type -ne 4 -or
        $totals.Fields.Item('Revenue').Type -ne 5 -or $totals.Fields.Item('OrderCount').Type -ne 4 -or
        $totals.Fields.Item('PricedCount').Type -ne 4 -or
        $totals.SQL -notlike '*Sum(*Amount*) AS Revenue*Count(*OrderId*) AS OrderCount*Count(*Amount*) AS PricedCount*GROUP BY*SalesMonth*') {
        throw "Unexpected grouped query definition $($totals.SQL)"
    }
}

function Test-DaoTotalsRoundTrip($Engine, $Extension, $Format) {
    $source = Join-Path $directory "DaoTotals.$Extension"
    $edited = Join-Path $directory "EditedDaoTotals.$Extension"
    $db = $Engine.CreateDatabase($source, ';LANGID=0x0409;CP=1252;COUNTRY=0', $Format)
    try {
        $db.Execute('CREATE TABLE Orders (OrderId COUNTER, SalesMonth LONG, Amount CURRENCY)')
        $query = $db.CreateQueryDef('MonthlyRevenue', 'SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS [Gross], Count([Orders].[Amount]) AS [Priced] FROM [Orders] GROUP BY [Orders].[SalesMonth];')
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
    } finally { $db.Close() }
    $before = (Get-FileHash -LiteralPath $source).Hash
    dotnet $probe --edit-dao-totals $source $edited
    if ($LASTEXITCODE) { throw "Cannot edit DAO totals in $source." }
    if ($before -ne (Get-FileHash -LiteralPath $source).Hash) { throw "Editing changed $source." }
    $db = Open-AccessFixture $Engine $edited
    try { Test-MonthlyRevenue $db.QueryDefs } finally { $db.Close() }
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
    foreach ($output in 'Revenue','OrderCount','PricedCount') {
        $expected = $output -in 'Revenue',$tally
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
    # Read QueryDef metadata only, including the parameterized UPDATE.
    $queries = $Database.QueryDefs
    $search = $queries.Item('OrderSearch')
    $join = $queries.Item('InvoiceLines')
    $pivot = $queries.Item('OrdersByMonth')
    $change = $queries.Item('ChangeStatus')
    Test-MonthlyRevenue $queries
    $join.Fields.Refresh()
    if ($search.Type -ne 0 -or $search.Parameters.Count -ne 1 -or $search.Parameters.Item('CustomerKey').Type -ne 4 -or
        $search.SQL -notlike '*ORDER BY*OrderId*' -or $join.Type -ne 0 -or $join.Fields.Count -ne 4 -or
        $join.Fields.Item('Sku').Type -ne 10 -or $join.SQL -notlike '*INNER JOIN Products*' -or
        $pivot.Type -ne 16 -or $pivot.SQL -notlike '*TRANSFORM Count*GROUP BY*SalesMonth*PIVOT*OrderStatus*' -or
        $change.Type -ne 48 -or $change.Parameters.Count -ne 2 -or $change.Parameters.Item('OrderKey').Type -ne 4 -or
        $change.Parameters.Item('NewStatus').Type -ne 10 -or $change.SQL -notlike '*UPDATE Orders SET OrderStatus*') {
        throw 'Unexpected sales query metadata.'
    }
}

$engine = New-Object -ComObject DAO.DBEngine.120
try {
    Test-DaoTotalsRoundTrip $engine 'mdb' 64
    Test-DaoTotalsRoundTrip $engine 'accdb' 128
    $orderBlobs = @{}
    $results = foreach ($file in 'Sales.mdb','Sales.accdb','EditedSales.mdb','EditedSales.accdb') {
        $path = Join-Path $directory $file
        $before = (Get-FileHash -LiteralPath $path).Hash
        $db = Open-AccessFixture $engine $path
        try {
            Test-SalesCatalog $db
            $extension = [IO.Path]::GetExtension($file)
            $edited = $file.StartsWith('Edited')
            $order = Test-SalesDesigners $db ($extension -eq '.mdb') $edited
            if (!$edited) { $orderBlobs.Add($extension, $order) }
            elseif ($order -cne $orderBlobs[$extension]) { throw "Unrelated OrderEditor bytes changed in $file." }
            Test-SalesTotals $db 'SELECT [OrderId], Sum([Units]*[UnitPrice]) FROM [OrderLines] GROUP BY [OrderId] ORDER BY [OrderId]' @(1,2,3) @(12,5,21)
            Test-SalesTotals $db 'SELECT [SalesMonth], Sum([Amount]) FROM [Orders] GROUP BY [SalesMonth] ORDER BY [SalesMonth]' @(202601,202602) @(17,21)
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
    $results | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'sales.json') -Encoding UTF8
    $results
} finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }
