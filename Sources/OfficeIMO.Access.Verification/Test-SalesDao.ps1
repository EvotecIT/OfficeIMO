# Synthetic DAO inputs for both relational files and existing Access application storage.
function New-DaoSales($Engine, $Path, $Format, [switch]$Desktop, [switch]$AlternateQueries, [switch]$ReportsOnly) {
    if ($Desktop) {
        $db = Open-AccessFixture $Engine $Path -Writable -Exclusive
    } else {
        $db = $Engine.CreateDatabase($Path, ';LANGID=0x0409;CP=1252;COUNTRY=0', $Format)
    }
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
        if ($ReportsOnly) {
            $queries = Get-SalesReportSql
        } elseif ($Desktop -and !$AlternateQueries) {
            $queries = Get-SalesReportSql
            $queries.OrderSearch = 'PARAMETERS CustomerKey Long; SELECT [Orders].[OrderId], [Orders].[OrderedOn], [Orders].[Amount] FROM Orders WHERE [Orders].[CustomerId] = [CustomerKey] ORDER BY [Orders].[OrderId];'
            $queries.OrdersByMonth = 'TRANSFORM Count([OrderId]) SELECT [SalesMonth] FROM Orders GROUP BY [SalesMonth] PIVOT [OrderStatus];'
            $queries.ChangeStatus = 'PARAMETERS OrderKey Long, NewStatus Text(255); UPDATE Orders SET OrderStatus = [NewStatus] WHERE [Orders].[OrderId] = [OrderKey];'
        } else {
            $queries = @{
                OrderSearch = 'PARAMETERS Buyer Long; SELECT [Orders].[OrderId], [Orders].[OrderedOn], [Orders].[Amount] FROM Orders WHERE [Orders].[CustomerId] = [Buyer] ORDER BY [Orders].[OrderId] DESC;'
                InvoiceLines = 'SELECT [OrderLines].[OrderId], [Products].[Sku], [OrderLines].[Units] FROM OrderLines INNER JOIN Products ON [OrderLines].[ProductId] = [Products].[ProductId];'
                MonthlyRevenue = 'SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS Gross, Count([Orders].[Amount]) AS Priced, Min([Orders].[Amount]) AS Smallest, Max([Orders].[Amount]) AS Largest FROM Orders GROUP BY [Orders].[SalesMonth];'
                OrdersByMonth = 'TRANSFORM Count([OrderId]) SELECT [SalesMonth] FROM Orders GROUP BY [SalesMonth] PIVOT [CustomerId];'
                ChangeStatus = 'PARAMETERS IdToChange Long, StatusText Text(255); UPDATE Orders SET OrderStatus = [StatusText] WHERE [Orders].[OrderId] = [IdToChange];'
            }
        }
        foreach ($name in $queries.Keys) {
            $query = $db.CreateQueryDef($name, $queries[$name])
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
        }
    } finally { $db.Close() }
}

function Test-SalesViews($Folder, $Original, $Target, $Candidate) {
    $views = @(Get-ChildItem -LiteralPath $Folder -Filter "$Original-*.svg" -File)
    if ($views.Count -ne 10) { throw "Expected ten Sales previews for $Original." }
    foreach ($view in $views) {
        $counterpart = Join-Path $Target ($Candidate + $view.Name.Substring($Original.Length))
        if ((Get-FileHash -LiteralPath $view.FullName).Hash -ne (Get-FileHash -LiteralPath $counterpart).Hash) {
            throw "Changed Sales preview in $counterpart."
        }
    }
}

# The Jet desktop fixture uses a compound file split over 3992-byte records.
# DAO reads the ordered carrier, including its allocation header at ID zero.
function Test-SalesCompoundStorage($Database, $Path, $Probe, [bool]$Edited) {
    $rows = $Database.OpenRecordset('SELECT [ID],[Data] FROM [MSysAccessObjects] ORDER BY [ID]', 4)
    $bytes = [IO.MemoryStream]::new()
    try {
        $id = 0
        while (!$rows.EOF) {
            $field = $rows.Fields.Item(1)
            if ($id -ge 256 -or $rows.Fields.Item(0).Value -ne $id -or $field.FieldSize() -ne 3992) {
                throw 'Unexpected Jet Sales storage record.'
            }
            $chunk = [byte[]]$field.GetChunk(0, 3992)
            if ($chunk.Length -ne 3992 -or ($id -eq 1 -and [BitConverter]::ToString($chunk, 0, 8) -ne 'D0-CF-11-E0-A1-B1-1A-E1')) {
                throw 'Missing or incomplete Jet Sales compound file.'
            }
            $bytes.Write($chunk, 0, $chunk.Length)
            $id++
            $rows.MoveNext()
        }
        if ($id -lt 2) { throw 'Empty Jet Sales compound file.' }
        # Exclude the Jet allocation record. Windows enumerates the stream tree
        # and compares each stream with OfficeIMO before returning its own bytes.
        $carrier = [Convert]::ToBase64String($bytes.GetBuffer(), 3992, [int]$bytes.Length - 3992)
        $json = $carrier | dotnet $Probe --verify-sales-compound $Path
        if ($LASTEXITCODE) { throw "Cannot verify Jet structured storage in $Path." }
        $result = $json | ConvertFrom-Json
        $sources = @{}
        $blobs = @{}
        foreach ($entry in $result.Payloads.PSObject.Properties) {
            if ($entry.Name -cmatch '^VBA/VBAProject/VBA/(SalesConstants|SalesItem|Form_CustomerEditor|Report_SalesCover)$') {
                $sources.Add($Matches[1], [Convert]::FromBase64String($entry.Value))
            } elseif ($entry.Name -cmatch '^(Forms|Reports|Scripts)/[0-9]+/Blob$') {
                $blobs.Add($entry.Name, [BitConverter]::ToString([Convert]::FromBase64String($entry.Value)))
            }
        }
        if ($blobs.Count -ne 8) { throw "Missing Jet application objects in $Path." }
        Test-SalesModuleSources $sources $Edited
        $null = Test-SalesBindings $blobs $true $Edited
        $bytes.Position = 0
        return [pscustomobject]@{
            Hash = (Get-FileHash -InputStream $bytes -Algorithm SHA256).Hash
            StreamCount = $result.StreamCount
        }
    } finally { $bytes.Dispose(); $rows.Close() }
}

function Test-SalesQueryResults($db, $path) {
    Test-SalesQueries $db.QueryDefs
    Test-SalesMonthlyAmounts $db
    Test-SalesTotals $db 'SELECT [OrderId], Sum([Units]*[UnitPrice]) FROM [OrderLines] GROUP BY [OrderId] ORDER BY [OrderId]' @(1,2,3) @(12,5,21)
    $rows = $db.OpenRecordset("SELECT Count(*) FROM Orders WHERE OrderStatus='Open'", 4)
    try {
        if ($rows.Fields.Item(0).Value -ne 4) { throw "Unexpected order status in $path." }
    } finally { $rows.Close() }
}

function Get-SalesDesktopFixtures {
    $fixtures = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures/CodeBehind'
    $manifest = Get-Content -LiteralPath (Join-Path $fixtures 'manifest.json') -Raw | ConvertFrom-Json
    foreach ($extension in 'mdb','accdb') {
        $profile = if ($extension -eq 'mdb') { 'jet4' } else { 'ace12' }
        $name = "empty-application-$profile.$extension"
        $fixture = Join-Path $fixtures $name
        $expected = @($manifest.files | Where-Object path -CEQ $name)
        $fixtureHash = (Get-FileHash -LiteralPath $fixture).Hash
        if ($expected.Count -ne 1 -or $expected[0].sha256 -ne $fixtureHash -or $expected[0].profile -ne $profile) {
            throw "Unexpected desktop fixture $name."
        }
        [pscustomobject]@{ Path = $fixture; Hash = $fixtureHash; Profile = $profile; Extension = $extension }
    }
}

function Test-DesktopSalesRoundTrip($Engine, $Folder, $Copies, $Probe, $Fixtures) {
    $directory = (New-Item -ItemType Directory -Path (Join-Path $Folder 'desktop-base')).FullName
    $compacted = (New-Item -ItemType Directory -Path (Join-Path $Copies 'desktop-base')).FullName
    foreach ($item in $Fixtures) {
        $profile = $item.Profile
        $extension = $item.Extension
        $fixture = $item.Path
        $fixtureHash = $item.Hash
        $alternate = Join-Path $directory "Alternate.$extension"
        $replaced = Join-Path $directory "Replaced.$extension"
        $compactQueries = Join-Path $compacted "Replaced.$extension"
        [IO.File]::Copy($fixture, $alternate)
        New-DaoSales $Engine $alternate -Desktop -AlternateQueries
        $before = (Get-FileHash -LiteralPath $alternate).Hash
        dotnet $Probe --edit-desktop-queries $alternate $replaced | Out-Host
        if ($LASTEXITCODE) { throw "Cannot replace $profile desktop queries." }
        $after = (Get-FileHash -LiteralPath $replaced).Hash
        Copy-CompactedSales $Engine $replaced $compactQueries $after
        foreach ($candidate in $replaced,$compactQueries) {
            $db = Open-AccessFixture $Engine $candidate
            try { Test-SalesQueryResults $db $candidate } finally { $db.Close() }
        }
        if ($before -ne (Get-FileHash -LiteralPath $alternate).Hash -or $after -ne (Get-FileHash -LiteralPath $replaced).Hash) {
            throw "Changed $profile query source or result."
        }

        $source = Join-Path $directory "Original.$extension"
        [IO.File]::Copy($fixture, $source)
        New-DaoSales $Engine $source -Desktop
        $baseline = (Get-FileHash -LiteralPath $source).Hash
        $combined = Join-Path $directory "CombinedSales.$extension"
        $editedCombined = Join-Path $directory "EditedCombinedSales.$extension"
        dotnet $Probe --extend-desktop-sales $alternate $combined $editedCombined $replaced | Out-Host
        if ($LASTEXITCODE) { throw "Cannot combine query replacement and application creation for $profile." }
        $app = Join-Path $directory "Sales.$extension"
        $edit = Join-Path $directory "EditedSales.$extension"
        dotnet $Probe --extend-desktop-sales $source $app $edit | Out-Host
        if ($LASTEXITCODE) { throw "Cannot extend the $profile desktop fixture." }
        foreach ($path in $app,$edit,$combined,$editedCombined) {
            $isEdited = $path -in $edit,$editedCombined
            $isCombined = $path -in $combined,$editedCombined
            $reference = if ($isEdited) { "EditedSales.$extension" } else { "Sales.$extension" }
            $file = [IO.Path]::GetFileName($path)
            Test-SalesViews $Folder $reference $directory $file
            $hash = (Get-FileHash -LiteralPath $path).Hash
            $copy = Join-Path $compacted $file
            Copy-CompactedSales $Engine $path $copy $hash
            $compound = $null
            foreach ($candidate in $path,$copy) {
                $db = Open-AccessFixture $Engine $candidate
                try {
                    Test-SalesObjects $db
                    Test-SalesQueries $db.QueryDefs
                    Test-SalesMonthlyAmounts $db
                    if ($extension -eq 'accdb') {
                        Test-SalesModules $db $isEdited
                        $null = Test-SalesDesigners $db $false $isEdited
                    } else {
                        $current = Test-SalesCompoundStorage $db $candidate $Probe $isEdited
                        if ($candidate -eq $path) { $compound = $current }
                        elseif ($compound.Hash -ne $current.Hash -or $compound.StreamCount -ne $current.StreamCount) { throw "Changed Jet compound storage in $copy." }
                    }
                } finally { $db.Close() }
            }
            dotnet $Probe --verify-desktop-sales-copy $path $copy | Out-Host
            if ($LASTEXITCODE) { throw "Changed $profile application after compaction of $file." }
            if ($hash -ne (Get-FileHash -LiteralPath $path).Hash -or $baseline -ne (Get-FileHash -LiteralPath $source).Hash -or
                $before -ne (Get-FileHash -LiteralPath $alternate).Hash -or $after -ne (Get-FileHash -LiteralPath $replaced).Hash -or
                $fixtureHash -ne (Get-FileHash -LiteralPath $fixture).Hash) { throw "Changed source for $file." }
            [pscustomobject]@{
                File = $file; DaoVersion = $Engine.Version; FixtureSha256 = $fixtureHash
                SourceSha256 = if ($isCombined) { $before } else { $baseline }
                ReplacedQueriesInTransaction = $isCombined
                ApplicationSha256 = $hash; CompactedSha256 = (Get-FileHash -LiteralPath $copy).Hash
                JetCompoundSha256 = if ($compound) { $compound.Hash } else { $null }
                WindowsStructuredStorageStreams = if ($compound) { $compound.StreamCount } else { $null }
                AlternateSha256 = $before; ReplacedSha256 = $after
                CompactedQueriesSha256 = (Get-FileHash -LiteralPath $compactQueries).Hash
            }
        }
    }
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
    Test-SalesViews $Folder "Sales.$Extension" $Folder "DaoApplication.$Extension"
    $appHash = (Get-FileHash -LiteralPath $app).Hash
    $appCopy = Join-Path $Copies "DaoApplication.$Extension"
    Copy-CompactedSales $Engine $app $appCopy $appHash
    foreach ($path in $edited,$copy,$app,$appCopy) {
        $db = Open-AccessFixture $Engine $path
        try {
            Test-SalesQueryResults $db $path
            if ($path -in $app,$appCopy) {
                Test-SalesModules $db $false
                $null = Test-SalesDesigners $db ($Extension -eq 'mdb') $false
            }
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
