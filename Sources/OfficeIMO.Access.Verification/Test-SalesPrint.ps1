function Get-SalesReportSql {
    @{
        InvoiceLines = 'SELECT [OrderLines].[OrderId], [Products].[Sku], [OrderLines].[Units], [OrderLines].[UnitPrice] FROM OrderLines INNER JOIN Products ON [OrderLines].[ProductId] = [Products].[ProductId];'
        MonthlyRevenue = 'SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS Revenue, Count([Orders].[OrderId]) AS OrderCount, Count([Orders].[Amount]) AS PricedCount, Min([Orders].[Amount]) AS LowAmount, Max([Orders].[Amount]) AS HighAmount FROM Orders GROUP BY [Orders].[SalesMonth];'
    }
}

function Test-SalesReportQueries($Queries) {
    $expected = Get-SalesReportSql
    foreach ($name in $expected.Keys) {
        $query = $Queries.Item($name)
        if ($query.Type -ne 0 -or $query.Parameters.Count -or $query.Connect -or
            ($query.SQL.Trim() -replace '\s+', ' ') -cne $expected[$name]) {
            throw "Unexpected report query $name."
        }
    }
}

# Only the separately generated print applications are eligible for desktop export.
function Test-SalesPrintCatalog($Engine, [string]$Path) {
    $hash = (Get-FileHash -LiteralPath $Path).Hash
    $db = Open-AccessFixture $Engine $Path
    try {
        foreach ($kind in 'Forms','Scripts','Modules') {
            if ($db.Containers.Item($kind).Documents.Count) { throw "Unexpected $kind in $Path." }
        }
        $reports = $db.Containers.Item('Reports').Documents
        if ($reports.Count -ne 4 -or $db.QueryDefs.Count -ne 2) { throw "Unexpected print catalog in $Path." }
        foreach ($name in 'Invoice','SalesCover','MonthlySales','CustomerDirectory') {
            if ($reports.Item($name).Name -cne $name) { throw "Missing $name in $Path." }
        }
        foreach ($name in 'Products','Customers','Employees','Orders','OrderLines') {
            if ($db.TableDefs.Item($name).Connect) { throw "Linked print source $name in $Path." }
        }
        Test-SalesReportQueries $db.QueryDefs
        Test-SalesMonthlyAmounts $db
    } finally { $db.Close() }
    if ($hash -ne (Get-FileHash -LiteralPath $Path).Hash) { throw "DAO changed $Path." }
    return $hash
}

function Test-SalesPrintCopies($Engine, $Directory, $Copies, $Files) {
    $source = Join-Path $Directory 'print'
    $destination = Join-Path $Copies 'print'
    New-Item -ItemType Directory -Path $destination | Out-Null
    foreach ($file in $Files) {
        $path = Join-Path $source $file
        $copy = Join-Path $destination $file
        $hash = Test-SalesPrintCatalog $Engine $path
        Copy-CompactedSales $Engine $path $copy $hash
        $compactHash = Test-SalesPrintCatalog $Engine $copy
        [pscustomobject]@{ File = $file; Sha256 = $hash; CompactedSha256 = $compactHash; DaoVersion = $Engine.Version }
    }
}

# Called only by the explicit desktop switch after the independent catalog and drawing checks.
function Export-SalesPrintFiles($Application, $Source, $Output, $PrintFiles) {
    $ErrorActionPreference = 'Stop'
    if ($Output -notmatch '^[A-Za-z]:[\\/]' -or (Test-Path -LiteralPath $Output)) {
        throw 'Use a fresh local print output directory.'
    }
    $folder = (New-Item -ItemType Directory -Path $Output).FullName
    $views = 'Invoice','Invoice-1','Invoice-2','Invoice-3','MonthlySales','CustomerDirectory','SalesCover'
    $exports = foreach ($file in 'Sales.mdb','Sales.accdb','EditedSales.mdb','EditedSales.accdb') {
        $entry = @($PrintFiles | Where-Object File -CEQ $file)
        $path = Join-Path $source $file
        if ($entry.Count -ne 1 -or $entry[0].Sha256 -ne (Get-FileHash -LiteralPath $path).Hash) {
            throw "Missing or changed print fixture $file."
        }
        $copy = Join-Path $folder $file
        [IO.File]::Copy($path, $copy)
        if ((Get-FileHash -LiteralPath $copy).Hash -ne $entry[0].Sha256 -or [int]$Application.AutomationSecurity -ne 3) {
            throw "Cannot verify isolated print copy $file."
        }
        $Application.OpenCurrentDatabase($copy, $true)
        try {
            if ($Application.CurrentProject.FullName -ine $copy) { throw "Unexpected active print database for $file." }
            foreach ($view in $views) {
                $report = $view.Split('-')[0]
                $pdf = Join-Path $folder "$file-$view.pdf"
                if ($view -match '^Invoice-([123])$') {
                    # Preview only this order, hidden, then close without saving the filter.
                    $Application.DoCmd.OpenReport($report, 2, '', "[OrderId]=$($Matches[1])", 1)
                    try { $Application.DoCmd.OutputTo(3, $report, 'PDF Format (*.pdf)', $pdf, $false) }
                    finally { $Application.DoCmd.Close(3, $report, 2) }
                } else {
                    $Application.DoCmd.OutputTo(3, $report, 'PDF Format (*.pdf)', $pdf, $false)
                }
                if (![IO.File]::Exists($pdf) -or (Get-Item -LiteralPath $pdf).Length -lt 5) { throw "Missing PDF $pdf." }
                [pscustomobject]@{
                    File = $file; View = $view; SourceSha256 = $entry[0].Sha256
                    PdfSha256 = (Get-FileHash -LiteralPath $pdf).Hash
                }
            }
        } finally { $Application.CloseCurrentDatabase() }
        if ($entry[0].Sha256 -ne (Get-FileHash -LiteralPath $path).Hash) { throw "Changed print source $file." }
    }
    if ($exports.Count -ne 28) { throw 'Incomplete Sales report export.' }
    [pscustomobject]@{
        AccessVersion = $Application.Version; Culture = [Globalization.CultureInfo]::CurrentCulture.Name
        AutomationSecurity = $Application.AutomationSecurity; Reports = $exports
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $folder 'native.json') -Encoding UTF8
}
