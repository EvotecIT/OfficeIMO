param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
if ($env:OS -ne 'Windows_NT') { throw 'Independent query verification needs Windows Access and DAO.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh directory for synthetic query evidence.' }
New-Item -ItemType Directory -Path $root | Out-Null
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
dotnet $probe --create-queries $root
if ($LASTEXITCODE) { throw 'Synthetic query creation failed.' }

function Test-QueryDefinitions($Database, [switch]$LocalEdits, [switch]$Revised) {
    foreach ($item in $Database.QueryDefs) {
        if ($item.Name -in 'InitialLookup','Obsolete') { throw "Stale query $($item.Name)." }
    }
    $definitions = @{
        RemoveById = @(32, 'DELETE * FROM Customers WHERE [Customers].[CustomerId] = [MatchId];')
        ChangeById = @(48, 'UPDATE Customers SET [Last Name] = [NewName] WHERE [Customers].[CustomerId] = [MatchId];')
        ByName = @(16, 'TRANSFORM Count([CustomerId]) SELECT [Last Name] FROM Customers GROUP BY [Last Name] PIVOT [CustomerId];')
        RemoteQuery = @(112, 'SELECT 1 AS Example')
    }
    if ($LocalEdits) {
        $definitions.Remove('RemoteQuery')
        if ($Revised) {
            $definitions.ChangeById[1] = 'UPDATE Customers SET Price = [NewPrice] WHERE [Customers].[Last Name] = [MatchName];'
            $definitions.RemoveById[1] = $definitions.RemoveById[1].Replace('[MatchId]', '[RemoveId]')
        }
        if ($Database.QueryDefs.Count -ne 5) { throw 'Unexpected local catalog size.' }
    }
    foreach ($key in $definitions.Keys) {
        $definition = $Database.QueryDefs.Item($key)
        try {
            $sql = ($definition.SQL -replace '\s+', ' ').Trim()
            if ($definition.Type -ne $definitions[$key][0] -or !$sql.EndsWith($definitions[$key][1])) {
                throw "Unexpected saved definition for $key $sql"
            }
            if ($LocalEdits) {
                $expected = switch ($key) {
                    'ChangeById' { if ($Revised) { 'MatchName=10,NewPrice=5' } else { 'MatchId=4,NewName=10' } }
                    'RemoveById' { if ($Revised) { 'RemoveId=4' } else { 'MatchId=4' } }
                    'ByName' { '' }
                }
                $parameters = foreach ($parameter in $definition.Parameters) { "$($parameter.Name)=$($parameter.Type)" }
                if (($parameters -join ',') -cne $expected) { throw "Unexpected parameters for $key." }
            }
            if ($key -eq 'RemoteQuery' -and ($definition.Connect -cne 'ODBC;' -or !$definition.ReturnsRecords)) {
                throw 'Expected an unconfigured record-returning ODBC query.'
            }
        } finally { $definition.Close() }
    }
    if ($LocalEdits) {
        foreach ($key in 'LookupItem','AddedLookup') {
            $sibling = $Database.QueryDefs.Item($key)
            try { $sibling.SQL } finally { $sibling.Close() }
        }
        return
    }
    foreach ($key in 'Combined','UniqueIds') {
        $union = $Database.QueryDefs.Item($key)
        try {
            $operator = if ($key -eq 'Combined') { 'UNION ALL' } else { 'UNION' }
            $expected = "SELECT [Customers].[CustomerId] FROM [Customers] $operator SELECT [Other].[ItemId] FROM [Other];"
            if (($union.SQL -replace '\s+', ' ').Trim() -cne $expected) { throw "Unexpected union SQL $($union.SQL)" }
        } finally { $union.Close() }
    }
    Test-CustomerSelect $Database
}

function Test-CustomerSelect($Database) {
    $query = $Database.QueryDefs.Item('MatchCustomer')
    try {
        $parameters = foreach ($parameter in $query.Parameters) { "$($parameter.Name)=$($parameter.Type)" }
        if (($parameters -join ',') -cne 'FilterId=4,FilterName=10,FilterDate=8,FilterPrice=5') { throw 'Parameter mismatch.' }
        $sql = ($query.SQL -replace '\s+', ' ').Trim()
        $expected = 'SELECT [Customers].[Last Name], [Customers].[CustomerId] FROM Customers WHERE [Customers].[CustomerId] = [FilterId] AND [Customers].[Last Name] = [FilterName] AND [Customers].[CreatedOn] = [FilterDate] AND [Customers].[Price] = [FilterPrice] ORDER BY [Customers].[Last Name] DESC;'
        if (!$sql.EndsWith($expected)) { throw "Unexpected query definition $sql" }
        $sql
    } finally { $query.Close() }
}

function Test-ResavedSelect($Database, $Sibling) {
    $query = $Database.QueryDefs.Item('MatchCustomer')
    try {
        $sql = ($query.SQL -replace '\s+', ' ').Trim()
        if (!$sql.EndsWith('SELECT [Other].[ItemId] FROM Other WHERE [Other].[ItemId] = [LookupId];') -or
            $query.Parameters.Count -ne 1 -or $query.Parameters.Item(0).Name -cne 'LookupId' -or
            $query.Parameters.Item(0).Type -ne 4 -or $Database.QueryDefs.Item('AllCustomers').SQL -cne $Sibling) {
            throw "Unexpected desktop query replacement $sql"
        }
    } finally { $query.Close() }
}

function Save-AccessQueryDesign($Application, $Path, [string[]] $Names = @('MatchCustomer')) {
    $Application.OpenCurrentDatabase($Path, $true)
    try {
        $Application.SaveAsText(1, $Names[0], "$Path.txt")
        $db = $Application.CurrentDb()
        try {
            foreach ($key in $Names) {
                $query = $db.QueryDefs.Item($key)
                try { $query.SQL = $query.SQL } finally { $query.Close() }
            }
        } finally { $db.Close() }
    } finally { $Application.CloseCurrentDatabase() }
}

. (Join-Path $PSScriptRoot 'QueryNavigation.ps1')
$app = $null
try {
    $dao = New-Object -ComObject DAO.DBEngine.120
    $app = New-Object -ComObject Access.Application
    $app.AutomationSecurity = 3
    if ([int]$app.AutomationSecurity -ne 3) { throw 'Access automation security unavailable.' }
    $results = foreach ($name in 'queries.mdb','queries.accdb') {
        $path = Join-Path $root $name
        $db = $dao.OpenDatabase($path, $false, $true)
        try { $before = Test-QueryDefinitions $db } finally { $db.Close() }
        Save-AccessQueryDesign $app $path @("MatchCustomer","Combined","UniqueIds","RemoveById","ChangeById","ByName","RemoteQuery")
        $db = $dao.OpenDatabase($path, $false, $true)
        try { $after = Test-QueryDefinitions $db } finally { $db.Close() }
        if ($before -cne $after) { throw 'Access changed the saved query.' }
        dotnet $probe --check-queries $path
        if ($LASTEXITCODE) { throw 'Native query readback failed.' }
        $edited = Join-Path $root ($name.Replace('queries.', 'replaced.'))
        $db = $dao.OpenDatabase($edited, $false, $true)
        try {
            if ((Test-CustomerSelect $db) -cne $before) { throw 'Replacement differs from the original SELECT.' }
            $other = $db.QueryDefs.Item('AllCustomers')
            try {
                $sibling = $other.SQL
                if (($sibling -replace '\s+', ' ').Trim() -cne 'SELECT [Customers].[Last Name], [Customers].[CustomerId] FROM Customers ORDER BY [Customers].[CustomerId];') {
                    throw "Unexpected sibling definition $sibling"
                }
            } finally { $other.Close() }
        } finally { $db.Close() }
        Save-AccessQueryDesign $app $edited
        $db = $dao.OpenDatabase($edited, $false, $true)
        try {
            if ((Test-CustomerSelect $db) -cne $before -or $db.QueryDefs.Item('AllCustomers').SQL -cne $sibling) {
                throw 'Replacement or sibling changed after Access saved the query.'
            }
        } finally { $db.Close() }
        $desktop = Join-Path $root ($name.Replace('queries.', 'desktop.'))
        dotnet $probe --replace-resaved-select $edited $desktop
        if ($LASTEXITCODE) { throw 'Editing an Access-resaved SELECT failed.' }
        $db = $dao.OpenDatabase($desktop, $false, $true)
        try { Test-ResavedSelect $db $sibling } finally { $db.Close() }
        Save-AccessQueryDesign $app $desktop
        $db = $dao.OpenDatabase($desktop, $false, $true)
        try { Test-ResavedSelect $db $sibling } finally { $db.Close() }
        $catalog = Join-Path $root ($name.Replace('queries.', 'catalog.'))
        dotnet $probe --change-query-catalog $desktop $catalog
        if ($LASTEXITCODE) { throw 'Changing the saved query catalog failed.' }
        foreach ($phase in 'initial','reopened') {
            if ($phase -eq 'reopened') { Save-AccessQueryDesign $app $catalog @('LookupItem') }
            $db = $dao.OpenDatabase($catalog, $false, $true)
            try {
                if ($db.QueryDefs.Count -ne 1 -or $db.QueryDefs.Item(0).Name -cne 'LookupItem') {
                    throw "Stale or missing query in $phase."
                }
                $sql = ($db.QueryDefs.Item('LookupItem').SQL -replace '\s+', ' ').Trim()
                if ($sql -cne 'PARAMETERS LookupId Long; SELECT [Other].[ItemId] FROM Other WHERE [Other].[ItemId] = [LookupId];') {
                    throw "Unexpected renamed SELECT in $phase."
                }
            } finally { $db.Close() }
        }
        $added = Join-Path $root ($name.Replace('queries.', 'added.'))
        dotnet $probe --add-select $catalog $added
        if ($LASTEXITCODE) { throw 'Adding a saved SELECT failed.' }
        foreach ($phase in 'initial','reopened') {
            if ($phase -eq 'reopened') { Save-AccessQueryDesign $app $added @('AddedLookup') }
            $db = $dao.OpenDatabase($added, $false, $true)
            try {
                $query = $db.QueryDefs.Item('AddedLookup')
                try {
                    $sql = ($query.SQL -replace '\s+', ' ').Trim()
                    if ($db.QueryDefs.Count -ne 2 -or $query.Parameters.Count -ne 1 -or $query.Parameters.Item(0).Type -ne 4 -or
                        $sql -cne 'PARAMETERS CustomerKey Long; SELECT [Customers].[CustomerId], [Customers].[Last Name] FROM Customers WHERE [Customers].[CustomerId] = [CustomerKey] ORDER BY [Customers].[Last Name];') {
                        throw "Unexpected new SELECT in $phase $sql"
                    }
                } finally { $query.Close() }
            } finally { $db.Close() }
        }
        $navigation = Test-QueryNavigation $app $dao $probe $added $root
        $local = Join-Path $root ($name.Replace('queries.', 'local.'))
        $db = $dao.OpenDatabase($added, $false, $true)
        try { $siblings = foreach ($key in 'LookupItem','AddedLookup') { $db.QueryDefs.Item($key).SQL } }
        finally { $db.Close() }
        $combined = Join-Path $root ($name.Replace('queries.', 'combined.'))
        $unique = Join-Path $root ($name.Replace('queries.', 'unique.'))
        dotnet $probe --add-union $added $combined
        if ($LASTEXITCODE) { throw 'Adding a UNION failed.' }
        foreach ($key in 'Combined','UniqueIds') {
            if ($key -eq 'Combined') {
                $unionPath = $combined
                $expected = 'SELECT [Customers].[CustomerId] FROM [Customers] UNION ALL SELECT [Other].[ItemId] FROM [Other];'
            } else {
                dotnet $probe --revise-union $combined $unique
                if ($LASTEXITCODE) { throw 'Revising an Access-saved UNION failed.' }
                $unionPath = $unique
                $expected = 'SELECT [Other].[ItemId] FROM [Other] UNION SELECT [Customers].[CustomerId] FROM [Customers];'
            }
            foreach ($phase in 'initial','reopened') {
                if ($phase -eq 'reopened') { Save-AccessQueryDesign $app $unionPath @($key) }
                $db = $dao.OpenDatabase($unionPath, $false, $true)
                try {
                    $query = $db.QueryDefs.Item($key)
                    try {
                        if ($db.QueryDefs.Count -ne 3 -or $query.Type -ne 128 -or
                            ($query.SQL -replace '\s+', ' ').Trim() -cne $expected) {
                            throw "Unexpected $key UNION in $phase."
                        }
                    } finally { $query.Close() }
                    if ($db.QueryDefs.Item('LookupItem').SQL -cne $siblings[0] -or
                        $db.QueryDefs.Item('AddedLookup').SQL -cne $siblings[1]) { throw "Sibling SELECT changed in $phase." }
                } finally { $db.Close() }
            }
        }
        dotnet $probe --verify-union $unique
        if ($LASTEXITCODE) { throw 'Checking the revised UNION failed.' }
        $remote = Join-Path $root ($name.Replace('queries.', 'remote.'))
        $changed = Join-Path $root ($name.Replace('queries.', 'changed.'))
        dotnet $probe --add-pass-through $unique $remote
        if ($LASTEXITCODE) { throw 'Adding a pass-through definition failed.' }
        foreach ($key in 'RemoteQuery','RevisedRemote') {
            if ($key -eq 'RemoteQuery') {
                $remotePath = $remote
                $remoteSql = 'SELECT 1 AS Example'
            } else {
                dotnet $probe --revise-pass-through $remote $changed
                if ($LASTEXITCODE) { throw 'Revising an Access-saved pass-through definition failed.' }
                $remotePath = $changed
                $remoteSql = 'SELECT 2 AS Example'
            }
            foreach ($phase in 'initial','reopened') {
                if ($phase -eq 'reopened') { Save-AccessQueryDesign $app $remotePath @($key) }
                $db = $dao.OpenDatabase($remotePath, $false, $true)
                try {
                    $query = $db.QueryDefs.Item($key)
                    try {
                        if ($db.QueryDefs.Count -ne 4 -or $query.Type -ne 112 -or $query.Connect -cne 'ODBC;' -or
                            !$query.ReturnsRecords -or $query.SQL.Trim() -cne $remoteSql) {
                            throw "Unexpected pass-through definition for $key in $phase."
                        }
                    } finally { $query.Close() }
                    if (($db.QueryDefs.Item('UniqueIds').SQL -replace '\s+', ' ').Trim() -cne $expected) {
                        throw "Sibling UNION changed in $phase."
                    }
                } finally { $db.Close() }
            }
        }
        dotnet $probe --verify-pass-through $changed
        if ($LASTEXITCODE) { throw 'Checking the revised pass-through definition failed.' }
        dotnet $probe --edit-local-queries $added $local
        if ($LASTEXITCODE) { throw 'Editing local query definitions failed.' }
        $db = $dao.OpenDatabase($local, $false, $true)
        try { $initial = Test-QueryDefinitions $db -LocalEdits } finally { $db.Close() }
        Save-AccessQueryDesign $app $local @('ChangeById','RemoveById','ByName')
        $db = $dao.OpenDatabase($local, $false, $true)
        try { $resaved = Test-QueryDefinitions $db -LocalEdits } finally { $db.Close() }
        if (($initial -join [char]0) -cne ($siblings -join [char]0) -or
            ($resaved -join [char]0) -cne ($siblings -join [char]0)) { throw 'A sibling SELECT changed.' }
        $revised = Join-Path $root ($name.Replace('queries.', 'revised.'))
        dotnet $probe --verify-local-queries $local $revised
        if ($LASTEXITCODE) { throw 'Editing Access-resaved local queries failed.' }
        foreach ($phase in 'initial','reopened') {
            if ($phase -eq 'reopened') { Save-AccessQueryDesign $app $revised @('ChangeById','RemoveById') }
            $db = $dao.OpenDatabase($revised, $false, $true)
            try { $afterEdit = Test-QueryDefinitions $db -LocalEdits -Revised } finally { $db.Close() }
            if (($afterEdit -join [char]0) -cne ($siblings -join [char]0)) { throw "Sibling SELECT changed in $phase." }
        }
        [ordered]@{
            remote = (Get-FileHash -LiteralPath $remote).Hash
            changed = (Get-FileHash -LiteralPath $changed).Hash
            navigation = $navigation
            combined = (Get-FileHash -LiteralPath $combined).Hash
            unique = (Get-FileHash -LiteralPath $unique).Hash
            revised = (Get-FileHash -LiteralPath $revised).Hash
            localEdits = (Get-FileHash -LiteralPath $local).Hash
            added = (Get-FileHash -LiteralPath $added).Hash
            catalog = (Get-FileHash -LiteralPath $catalog).Hash
            database = $name
            sql = $after
            replacement = (Get-FileHash -LiteralPath $edited).Hash
            desktop = (Get-FileHash -LiteralPath $desktop).Hash
        }
    }
    [ordered]@{
        accessVersion = $app.Version
        daoVersion = $dao.Version
        macroAutomationSecurity = $app.AutomationSecurity
        writerSha256 = (Get-FileHash -LiteralPath (Join-Path (Split-Path $probe) 'OfficeIMO.Access.dll')).Hash
        cases = @($results)
    } | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'queries.json') -Encoding utf8
} finally {
    if ($app) {
        $app.Quit(2)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) | Out-Null
    }
    if ($dao) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null }
}
