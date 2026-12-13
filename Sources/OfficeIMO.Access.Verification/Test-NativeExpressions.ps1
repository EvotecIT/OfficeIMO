param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory,
    [Alias('AggregatesOnly')][switch] $DaoOnly
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') { throw 'Independent expression verification requires Windows Access.' }
$root = [IO.Path]::GetFullPath($OutputDirectory)
if (Test-Path -LiteralPath $root) { throw 'Use a fresh output directory.' }
[void][IO.Directory]::CreateDirectory($root)
$build = [IO.Path]::GetFullPath($ArtifactsDirectory)
dotnet build (Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj') -c Release --artifacts-path $build
if ($LASTEXITCODE) { throw 'The verification consumer build failed.' }
$probe = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
if (!$DaoOnly) {
    $values = Join-Path $root 'managed.json'
    dotnet $probe --expression-values $values
    if ($LASTEXITCODE) { throw 'Explicit expression evaluation failed.' }

    # No database is opened in Access. Never forward a document or caller input to Eval.
    $constants = @(
        'IIf(IsNull(Null),"empty","value")', 'IIf(Null,"yes","no")',
        'Len(Trim("  Stock  "))', 'Null & "x"', 'Null & Null', 'True & "!"',
        'Null + 5', 'Len(Null)', '1 + 2 * 3', 'Year(#12/23/2024#)',
        'Format(#12/23/2024#,"yyyy-mm-dd")', 'Format(125,"0.00")',
        'IIf(125>120,Trim("  Stock  "),"none")',
        '1 + 2 * 3 <= 7', '7 >= 8', '-5 <> -5', 'Null <> 1', 'IIf(3 >= 3, 5, 6)', 'IIf(3 <= Null, 5, 6)',
        'Format(-12345,"#,##0.00")',
        'Format(0,"#,##0")',
        'Format(125,"00000")',
        'Format(1,"0.00%")',
        'Len(Format(Null,"0.00"))',
        'Format(DateSerial(2024,3,0),"dd.mm.yyyy")',
        'Format(TimeSerial(12,65,75),"hh:nn:ss")',
        'Format(DateAdd("m",1,DateSerial(2024,1,31)),"yyyy-mm-dd")',
        'Format(DateAdd("s",-1,DateSerial(2024,3,1)),"yyyy-mm-dd hh:nn:ss")',
        'DateDiff("h",DateAdd("n",-1,DateSerial(2024,3,1)),DateSerial(2024,3,1))',
        'DateDiff("q",DateSerial(2024,4,1),DateSerial(2024,3,31))',
        'DateDiff("d",DateSerial(2024,2,28),DateSerial(2024,3,1))',
        'DateDiff("m",DateSerial(2023,12,31),DateSerial(2024,2,1))',
        'Hour(TimeSerial(13,5,10))',
        'Minute(TimeSerial(13,5,10))',
        'Second(TimeSerial(13,5,10))',
        'DateAdd("d",1,Null)',
        'DateDiff("d",Null,DateSerial(2024,1,1))',
        'Weekday(DateSerial(2024,1,7))',
        'Weekday(DateSerial(2024,1,7),2)',
        'Weekday(Null)',
        'DateDiff("w",DateSerial(2024,1,1),DateSerial(2023,12,26))',
        'DateDiff("w",DateSerial(2024,1,8),DateSerial(2023,12,31))',
        'DateDiff("ww",DateSerial(2024,1,7),DateSerial(2024,1,8))',
        'DateDiff("ww",DateSerial(2024,1,7),DateSerial(2024,1,8),2)',
        'DateDiff("ww",DateSerial(2024,1,1),DateSerial(2023,12,31),2)',
        'Day(DateAdd("w",1,DateSerial(2024,1,5)))',
        'Day(DateAdd("ww",-1,DateSerial(2024,3,7)))'
    )
    $app = New-Object -ComObject Access.Application
    try {
        $app.AutomationSecurity = 3
        if ([int]$app.AutomationSecurity -ne 3) { throw 'Access automation security unavailable.' }
        $native = New-Object 'object[]' $constants.Length
        for ($i = 0; $i -lt $constants.Length; $i++) {
            $value = $app.Eval($constants[$i])
            if ($value -isnot [DBNull]) { $native[$i] = $value }
        }
        $observed = ConvertTo-Json -InputObject $native -Compress
        $expected = Get-Content -LiteralPath $values -Raw | ConvertFrom-Json
        # Access Eval exposes comparison results as -1 and 0. Require managed Booleans
        # at these positions and compare their exact numeric representations.
        foreach ($comparison in '1 + 2 * 3 <= 7', '7 >= 8', '-5 <> -5') {
            $index = [Array]::IndexOf($constants, $comparison)
            if ($index -lt 0 -or $expected[$index] -isnot [bool]) { throw "Expected a Boolean for $comparison." }
            $expected[$index] = if ($expected[$index]) { -1 } else { 0 }
        }
        if ($observed -cne (ConvertTo-Json -InputObject $expected -Compress)) {
            throw "Access values differ from managed results. Access returned $observed"
        }
        [ordered]@{
            accessVersion = $app.Version
            macroAutomationSecurity = $app.AutomationSecurity
            culture = [Globalization.CultureInfo]::CurrentCulture.Name
            values = $native
        } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'access.json') -Encoding utf8
    } finally {
        try { $app.Quit(2) }
        finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    }
}

# Only fixed, read-only projections run against freshly generated synthetic tables.
dotnet $probe --aggregate-values $root
if ($LASTEXITCODE) { throw 'Aggregate evaluation failed.' }
$expected = Get-Content -LiteralPath (Join-Path $root 'aggregates.json') -Raw | ConvertFrom-Json
$dao = New-Object -ComObject DAO.DBEngine.120
try {
    $observations = foreach ($name in 'samples.mdb','samples.accdb') {
        $database = Open-AccessFixture $dao (Join-Path $root $name)
        try {
            $index = 0
            foreach ($filter in '', ' WHERE GroupId = 1', ' WHERE GroupId = 2', ' WHERE GroupId = 3', ' WHERE GroupId = 4') {
                $cursor = $database.OpenRecordset("SELECT Count(*), Count(Units), Sum(Units), Min(Units), Max(Units), Avg(Units), Count(Units*GroupId), Sum(Units*GroupId), Min(Units+GroupId), Max(Units-GroupId), Avg((Units+2)*GroupId), Count(Price), Sum(Price), Min(Price), Max(Price), Avg(Price), Sum(Units*Price), Avg(Units*Price), Sum(Factor*Price), Min(Factor*Price), Max(Price+Units), Count(RecordedAt), Min(RecordedAt), Max(RecordedAt), Count(ItemName), Count(InStock), Sum(InStock), Avg(InStock), Min(InStock), Max(InStock), Sum(-InStock), Sum(-InStock*Units), Count(Distance), Sum(Distance), Min(Distance), Max(Distance), Avg(Distance), Sum(Distance*Units), Avg(Distance+GroupId), First(ItemName), Last(ItemName), First(InStock), Last(InStock), First(RecordedAt), Last(RecordedAt), First(Distance), Last(Distance), First(Units), Last(Units), First(Price), Last(Price), First(Units*Price), Last(Units*Price), Sum(Units/3), Avg(Price/Factor), Min(Units\3), Max(Units Mod 3), First(InStock/2), Avg(Distance Mod 3), Sum(Units\GroupId), First((Units/2) Mod 3), Min(Price/GroupId), Max(Price/(Distance+3)), First(Units Mod 3\2), First(Units\2*3), Last(Distance/3), Var(Units), VarP(Units), StDev(Units), StDevP(Units), Var(Price), VarP(Price), StDev(Price), StDevP(Price), Var(Distance), VarP(Distance), StDev(Distance), StDevP(Distance), Var(InStock), StDevP(InStock), Var(Units/3), StDev(Units*Price), Var(Units+900000000), VarP(Units+1000000000), Min(Reading), Max(Reading), First(Reading), Last(Reading), Sum(Reading), Avg(Reading), Var(Reading), StDevP(Reading), Sum(Reading*Reading), Min(Reading*Reading), First(Reading*Reading), Var(Reading*Reading), Sum(Reading*3), Avg(Reading/3), Min(Year(RecordedAt)), First(Month(RecordedAt)), Sum(Day(RecordedAt)), Max(Hour(RecordedAt)), Avg(Minute(RecordedAt)), Last(Second(RecordedAt)), Count(Year(RecordedAt)), Sum(Hour(RecordedAt)*60+Minute(RecordedAt)), Sum(Day(RecordedAt)*Units), Var(Year(RecordedAt)), Sum(DateDiff('n',[RecordedAt],[CompletedAt])), Min(DateDiff('d',[RecordedAt],[CompletedAt])), Avg(DateDiff('ww',[RecordedAt],[CompletedAt],2,2)), Count(DateDiff('s',[RecordedAt],[CompletedAt])), Sum(DatePart('q',[RecordedAt])), Max(DatePart('ww',[RecordedAt],2,2)), Avg(DatePart('y',[CompletedAt])), Sum(Weekday([RecordedAt],2)), First(Weekday([RecordedAt])), Sum(DateDiff('d',[RecordedAt],[CompletedAt])*[Units]), Min(ItemName), Max(ItemName), First(Abs([Units])), First(Abs([Price])), First(Abs([Distance])), First(Abs([Reading])), First(Abs([InStock])), First(Fix([Units])), First(Fix([Price])), First(Fix([Distance])), First(Fix([Reading])), First(Fix([InStock])), First(Int([Units])), First(Int([Price])), First(Int([Distance])), First(Int([Reading])), First(Int([InStock])), First(Sgn([Units])), First(Sgn([Price])), First(Sgn([Distance])), First(Sgn([Reading])), First(Sgn([InStock])), Sum(Abs([Units]-10)), Avg(Fix([Distance])), Max(Int([Price])), Sum(Sgn([Units]-5)), Avg(Sgn([Units]-5)), Min(Abs(Int([Distance]))), Count(Fix([Price])) FROM Samples$filter", 4)
                try {
                    if ($cursor.EOF -or $cursor.Fields.Count -ne 147) { throw 'Missing aggregate values.' }
                    for ($i = 0; $i -lt $cursor.Fields.Count; $i++) {
                        $item = $expected[$index++]
                        $value = $cursor.Fields.Item($i).Value
                        if ($value -is [DBNull]) { $value = $null }
                        $type = if ($null -ne $value) { $value.GetType().Name }
                        # JSON number handling differs between Windows PowerShell and PowerShell 7.
                        $matchesValue = if ($type -eq 'Decimal') {
                            $value -eq [decimal]::Parse($item.value, [Globalization.CultureInfo]::InvariantCulture)
                        } elseif ($type -eq 'Double') {
                            [BitConverter]::DoubleToInt64Bits($value).ToString('X16') -ceq $item.bits
                        } elseif ($type -eq 'Single') {
                            [BitConverter]::ToInt32([BitConverter]::GetBytes([single]$value), 0).ToString('X8') -ceq $item.bits
                        } elseif ($type -eq 'DateTime') {
                            $value.Ticks -eq ([datetime]$item.value).Ticks
                        } elseif ($type -eq 'String') {
                            [string]::Equals($value, $item.value, [StringComparison]::Ordinal)
                        } else { $value -eq $item.value }
                        # The expression engine widens DAO's signed 16-bit Yes/No, sign and date-part results to Int32.
                        $expectedType = $item.type
                        if ($null -ne $item.value -and $item.expression -in '=Min([InStock])','=Max([InStock])','=First([InStock])','=Last([InStock])',
                            '=Min(Year([RecordedAt]))','=First(Month([RecordedAt]))','=Max(Hour([RecordedAt]))','=Last(Second([RecordedAt]))',
                            '=First(Weekday([RecordedAt]))',
                            '=First(Fix([InStock]))','=First(Int([InStock]))','=First(Sgn([Units]))','=First(Sgn([Price]))','=First(Sgn([Distance]))','=First(Sgn([Reading]))','=First(Sgn([InStock]))') {
                            if ($item.type -cne 'Int32') { throw 'Expected a widened Int16 result.' }
                            $expectedType = 'Int16'
                        }
                        if ($type -cne $expectedType -or !$matchesValue) {
                            throw "Unexpected aggregate in $name$filter for $($item.expression) with $type $value"
                        }
                        # Preserve the Access wall clock across time zones in the evidence file.
                        if ($type -eq 'DateTime') { $value = $value.ToString('o', [Globalization.CultureInfo]::InvariantCulture) }
                        [ordered]@{ file = $name; filter = $filter; expression = $item.expression; type = $type; value = $value }
                    }
                } finally { $cursor.Close() }
            }
            if ($index -ne $expected.Count) { throw 'Incomplete aggregate verification.' }
        } finally { $database.Close() }
    }
    $observations | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'dao.json') -Encoding utf8

    # Compare named formats and custom date masks with fixed DAO expressions, including a zero time.
    $formats = Get-Content -LiteralPath (Join-Path $root 'formats.json') -Raw | ConvertFrom-Json
    $projections = @(
        foreach ($field in 'Distance','Price','InStock','Units') {
            foreach ($mask in 'Fixed','Standard','Percent','Scientific','Currency',
                '0.00', '0.##', '0.0##', '0.00;(0.00);"-";"n/a"',
                '0;(0);"zero";"none"', '#,##0.###', '000.00', '0.0%',
                '0.##%', '0.00 "USD"', '0.00;(0.00)', '0.00;;"zero"',
                '0.00;0.00-;0.00', '0.##;(0.##);"0"', '0.00%;(0.00%);"-"', '"EUR "0.00') {
                "Format([$field],'$mask')"
            }
        }
        foreach ($source in '[RecordedAt]','TimeSerial(0,0,0)','TimeSerial(13,15,0)') {
            foreach ($mask in 'General Date','Short Date','Medium Date','Long Date','Long Time','Medium Time','Short Time',
                'd', 'dd', 'ddd', 'dddd',
                'dd mmm yyyy', 'd mmmm yyyy', 'mmmm d, yyyy', 'yy',
                'yyyy', 'y', 'q', 'w',
                'ww', 'hh:mm:ss', 'hh:nn:ss', 'h:nn am/pm',
                'h:nn AM/PM', 'h:mm a/p', 'h:mm A/P', 'hh:mm:ss AM/PM',
                'mm/dd/yyyy', 'dd/mm/yyyy', 'yyyy/mm/dd', 'yyyymmdd',
                'hhnnss', 'hhmmss', 'yyyy-mm-dd hh:mm:ss', 'hh:mm mm',
                'd-mmm-yy', 'ddd, dd mmm yyyy', 'yyyy-mm-dd hh:nn', 'd.m.yy h:n:s') {
                "Format($source,'$mask')"
            }
        }
        if ((Get-Culture).TwoLetterISOLanguageName -in 'pl','en') {
            foreach ($field in 'Distance','Price','InStock','Units') {
                foreach ($mask in 'Yes/No','True/False','On/Off') {
                    "Format([$field],'$mask')"
                }
            }
        }
        "Format(1125*1000,'Standard')"
    )
    $formatChecks = foreach ($name in 'samples.mdb','samples.accdb') {
        $database = Open-AccessFixture $dao (Join-Path $root $name)
        try {
            $cursor = $database.OpenRecordset("SELECT $($projections -join ',') FROM Samples ORDER BY SampleId", 4)
            try {
                $index = 0
                while (!$cursor.EOF) {
                    if ($formats[$index].Count -ne $cursor.Fields.Count) { throw 'Unexpected format count.' }
                    for ($i = 0; $i -lt $projections.Count; $i++) {
                        $native = $cursor.Fields.Item($i).Value
                        if ($native -isnot [string] -or ![string]::Equals($native, $formats[$index][$i], [StringComparison]::Ordinal)) {
                            throw "$name row $index $($projections[$i]) DAO '$native' vs managed '$($formats[$index][$i])'"
                        }
                    }
                    $index++
                    $cursor.MoveNext()
                }
                if (!$index -or $index -ne $formats.Count) { throw 'Incomplete format comparison.' }
                [ordered]@{ file = $name; culture = (Get-Culture).Name; rows = $index; values = $index * $projections.Count }
            } finally { $cursor.Close() }
        } finally { $database.Close() }
    }
    $formatChecks | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $root 'formats-dao.json') -Encoding utf8

    # Keep SQL independent of document and managed expression text.
    $textColumns = @(
        'Len([Title])', 'Trim([Title])', 'LTrim([Title])', 'RTrim([Title])',
        'UCase([Title])', 'LCase([Title])', 'Left([Title],1)', 'Right([Title],1)',
        'Mid([Title],2,2)', 'Mid([Title],2)', 'Left([Title],0)', 'Right([Title],99999)',
        'Mid([Title],256,1)', 'IIf(IsNull([Title]),"missing",UCase(Trim([Title])))',
        'Left(Trim([Title]),1) & "-" & [RowId]'
    )
    $textValues = Get-Content -LiteralPath (Join-Path $root 'text.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $summaryColumns = @(
        'Sum(Len([Title]))', 'Avg(Len(Trim([Title])))', 'Count(Len([Title]))',
        'Min(Len([Title]))', 'Max(Len([Title]))', 'Sum(Len([Title])*[RowId])',
        'Sum(Len(LTrim([Title])))', 'Sum(Len(RTrim([Title])))',
        'Sum(Len(Mid(Trim([Title]),2,3)))', 'Avg(Len(Left([Title],3)))',
        'Max(Len(Right([Title],3)))', 'Count(Mid([Title],2))',
        'First(LTrim([Title]))', 'Last(Right(Trim([Title]),1))',
        'Min(Left(Trim([Title]),0))', 'Max(Mid([Title],256))',
        'Min(Mid([Title],8,1))', 'Max(Mid([Title],8,1))', 'Last([Title])',
        'Sum(Len(UCase(Trim([Title]))))', 'Count(LCase([Title]))',
        'First(UCase([Title]))', 'Last(LCase(Left([Title],3)))',
        'Min(LCase(Mid([Title],8,1)))', 'Max(UCase(Mid([Title],8,1)))'
    )
    $totals = Get-Content -LiteralPath (Join-Path $root 'text-totals.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if (($totals.limit -join ',') -ne '0,1,2,12') { throw 'Incomplete text summary cases.' }
    $pairs = Get-Content -LiteralPath (Join-Path $root 'comparisons.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($pairs.Count -ne 361) { throw 'Incomplete Short Text pairs.' }
    $textChecks = foreach ($name in 'text.mdb','text.accdb') {
        $database = Open-AccessFixture $dao (Join-Path $root $name)
        try {
            $cursor = $database.OpenRecordset("SELECT KeyA=KeyB, KeyA<>KeyB, KeyA<KeyB, KeyA<=KeyB, KeyA>KeyB, KeyA>=KeyB, KeyA='I', 'i '<KeyB FROM TextPairs ORDER BY PairId", 4)
            try {
                foreach ($pair in $pairs) {
                    if ($cursor.EOF -or $pair.Count -ne 8 -or $cursor.Fields.Count -ne 8) { throw 'Incomplete text comparisons.' }
                    for ($i = 0; $i -lt 8; $i++) {
                        $observed = $cursor.Fields.Item($i).Value
                        $expected = $pair[$i]
                        $matchesValue = if ($null -eq $expected) { $observed -is [DBNull] }
                            else { $observed -is [int16] -and $observed -eq -[int]$expected }
                        if (!$matchesValue) { throw "$name comparison $i expected $expected, got $observed ($($observed.GetType().Name))." }
                    }
                    $cursor.MoveNext()
                }
                if (!$cursor.EOF) { throw 'Unexpected Short Text pairs.' }
            } finally { $cursor.Close() }
            foreach ($case in $totals) {
                $limit = [int]$case.limit
                $cursor = $database.OpenRecordset("SELECT $($summaryColumns -join ',') FROM TextSamples WHERE RowId <= $limit", 4)
                try {
                    if ($cursor.EOF -or $case.values.Count -ne $summaryColumns.Count -or $cursor.Fields.Count -ne $summaryColumns.Count) {
                        throw 'Incomplete text summaries.'
                    }
                    for ($i = 0; $i -lt $summaryColumns.Count; $i++) {
                        $observed = $cursor.Fields.Item($i).Value
                        $expected = $case.values[$i]
                        $matchesValue = if ($null -eq $expected.value) { $observed -is [DBNull] }
                            elseif ($expected.type -eq 'Double') {
                                $observed -is [double] -and [BitConverter]::DoubleToInt64Bits($observed).ToString('X16') -ceq $expected.bits
                            } elseif ($expected.type -eq 'String') {
                                $observed -is [string] -and [string]::Equals($observed, $expected.value, [StringComparison]::Ordinal)
                            } else { $observed.GetType().Name -eq $expected.type -and $observed -eq $expected.value }
                        if (!$matchesValue) { throw "$name limit $limit $($summaryColumns[$i]) differs from its expected value." }
                    }
                } finally { $cursor.Close() }
            }
            $cursor = $database.OpenRecordset("SELECT $($textColumns -join ',') FROM TextSamples ORDER BY RowId", 4)
            try {
                $index = 0
                while (!$cursor.EOF) {
                    if ($index -ge $textValues.Count -or $textValues[$index].Count -ne $textColumns.Count -or
                        $cursor.Fields.Count -ne $textColumns.Count) { throw 'Missing text projections.' }
                    for ($i = 0; $i -lt $textColumns.Count; $i++) {
                        $observed = $cursor.Fields.Item($i).Value
                        $wanted = $textValues[$index][$i]
                        $matchesValue = if ($null -eq $wanted) { $observed -is [DBNull] }
                            elseif ($wanted -is [string]) { $observed -is [string] -and [string]::Equals($observed,$wanted,[StringComparison]::Ordinal) }
                            else { $observed -is [int] -and $observed -eq $wanted }
                        if (!$matchesValue) { throw "$name row $index $($textColumns[$i]) differs from its expected value." }
                    }
                    $index++
                    $cursor.MoveNext()
                }
                if (!$index -or $index -ne $textValues.Count) { throw 'Incomplete text comparison.' }
                [ordered]@{ file = $name; rows = $index; expressions = $textColumns; values = $index * $textColumns.Count; summaries = $totals.Count * $summaryColumns.Count }
            } finally { $cursor.Close() }
        } finally { $database.Close() }
    }
    $textChecks | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'text-dao.json') -Encoding utf8

    # Build every SQL expression locally. The managed probe supplies only expected integers.
    $columns = @(
        'Weekday([RecordedAt])', 'DatePart("ww",[RecordedAt])',
        'DateDiff("w",[RecordedAt],[Baseline])', 'DateDiff("w",[Baseline],[RecordedAt])',
        'Day(DateAdd("w",1,[RecordedAt]))', 'Day(DateAdd("ww",-1,[RecordedAt]))'
        foreach ($part in 'yyyy','q','m','y','d','h','n','s') { 'DatePart("{0}",[RecordedAt])' -f $part }
        foreach ($day in 1..7) {
            'Weekday([RecordedAt],{0})' -f $day
            'DatePart("w",[RecordedAt],{0})' -f $day
            'DateDiff("ww",[RecordedAt],[Baseline],{0})' -f $day
            foreach ($rule in 1..3) {
                'DateDiff("ww",[Baseline],[RecordedAt],{0},{1})' -f $day,$rule
                'DatePart("ww",[RecordedAt],{0},{1})' -f $day,$rule
            }
        }
        foreach ($op in '=','<>','<','>','<=','>=') {
            'IIf([RecordedAt]{0}[Baseline],1,0)' -f $op
            'IIf([Historic]{0}DateAdd("h",6,DateSerial(1899,12,29)),1,0)' -f $op
        }
        'IIf(DateValue([RecordedAt])=DateValue([Baseline]),1,0)'
        'IIf(TimeValue([Historic])<TimeSerial(6,0,0),1,0)'
        'Day(DateValue([Historic]))'
        'Hour(TimeValue([Historic]))'
    )
    $calendar = Get-Content -LiteralPath (Join-Path $root 'calendar.json') -Raw | ConvertFrom-Json
    $checks = foreach ($name in 'calendar.mdb','calendar.accdb') {
        $database = Open-AccessFixture $dao (Join-Path $root $name)
        try {
            $cursor = $database.OpenRecordset("SELECT $($columns -join ',') FROM CalendarSamples ORDER BY RecordedAt", 4)
            try {
                $index = 0
                while (!$cursor.EOF) {
                    if ($calendar[$index].Count -ne $columns.Count -or $cursor.Fields.Count -ne $columns.Count) {
                        throw 'Missing calendar values.'
                    }
                    for ($i = 0; $i -lt $columns.Count; $i++) {
                        $observed = $cursor.Fields.Item($i).Value
                        if ($observed -is [DBNull] -or $observed -ne $calendar[$index][$i]) {
                            throw "$name row $index $($columns[$i]) returned $observed, expected $($calendar[$index][$i])."
                        }
                    }
                    $index++
                    $cursor.MoveNext()
                }
                if (!$index -or $index -ne $calendar.Count) { throw 'Incomplete calendar comparison.' }
                [ordered]@{ file = $name; rows = $index; expressions = $columns; values = $index * $columns.Count }
            } finally { $cursor.Close() }
        } finally { $database.Close() }
    }
    $checks | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'calendar-dao.json') -Encoding utf8

    # Compare detail IDs and group boundaries (zero markers) with fixed DAO projections.
    $orders = foreach ($name in 'order.mdb','order.accdb') {
        $database = Open-AccessFixture $dao (Join-Path $root $name)
        try {
            $layouts = [ordered]@{
                ByHistoric = 'Historic', 'LineId'
                ByHistoricDetail = 'Price', 'Historic'
                ByTime = 'RecordedAt', 'Price'
                ByPrice = 'Price', 'RecordedAt'
                ByNumber = 'Price', 'LineId'
                ByReading = 'Reading', 'LineId'
                ByReadingDetail = 'Price', 'Reading'
                ByDistance = 'Distance', 'ShiftId'
                ByShift = 'ShiftId', 'Distance'
                ByCode = 'Code', 'LineId'
                ByCodeDetail = 'ZoneId', 'Code'
                ByZone = 'ZoneId', 'LineId'
                ByZoneDetail = 'Price', 'ZoneId'
            }
            foreach ($report in $layouts.Keys) {
                $group, $detail = $layouts[$report]
                $sql = "SELECT [$group], LineId FROM Samples ORDER BY [$group], [$detail]"
                $cursor = $database.OpenRecordset($sql, 4)
                try {
                    $first = $true
                    $lines = while (!$cursor.EOF) {
                        $key = $cursor.Fields.Item(0).Value
                        if ($key -is [string]) { $key = $key.TrimEnd(' ').ToUpperInvariant() }
                        if ($first -or ![object]::Equals($key, $previous)) { 0 }
                        $previous = $key
                        $first = $false
                        $cursor.Fields.Item(1).Value
                        $cursor.MoveNext()
                    }
                    $expected = Get-Content -LiteralPath (Join-Path $root "$name.$report.json") -Raw | ConvertFrom-Json
                    if (!$lines -or ($lines -join ',') -ne ($expected -join ',')) {
                        throw "Unexpected group or detail order in $name $report ($lines)."
                    }
                } finally { $cursor.Close() }

                # Confirm that the engine itself groups adjacent keys the same way.
                $cursor = $database.OpenRecordset("SELECT [$group], Count(*) FROM Samples GROUP BY [$group] ORDER BY [$group]", 4)
                try {
                    $offset = 0
                    $sizes = while (!$cursor.EOF) {
                        $size = [int]$cursor.Fields.Item(1).Value
                        if ($offset -ge $expected.Count -or $expected[$offset] -ne 0 -or $size -le 0) {
                            throw "Unexpected DAO group boundary in $name $report at $offset."
                        }
                        $offset += $size + 1
                        $size
                        $cursor.MoveNext()
                    }
                    if ($offset -ne $expected.Count -or @($sizes).Count -ne @($expected | Where-Object { $_ -eq 0 }).Count) {
                        throw "Incomplete DAO grouping in $name $report."
                    }
                    [ordered]@{ file = $name; report = $report; lines = $lines; sizes = $sizes }
                } finally { $cursor.Close() }
            }
        } finally { $database.Close() }
    }
    $orders | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $root 'order.json') -Encoding utf8
} finally {
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($dao) | Out-Null
}
