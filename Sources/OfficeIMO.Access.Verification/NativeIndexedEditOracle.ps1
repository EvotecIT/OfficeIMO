function Get-NativeIndexRows($Database, [object[]] $Expected, [string[]] $ExpectedCompositeOrder) {
    $legacy = $Database.OpenRecordset('LegacyItems', 1)
    try {
        $legacy.Index = 'ByLegacyCode'
        $legacy.Seek('=', 'A-1')
        $label = if ($Expected[0].Label -eq 'OfficeIMO updated') { 'Edited' } else { 'Before' }
        if ($legacy.NoMatch -or $legacy.Fields.Item('Label').Value -cne $label) { throw 'Existing collated key was lost.' }
    } finally { $legacy.Close() }
    $simple = $Database.OpenRecordset('SimpleItems', 1)
    try {
        $simple.Index = 'ByCode'
        $simple.MoveFirst()
        if ($simple.Fields.Item('Id').Value -ne 2) { throw 'Descending code order changed.' }
        $simple.MoveNext()
        $label = if ($Expected[0].Label -eq 'OfficeIMO updated') { 'Edited' } else { 'Before' }
        if ($simple.Fields.Item('Id').Value -ne 1 -or $simple.Fields.Item('Label').Value -cne $label) {
            throw 'The direct update did not retain the secondary index and label.'
        }
    } finally { $simple.Close() }
    $rows = $Database.OpenRecordset('A06Contacts', 1)
    try {
        $rows.Index = 'PK_A06Contacts'
        foreach ($row in $Expected) {
            $rows.Seek('=', [int]$row.Id)
            if ($rows.NoMatch) {
                throw "DAO primary index cannot seek Id $($row.Id)."
            }
            $actual = [ordered]@{}
            foreach ($column in $row.Keys) {
                $value = $rows.Fields.Item($column).Value
                if ($value -is [DBNull]) { $value = $null }
                if ($null -ne $value -and $column -eq 'Token') {
                    $value = ([regex]::Match([string]$value, '\b[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}\b', 'IgnoreCase')).Value.ToLowerInvariant()
                }
                if ($null -ne $value -and $column -eq 'Occurred') {
                    $value = ([datetime]$value).ToString('yyyy-MM-ddTHH:mm:ss.fff', [Globalization.CultureInfo]::InvariantCulture)
                }
                if (($null -eq $value) -ne ($null -eq $row[$column]) -or $value -cne $row[$column]) {
                    throw "DAO observed '$value' instead of '$($row[$column])' for row $($row.Id), field $column."
                }
                $actual[$column] = $value
            }
            [pscustomobject]$actual
        }

        $rows.MoveLast()
        if ($rows.RecordCount -ne $Expected.Count) {
            throw 'DAO primary index returned an unexpected row count.'
        }

        $rows.Index = 'UX_A06Name'
        foreach ($row in $Expected) {
            $rows.Seek('=', $row.StableName.ToUpperInvariant())
            if ($rows.NoMatch -or [int]$rows.Fields.Item('Id').Value -ne $row.Id) {
                throw "DAO unique text index cannot seek $($row.StableName)."
            }
        }

        $rows.Index = 'IX_A06Composite'
        $rows.Seek('=', [Int16]1, [int]7)
        if ($rows.NoMatch) {
            throw 'DAO composite index could not seek the duplicate tuple.'
        }
        $duplicateIds = while (-not $rows.EOF -and $rows.Fields.Item('GroupNo').Value -eq 1 -and $rows.Fields.Item('SortValue').Value -eq 7) {
            [int]$rows.Fields.Item('Id').Value
            $rows.MoveNext()
        }
        $expectedDuplicates = $Expected | Where-Object { $_.GroupNo -eq 1 -and $_.SortValue -eq 7 } | ForEach-Object { $_.Id }
        if ((($duplicateIds | Sort-Object) -join ',') -cne (($expectedDuplicates | Sort-Object) -join ',')) {
            throw "DAO composite index resolved incorrect duplicate row IDs: $duplicateIds."
        }

        $rows.MoveFirst()
        $compositeOrder = while (-not $rows.EOF) {
            '{0}/{1}' -f $rows.Fields.Item('GroupNo').Value, $rows.Fields.Item('SortValue').Value
            $rows.MoveNext()
        }
        if (($compositeOrder -join ',') -cne ($ExpectedCompositeOrder -join ',')) {
            throw "DAO composite index traversal differs: $compositeOrder."
        }
    } finally {
        $rows.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows) | Out-Null
    }
}

function Get-NativeIndexedObservation($Engine, [string] $Path, [string] $Profile, [object[]] $Expected, [string[]] $ExpectedCompositeOrder) {
    $database = $Engine.OpenDatabase($Path, $false, $true)
    try {
        $rows = @(Get-NativeIndexRows -Database $database -Expected $Expected -ExpectedCompositeOrder $ExpectedCompositeOrder)
        $generationProbe = switch ($Profile) {
            Ace14 { 42 }
            Ace16 { [long]5000000000 }
            Ace17 { '0002-01-02T03:04:05.0000000' }
        }
        if ($null -ne $generationProbe) {
            $feature = $database.OpenRecordset('GenerationProbe', 4)
            try {
                if ($feature.EOF -or $feature.Fields.Item('Id').Value -ne 41) {
                    throw "DAO could not find the unrelated $Profile feature row in $Path."
                }
                $featureValue = $feature.Fields.Item('ProbeValue').Value
                if ($Profile -eq 'Ace17') {
                    $culture = [Globalization.CultureInfo]::InvariantCulture
                    $date = [datetime]::ParseExact($featureValue, 'MM/dd/yyyy HH:mm:ss.fffffff', $culture)
                    $featureValue = $date.ToString('yyyy-MM-ddTHH:mm:ss.fffffff', $culture)
                }
                if ($featureValue -cne $generationProbe) {
                    throw "DAO observed '$featureValue' instead of '$generationProbe' for the unrelated $Profile feature in $Path."
                }
            } finally {
                $feature.Close()
                [Runtime.InteropServices.Marshal]::FinalReleaseComObject($feature) | Out-Null
            }
        }
        [pscustomobject]@{
            rows = $rows
            generationProbeValue = $generationProbe
        }
    } finally {
        $database.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
    }
}

function Add-NativeIndexedObservationRow($Application, [string] $Path) {
    $Application.OpenCurrentDatabase($Path, $false)
    try {
        $database = $Application.CurrentDb()
        $engine = $Application.DBEngine
        try {
            $rejectedDuplicate = $false
            try {
                $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue) VALUES (40, 'ALPHA', 1, 7)", 128)
            } catch {
                $numbers = @($engine.Errors | ForEach-Object { [int]$_.Number }) + @($_.Exception.HResult -band 65535)
                if (3022 -notin $numbers) { throw }
                $rejectedDuplicate = $true
            }
            if (-not $rejectedDuplicate) {
                throw 'Access accepted a case-equivalent duplicate in the retained unique index.'
            }

            $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue, Label, Amount, Tiny, Small, Balance, Flag) VALUES (40, 'Delta', 1, 7, 'Added by Access', 40, 5, 6, 4.5, True)", 128)
        } finally {
            $database.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) | Out-Null
        }
    } finally {
        $Application.CloseCurrentDatabase()
    }
}
