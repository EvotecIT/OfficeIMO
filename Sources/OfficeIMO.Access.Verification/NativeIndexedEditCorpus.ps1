function Add-NativeGenerationProbe($Database, [string] $Profile) {
    $fieldType = switch ($Profile) {
        Ace14 { 4 }
        Ace16 { 16 }
        Ace17 { 26 }
        default { return }
    }
    $table = $Database.CreateTableDef('GenerationProbe')
    $id = $null
    $value = $null
    try {
        $id = $table.CreateField('Id', 4)
        $table.Fields.Append($id)
        $value = $table.CreateField('ProbeValue', $fieldType)
        if ($Profile -eq 'Ace14') { $value.Expression = '[Id]+1' }
        $table.Fields.Append($value)
        $Database.TableDefs.Append($table)
    } finally {
        foreach ($object in @($value, $id, $table)) {
            if ($object) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) | Out-Null }
        }
    }

    if ($Profile -eq 'Ace16') {
        $Database.Execute('INSERT INTO GenerationProbe (Id,ProbeValue) VALUES (41,5000000000)', 128)
    } else {
        $Database.Execute('INSERT INTO GenerationProbe (Id) VALUES (41)', 128)
    }
    if ($Profile -eq 'Ace17') {
        $rows = $Database.OpenRecordset('GenerationProbe', 2)
        try {
            $rows.MoveFirst()
            $rows.Edit()
            $rows.Fields.Item('ProbeValue').Value = '0002-01-02T03:04:05'
            $rows.Update()
        } finally {
            $rows.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows) | Out-Null
        }
    }
}

function Add-NativeAttachmentProbe($Database, [string] $AttachmentPath) {
    $table = $Database.CreateTableDef('A06Assets')
    $id = $null
    $files = $null
    try {
        $id = $table.CreateField('Id', 4)
        $table.Fields.Append($id)
        $files = $table.CreateField('Documents', 101)
        $table.Fields.Append($files)
        $Database.TableDefs.Append($table)
    } finally {
        foreach ($object in @($files, $id, $table)) {
            if ($object) { [Runtime.InteropServices.Marshal]::FinalReleaseComObject($object) | Out-Null }
        }
    }

    $rows = $Database.OpenRecordset('A06Assets', 2)
    try {
        $rows.AddNew()
        $rows.Fields.Item('Id').Value = 1
        $attachments = $rows.Fields.Item('Documents').Value
        try {
            $attachments.AddNew()
            $attachments.Fields.Item('FileData').LoadFromFile($AttachmentPath)
            $attachments.Update()
        } finally {
            $attachments.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($attachments) | Out-Null
        }
        $rows.Update()
    } finally {
        $rows.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows) | Out-Null
    }
}

function New-NativeIndexedEditInput($Engine, [string] $Fixture, [string] $Destination, [string] $Profile, [string] $AttachmentPath) {
    Copy-Item -LiteralPath $Fixture -Destination $Destination
    $database = Open-AccessFixture $Engine $Destination -Writable -Exclusive
    try {
        $database.Execute(@'
CREATE TABLE A06Contacts (
    Id LONG CONSTRAINT PK_A06Contacts PRIMARY KEY,
    StableName TEXT(50) NOT NULL, GroupNo SHORT NOT NULL, SortValue LONG NOT NULL,
    Label TEXT(50), Amount LONG, Tiny BYTE, Small SHORT, Balance CURRENCY,
    Occurred DATETIME, Flag YESNO, Token GUID, SingleValue SINGLE, DoubleValue DOUBLE
)
'@, 128)
        $database.Execute('CREATE TABLE LegacyItems (Id LONG CONSTRAINT LegacyKey PRIMARY KEY, Code TEXT(20), Label TEXT(40))', 128)
        $database.Execute('CREATE INDEX ByLegacyCode ON LegacyItems (Code)', 128)
        $database.Execute("INSERT INTO LegacyItems (Id, Code, Label) VALUES (1,'A-1','Before')", 128)
        $database.Execute('CREATE TABLE SimpleItems (Id LONG CONSTRAINT ItemKey PRIMARY KEY, Code TEXT(20), Label TEXT(40))', 128)
        $database.Execute('CREATE INDEX ByCode ON SimpleItems (Code DESC)', 128)
        $database.Execute("INSERT INTO SimpleItems (Id, Code, Label) VALUES (1,'A','Before')", 128)
        $database.Execute("INSERT INTO SimpleItems (Id, Code, Label) VALUES (2,'Z','Other')", 128)
        $database.Execute('CREATE UNIQUE INDEX UX_A06Name ON A06Contacts (StableName)', 128)
        $database.Execute('CREATE INDEX IX_A06Composite ON A06Contacts (GroupNo DESC, SortValue ASC)', 128)
        $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue, Tiny, Small, Balance, Flag) VALUES (10, 'Alpha', 1, 7, 1, -7, 0.1, False)", 128)
        $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue, Label, Amount, Tiny, Small, Balance, Flag) VALUES (20, 'Beta', 1, 7, 'To clear', 9, 2, 7, 0.2, True)", 128)
        $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue, Label, Amount, Tiny, Small, Balance, Flag) VALUES (30, 'Gamma', -3, 99, 'Untouched', 30, 3, 8, 2.3, False)", 128)
        $database.Execute("INSERT INTO A06Contacts (Id, StableName, GroupNo, SortValue, Label, Amount, Tiny, Small, Balance, Flag) VALUES (35, 'Zeta', 1, 4, 'Order witness', 35, 4, 9, 3.4, False)", 128)
        Add-NativeGenerationProbe -Database $database -Profile $Profile
        if ($Profile -eq 'Ace12') {
            Add-NativeAttachmentProbe -Database $database -AttachmentPath $AttachmentPath
        }
    } finally {
        $database.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
    }
}
