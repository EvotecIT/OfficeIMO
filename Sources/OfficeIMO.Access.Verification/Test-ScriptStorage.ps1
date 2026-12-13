# DAO exposes the decoded file preceded by its attachment header. Keep the theme package inert.
function Get-FixtureThemeHash($Database) {
    $rows = $Database.OpenRecordset('SELECT [Id], [Data] FROM [MSysResources]', 4)
    try {
        if ($rows.EOF -or $rows.Fields.Item('Id').Value -ne 1) { throw 'Missing shared theme.' }
        $files = $rows.Fields.Item('Data').Value
        try {
            if ($files.EOF) { throw 'Missing theme attachment.' }
            $field = $files.Fields.Item('FileData')
            $length = [int]$field.FieldSize()
            if ($length -le 22 -or $length -gt 1MB) { throw 'Unexpected theme attachment length.' }
            $bytes = [byte[]]$field.GetChunk(0, $length)
            $offset = [BitConverter]::ToInt32($bytes, 0)
            if ($offset -ne 22 -or [Text.Encoding]::Unicode.GetString($bytes, 12, 8) -cne 'thmx') {
                throw 'Unexpected theme attachment header.'
            }
            $sha = [Security.Cryptography.SHA256]::Create()
            try { $hash = [BitConverter]::ToString($sha.ComputeHash($bytes, $offset, $length - $offset)).Replace('-', '') }
            finally { $sha.Dispose() }
            $files.MoveNext()
            if (!$files.EOF) { throw 'Unexpected additional theme attachment.' }
        } finally { $files.Close() }
        $rows.MoveNext()
        if (!$rows.EOF) { throw 'Unexpected additional resource.' }
        return $hash
    } finally { $rows.Close() }
}

# Read the Scripts directory and storage through DAO without opening a desktop database.
function Read-ScriptStorage($Engine, [string] $Path, [switch]$WithTheme) {
    $db = Open-AccessFixture $Engine $Path
    try {
        $scripts = $db.Containers.Item('Scripts').Documents
        $rows = $db.OpenRecordset('SELECT [Id], [ParentId], [Name], [Lv] FROM [MSysAccessStorage]', 4)
        $records = @{}
        try {
            while (!$rows.EOF) {
                if ($records.Count -ge 128) { throw 'Unexpected fixture storage size.' }
                $field = $rows.Fields.Item(3)
                $size = [int]$field.FieldSize()
                if ($size -gt 1MB) { throw 'Unexpected fixture payload size.' }
                $bytes = [byte[]]@()
                if ($size -gt 0) { $bytes = [byte[]]$field.GetChunk(0, $size) }
                $id = [int]$rows.Fields.Item(0).Value
                $records.Add($id, [pscustomobject]@{
                    Id = $id
                    Parent = $rows.Fields.Item(1).Value
                    Name = $rows.Fields.Item(2).Value
                    Bytes = $bytes
                })
                $rows.MoveNext()
            }
        } finally { $rows.Close() }
        function Find-ChildRecord($Parent, $Name) {
            $matches = @($records.Values | Where-Object { $_.Parent -eq $Parent -and $_.Name -ceq $Name })
            if ($matches.Count -ne 1) { throw "Expected one storage record for $Parent/$Name." }
            return $matches[0]
        }
        $folder = @($records.Values | Where-Object Name -ceq 'Scripts')
        if ($folder.Count -ne 1) { throw 'Missing Scripts storage.' }
        $directory = Find-ChildRecord $folder[0].Id "$([char]3)DirData"
        $data = $directory.Bytes
        if ([BitConverter]::ToInt32($data, 0) -ne 0) { throw 'Unexpected script directory header.' }
        $blobs = @{}
        $slots = [Collections.Generic.HashSet[int]]::new()
        for ($offset = 4; $offset -lt $data.Length; $offset += $length + 2) {
            $length = [int]$data[$offset + 1]
            if ($data[$offset] -ne 4 -or $length -lt 6 -or ($length % 2) -or $offset + 2 + $length -gt $data.Length) {
                throw 'Malformed script directory entry.'
            }
            $name = [Text.Encoding]::Unicode.GetString($data, $offset + 2, $length - 4)
            $slot = [BitConverter]::ToInt32($data, $offset + $length - 2)
            if ($slot -lt 0 -or !$slots.Add($slot)) { throw "Invalid or duplicate slot for $name." }
            if ($scripts.Item($name).Name -cne $name) { throw "Missing DAO script $name." }
            $storage = Find-ChildRecord $folder[0].Id ([string]$slot)
            $blobs.Add($name, (Find-ChildRecord $storage.Id 'Blob'))
        }
        if ($blobs.Count -ne $scripts.Count) { throw 'DAO catalog and script directory differ.' }
        return [pscustomobject]@{ Entries = $records; Blobs = $blobs; Directory = $directory
            ThemeSha256 = if ($WithTheme) { Get-FixtureThemeHash $db }
        }
    } finally { $db.Close() }
}

function Test-ScriptStorage($Root, $Probe, [switch]$OpaqueSibling, [switch]$OpaqueOnly) {
    $fixture = 'Designer/designer-ace12.accdb'
    if ($OpaqueOnly) {
        $Root = (New-Item -Path (Join-Path $Root 'opaque-only') -ItemType Directory).FullName
    }
    if ($OpaqueSibling) {
        $Root = (New-Item -Path (Join-Path $Root 'opaque') -ItemType Directory).FullName
        $fixture = 'CodeBehind/code-behind-ace12.accdb'
    }
    $engine = New-Object -ComObject DAO.DBEngine.120
    try {
        $source = Join-Path $PSScriptRoot '../OfficeIMO.Access.Tests/Fixtures'
        $original = Join-Path $Root 'original.accdb'
        Copy-Item -LiteralPath (Join-Path $source $fixture) -Destination $original
        if ($OpaqueOnly) {
            # Change only the two standalone action opcodes in a fresh synthetic copy.
            # DAO edits storage as binary data. No desktop application opens this file.
            $scripts = Read-ScriptStorage $engine $original
            $db = Open-AccessFixture $engine $original -Exclusive -Writable
            try {
                foreach ($name in 'StopHere', 'AutoExec') {
                    $blob = $scripts.Blobs[$name]
                    $bytes = $blob.Bytes
                    if ($bytes.Length -ne 76 -or $bytes[40] -ne 45) { throw "Expected StopMacro in $name." }
                    $bytes[40] = 255
                    $rows = $db.OpenRecordset("SELECT [Lv] FROM [MSysAccessStorage] WHERE [Id]=$($blob.Id)", 2)
                    try {
                        $rows.Edit()
                        $rows.Fields.Item(0).AppendChunk($bytes)
                        $rows.Update()
                    } finally { $rows.Close() }
                }
            } finally { $db.Close() }
        }
        $originalHash = (Get-FileHash -LiteralPath $original).Hash
        $before = Read-ScriptStorage $engine $original -WithTheme
        $ace12 = Join-Path $Root 'ace12.accdb'
        $ace14 = Join-Path $Root 'ace14.accdb'
        dotnet $Probe --edit-macro (Join-Path $source 'Application/objects-ace12.accdb') $ace12
        if ($LASTEXITCODE) { throw 'ACE 12 macro authoring failed.' }
        $operation = if ($OpaqueOnly) { '--append-opaque' } else { '--edit-macro' }
        dotnet $Probe $operation $original $ace14
        if ($LASTEXITCODE) { throw 'ACE 14 macro authoring failed.' }
        $reference = Read-ScriptStorage $engine $ace12
        $editedHash = (Get-FileHash -LiteralPath $ace14).Hash
        $after = Read-ScriptStorage $engine $ace14 -WithTheme
        if (!$before.ThemeSha256 -or $before.ThemeSha256 -cne $after.ThemeSha256) {
            throw 'The shared theme changed during macro editing.'
        }
        if ((Get-FileHash -LiteralPath $original).Hash -ne $originalHash -or
            (Get-FileHash -LiteralPath $ace14).Hash -ne $editedHash) {
            throw 'Unexpected changes to a macro fixture during verification.'
        }
        if ($OpaqueSibling -and (!$before.Blobs.ContainsKey('~TMPCLPMacro') -or
            $after.Blobs['~TMPCLPMacro'].Id -ne $before.Blobs['~TMPCLPMacro'].Id)) {
            throw 'Missing or relocated opaque script.'
        }
        if ($after.Blobs.Count -ne ($before.Blobs.Count + 3) -or $after.Entries.Count -ne $before.Entries.Count + 6) {
            throw 'Unexpected ACE 14 script or storage count.'
        }
        foreach ($entry in $before.Entries.Values) {
            $current = $after.Entries[$entry.Id]
            if (!$current -or $current.Name -cne $entry.Name -or $current.Parent -ne $entry.Parent) {
                throw "Changed storage identity $($entry.Id)."
            }
            if (!$OpaqueOnly -and $entry.Id -eq $before.Blobs.StopHere.Id) { continue }
            if ($entry.Id -eq $before.Directory.Id) {
                if (![Linq.Enumerable]::SequenceEqual($entry.Bytes, [byte[]]$current.Bytes[0..($entry.Bytes.Length-1)])) {
                    throw 'Changed the original Scripts directory prefix.'
                }
            } elseif (![Linq.Enumerable]::SequenceEqual($entry.Bytes, $current.Bytes)) {
                throw "Changed unrelated storage payload $($entry.Id)."
            }
        }
        foreach ($name in 'NewMacro','BrowseItems','BatchNotice','StopHere') {
            if ($OpaqueOnly -and $name -eq 'StopHere') { continue }
            $other = if ($name -eq 'StopHere') { 'FixtureMacro' } else { $name }
            if (![Linq.Enumerable]::SequenceEqual($reference.Blobs[$other].Bytes, $after.Blobs[$name].Bytes)) {
                throw "Action bytes differ for $name."
            }
        }
        [pscustomobject]@{ Scripts = $after.Blobs.Count; StorageRows = $after.Entries.Count
            DaoVersion = $engine.Version; Sha256 = $editedHash; ThemeSha256 = $after.ThemeSha256 }
    } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) }
}
