param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][string] $ArtifactsDirectory
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'Open-AccessFixture.ps1')
if ($env:OS -ne 'Windows_NT') {
    throw 'Independent row-edit qualification requires Windows DAO and Microsoft Access.'
}

. (Join-Path $PSScriptRoot 'NativeRowEditOracle.Common.ps1')

function Get-NativeRows($Engine, [string] $Path, [object[]] $Expected, [int[]] $AbsentKeys) {
    $database = Open-AccessFixture $Engine $Path
    try {
        $rows = $database.OpenRecordset('A06Contacts', 1)
        try {
            $rows.Index = 'PK_A06Contacts'
            foreach ($row in $Expected) {
                $rows.Seek('=', [int]$row.Id)
                if ($rows.NoMatch) {
                    throw "DAO primary index cannot seek Id $($row.Id) in $Path."
                }

                $actual = [pscustomobject]@{
                    Id = [int]$rows.Fields.Item('Id').Value
                    Name = [string]$rows.Fields.Item('DisplayName').Value
                    Rank = [int]$rows.Fields.Item('RankValue').Value
                }
                if ($actual.Id -ne $row.Id -or $actual.Rank -ne $row.Rank -or
                    -not [string]::Equals($actual.Name, $row.Name, [StringComparison]::Ordinal)) {
                    throw "DAO observed different row values for Id $($row.Id) in $Path."
                }

                $actual
            }

            foreach ($key in $AbsentKeys) {
                $rows.Seek('=', $key)
                if (-not $rows.NoMatch) {
                    throw "DAO unexpectedly found Id $key in $Path."
                }
            }

            $rows.MoveLast()
            if ($rows.RecordCount -ne $Expected.Count) {
                throw "DAO observed an unexpected row count in $Path."
            }
        } finally {
            $rows.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows) | Out-Null
        }
    } finally {
        $database.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
    }
}

function Test-OrderKeys($Engine, [string] $Path, [int] $InsertedId, [switch] $Resaved) {
    $db = Open-AccessFixture $Engine $Path
    try {
        $relation = $db.Relations.Item('OrderContact')
        if ($relation.Table -ne 'A06Contacts' -or $relation.ForeignTable -ne 'A06Orders' -or ($relation.Attributes -band 2)) {
            throw 'The enforced contact/order relationship changed.'
        }
        $orders = $db.OpenRecordset('A06Orders', 1)
        try {
            $orders.MoveLast()
            if ($orders.RecordCount -ne 2) { throw 'Expected exactly two orders.' }
            $orders.Index = 'OrderContact'
            foreach ($key in @($InsertedId, 10)) {
                $orders.Seek('=', $key)
                $id = if ($key -eq 10) { 2 } else { 1 }
                if ($orders.NoMatch -or $orders.Fields.Item('Id').Value -ne $id -or $orders.Fields.Item('ContactId').Value -ne $key) {
                    throw "DAO failed to locate order $id by contact $key."
                }
                $region = if ($Resaved -and $id -eq 1) { 'Access' } else { "Area $id" }
                if ($orders.Fields.Item('Region').Size -ne 40 -or $orders.Fields.Item('Region').Value -cne $region) {
                    throw "DAO failed to read the new column for order $id."
                }
                $notes = [string]$orders.Fields.Item('Notes').Value
                $bytes = [byte[]]$orders.Fields.Item('Payload').Value
                if ($notes -cne ('order' * 1100 + $id) -or $bytes.Length -ne 5100 -or
                    [Convert]::ToBase64String($bytes) -cne [Convert]::ToBase64String([byte[]](@($id) * 5100)) -or
                    [decimal]$orders.Fields.Item('Balance').Value -ne ($id * 15.125)) {
                    throw "Long or Currency values differ in order $id."
                }
            }
            $orders.Seek('=', 20)
            if (-not $orders.NoMatch) { throw 'The previous relationship index entry survived the edit.' }
            $indexes = $db.TableDefs.Item('A06Orders').Indexes
            if (-not $indexes.Item('ByRegion').Unique -or 'ToDrop' -in @($indexes | ForEach-Object { $_.Name })) {
                throw 'DAO did not observe the index addition and removal.'
            }
            if (-not $orders.Fields.Item('Region').Required -or -not $orders.Fields.Item('Region').AllowZeroLength) {
                throw 'DAO did not observe the new field rules.'
            }
            $orders.Index = 'ByRegion'
            foreach ($id in @(1, 2)) {
                $region = if ($Resaved -and $id -eq 1) { 'Access' } else { "Area $id" }
                $orders.Seek('=', $region)
                if ($orders.NoMatch -or $orders.Fields.Item('Id').Value -ne $id) { throw 'New index seek failed.' }
            }
        } finally {
            $orders.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($orders) | Out-Null
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($relation) | Out-Null
        }
    } finally {
        $db.Close()
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($db) | Out-Null
    }
}

function Add-AccessRow($Application, [string] $Path, [switch] $AutoNumber) {
    $Application.OpenCurrentDatabase($Path, $false)
    try {
        $database = $Application.CurrentDb()
        try {
            $sql = if ($AutoNumber) {
                "INSERT INTO [A06Contacts] ([DisplayName], [RankValue]) VALUES ('InsertedByAccess', 50)"
            } else {
                "INSERT INTO [A06Contacts] ([Id], [DisplayName], [RankValue]) VALUES (50, 'InsertedByAccess', 50)"
            }
            $database.Execute($sql, 128)
            $database.Execute("UPDATE A06Orders SET Region = 'Access' WHERE Id = 1", 128)
            if ($database.RecordsAffected -ne 1) { throw 'Access could not change the newly added field.' }
            try {
                $database.Execute("UPDATE A06Orders SET Region = Null WHERE Id = 1", 128)
                throw 'Access accepted null for a required field.'
            } catch [Runtime.InteropServices.COMException] {
                if (($_.Exception.HResult -band 0xffff) -ne 3314) { throw }
            }
            try {
                $database.Execute("INSERT INTO A06Orders (Id, ContactId, Region) VALUES (9, 20, 'Orphan')", 128)
                throw 'Access accepted an order referencing a deleted contact.'
            } catch [Runtime.InteropServices.COMException] {
                if (($_.Exception.HResult -band 0xffff) -ne 3201) { throw }
            }
        } finally {
            $database.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
        }
    } finally {
        $Application.CloseCurrentDatabase()
    }
}

function Test-ActiveDaoWriter($Engine, [string] $ProbeAssembly, [string] $Source, [string] $Destination) {
    $sourceHash = Get-Sha256 $Source
    $lockExtension = if ([IO.Path]::GetExtension($Source) -eq '.mdb') { '.ldb' } else { '.laccdb' }
    $lockPath = [IO.Path]::ChangeExtension($Source, $lockExtension)
    $startInfo = [Diagnostics.ProcessStartInfo]::new()
    $startInfo.FileName = (Get-Command dotnet -CommandType Application).Source
    $startInfo.Arguments = '"{0}" --reject-active-writer "{1}" "{2}"' -f $ProbeAssembly, $Source, $Destination
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    $startInfo.RedirectStandardInput = $true
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $process = [Diagnostics.Process]::Start($startInfo)
    try {
        $errorOutput = $process.StandardError.ReadToEndAsync()
        $ready = $process.StandardOutput.ReadLineAsync()
        if (-not $ready.Wait(30000) -or $ready.Result -cne 'source-loaded') {
            $details = if ($process.HasExited) { $errorOutput.GetAwaiter().GetResult() }
            throw "The row edit consumer did not load the source before opening the DAO writer. $details"
        }

        $database = Open-AccessFixture $Engine $Source -Writable
        $workspace = $Engine.Workspaces.Item(0)
        try {
            if (-not $database.Updatable -or -not (Test-Path -LiteralPath $lockPath)) {
                throw "DAO did not acquire a live write-capable session and lock file for $Source."
            }
            $workspace.BeginTrans()
            try {
                $process.StandardInput.WriteLine('check-lock')
                $process.StandardInput.Close()
                if (-not $process.WaitForExit(30000)) {
                    throw 'The row edit consumer did not finish while the native writer was open.'
                }
                $rejection = $process.StandardOutput.ReadToEnd().Trim()
                if ($process.ExitCode -ne 0 -or -not $rejection) {
                    throw "The row edit consumer did not reject the active writer. $($errorOutput.GetAwaiter().GetResult())"
                }
            } finally {
                $workspace.Rollback()
            }
        } finally {
            $database.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($workspace) | Out-Null
        }

        if ((Get-Sha256 $Source) -cne $sourceHash -or (Test-Path -LiteralPath $Destination)) {
            throw 'The rejected row edit changed the source or published a destination.'
        }
        [pscustomobject]@{
            lockExtension = $lockExtension
            sourceSha256 = $sourceHash
            rejection = $rejection
        }
    } finally {
        if (-not $process.HasExited) {
            $process.Kill()
            $process.WaitForExit()
        }
        $process.Dispose()
    }
}

$root = [IO.Path]::GetFullPath($OutputDirectory)
if ($root -notmatch '^[A-Za-z]:[\\/]') { throw 'Use a local drive for the DAO fixtures.' }
if (Test-Path -LiteralPath $root) {
    throw 'Use a fresh output directory. This script only opens owned copies of synthetic fixtures.'
}

$repository = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$fixtures = Join-Path $repository 'Sources/OfficeIMO.Access.Tests/Fixtures/Application'
$manifest = Get-Content -LiteralPath (Join-Path $fixtures 'manifest.json') -Raw | ConvertFrom-Json
$inputs = Join-Path $root 'input'
$outputs = Join-Path $root 'officeimo'
$observations = Join-Path $root 'access'
[IO.Directory]::CreateDirectory($inputs) | Out-Null
[IO.Directory]::CreateDirectory($observations) | Out-Null

$originalRows = @(
    @{ Id = 10; Name = 'Original'; Rank = 10 },
    @{ Id = 20; Name = 'Deleted'; Rank = 20 },
    @{ Id = 30; Name = 'Unchanged'; Rank = 30 }
)
$profiles = @(
    @{ File = 'objects-jet4.mdb'; AutoNumber = $false; KeyType = 'LONG'; InsertedId = 40; AccessId = 50 },
    @{ File = 'objects-ace12.accdb'; AutoNumber = $true; KeyType = 'COUNTER'; InsertedId = 400; AccessId = 401 }
)

$engine = $null
$application = $null
try {
    $engine = New-Object -ComObject DAO.DBEngine.120
    foreach ($profile in $profiles) {
        $file = $profile.File
        $fixture = Join-Path $fixtures $file
        $expectedHash = ($manifest.files | Where-Object path -eq $file).sha256
        if ((Get-Sha256 $fixture) -cne $expectedHash) {
            throw "Fixture $file differs from the checked-in application corpus manifest."
        }

        $path = Join-Path $inputs $file
        Copy-Item -LiteralPath $fixture -Destination $path
        $database = Open-AccessFixture $engine $path -Writable -Exclusive
        try {
            $database.Execute("CREATE TABLE [A06Contacts] ([Id] $($profile.KeyType) CONSTRAINT [PK_A06Contacts] PRIMARY KEY, [DisplayName] TEXT(50), [RankValue] LONG)", 128)
            foreach ($row in $originalRows) {
                $database.Execute("INSERT INTO [A06Contacts] ([Id], [DisplayName], [RankValue]) VALUES ($($row.Id), '$($row.Name)', $($row.Rank))", 128)
            }
            $database.Execute("CREATE TABLE [A06Orders] ([Id] LONG CONSTRAINT [PK_A06Orders] PRIMARY KEY, [Balance] CURRENCY, [Notes] MEMO, [Payload] LONGBINARY, [ContactId] LONG CONSTRAINT [OrderContact] REFERENCES [A06Contacts] ([Id]))", 128)
            $database.Execute("INSERT INTO [A06Orders] ([Id], [ContactId]) VALUES (1, 20)", 128)
        } finally {
            $database.Close()
            [Runtime.InteropServices.Marshal]::FinalReleaseComObject($database) | Out-Null
        }
    }

    $project = Join-Path $PSScriptRoot 'OfficeIMO.Access.Verification.csproj'
    $build = [IO.Path]::GetFullPath($ArtifactsDirectory)
    dotnet build $project -c Release --artifacts-path $build
    if ($LASTEXITCODE -ne 0) {
        throw 'Building the row edit consumer failed.'
    }

    $probeAssembly = Join-Path $build 'bin/OfficeIMO.Access.Verification/release/OfficeIMO.Access.Verification.dll'
    $lockRejections = @{}
    foreach ($profile in $profiles) {
        $file = $profile.File
        $lockSource = Join-Path $observations ('locked-' + $file)
        $lockDestination = Join-Path $observations ('rejected-' + $file)
        Copy-Item -LiteralPath (Join-Path $inputs $file) -Destination $lockSource
        $lockRejections[$file] = Test-ActiveDaoWriter -Engine $engine -ProbeAssembly $probeAssembly -Source $lockSource -Destination $lockDestination
    }

    dotnet $probeAssembly --edit-rows $inputs $outputs
    if ($LASTEXITCODE -ne 0) {
        throw 'The public row edit workflow failed.'
    }

    $managed = Get-Content -LiteralPath (Join-Path $outputs 'row-edits.json') -Raw | ConvertFrom-Json
    if (@($managed.files).Count -ne 2) {
        throw 'The writer must produce both Jet 4 and ACE 12 row-edit copies.'
    }

    $application = New-Object -ComObject Access.Application
    $application.Visible = $false
    $application.AutomationSecurity = 3
    if ([int]$application.AutomationSecurity -ne 3) {
        throw 'Access did not accept ForceDisable.'
    }

    $results = foreach ($profile in $profiles) {
        $file = $profile.File
        $record = $managed.files | Where-Object file -eq $file
        $editedRows = @(
            @{ Id = 10; Name = 'UpdatedByOfficeIMO'; Rank = -17 },
            $originalRows[2],
            @{ Id = $profile.InsertedId; Name = 'InsertedByOfficeIMO'; Rank = 42 }
        )
        $accessRows = $editedRows + @{ Id = $profile.AccessId; Name = 'InsertedByAccess'; Rank = 50 }
        $source = Join-Path $inputs $file
        $output = Join-Path $outputs $file
        if ((Get-Sha256 $source) -cne $record.inputSha256 -or (Get-Sha256 $output) -cne $record.outputSha256) {
            throw "The input or writer output differs from the managed observations for $file."
        }

        $sourceRows = @(Get-NativeRows -Engine $engine -Path $source -Expected $originalRows -AbsentKeys @($profile.InsertedId, $profile.AccessId))
        Test-OrderKeys $engine $output $profile.InsertedId
        $officeimoRows = @(Get-NativeRows -Engine $engine -Path $output -Expected $editedRows -AbsentKeys @(20, $profile.AccessId))

        # Access receives separate working copies so observation and re-save cannot alter writer evidence.
        $sourceCopy = Join-Path $observations ('input-' + $file)
        $officeimoCopy = Join-Path $observations ('officeimo-' + $file)
        $accessCopy = Join-Path $observations ('access-' + $file)
        Copy-Item -LiteralPath $source -Destination $sourceCopy
        Copy-Item -LiteralPath $output -Destination $officeimoCopy
        Copy-Item -LiteralPath $output -Destination $accessCopy
        $sourceExports = Get-ApplicationExports -Application $application -Path $sourceCopy -OutputPrefix $sourceCopy
        $officeimoExports = Get-ApplicationExports -Application $application -Path $officeimoCopy -OutputPrefix $officeimoCopy
        Add-AccessRow -Application $application -Path $accessCopy -AutoNumber:$profile.AutoNumber
        $resavedExports = Get-ApplicationExports -Application $application -Path $accessCopy -OutputPrefix $accessCopy
        Test-OrderKeys $engine $accessCopy $profile.InsertedId -Resaved
        $resavedRows = @(Get-NativeRows -Engine $engine -Path $accessCopy -Expected $accessRows -AbsentKeys @(20))
        foreach ($name in $sourceExports.Keys) {
            if ($sourceExports[$name] -cne $officeimoExports[$name] -or $sourceExports[$name] -cne $resavedExports[$name]) {
                throw "Independent Access exports differ for $name in $file."
            }
        }

        $allocatedAutoNumber = if ($profile.AutoNumber) { $profile.AccessId }
        [pscustomobject]@{
            file = $file
            profile = $record.profile
            inputSha256 = $record.inputSha256
            writerOutputSha256 = $record.outputSha256
            accessResavedSha256 = Get-Sha256 $accessCopy
            orderContactKeys = @($profile.InsertedId, 10)
            inputRows = $sourceRows
            writerRows = $officeimoRows
            accessResavedRows = $resavedRows
            accessAllocatedAutoNumber = $allocatedAutoNumber
            activeWriterRejection = $lockRejections[$file]
            identicalApplicationExportSha256 = $sourceExports
        }
    }

    $appPath = (Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\MSACCESS.EXE' -ErrorAction SilentlyContinue).'(default)'
    $accessBuild = if ($appPath -and (Test-Path -LiteralPath $appPath)) {
        (Get-Item -LiteralPath $appPath).VersionInfo.FileVersion
    }
    $sourceCommit = git -C $repository rev-parse HEAD
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not identify the verification source revision.'
    }
    $sourceChanges = @(git -C $repository status --porcelain -- Sources/OfficeIMO.Access Sources/OfficeIMO.Access.Verification Sources/OfficeIMO.Core)
    if ($LASTEXITCODE -ne 0) {
        throw 'Could not identify local changes to the verification source.'
    }

    $evidence = [ordered]@{
        schemaVersion = 1
        sourceCommit = $sourceCommit
        sourceDirty = $sourceChanges.Count -ne 0
        writerAssemblySha256 = $managed.assemblySha256
        writerRuntime = $managed.runtime
        accessVersion = $application.Version
        accessBuild = $accessBuild
        daoVersion = $engine.Version
        daoProcessBitness = [IntPtr]::Size * 8
        oracleCulture = [Globalization.CultureInfo]::CurrentCulture.Name
        windowsAnsiCodePage = (Get-ItemProperty -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Nls\CodePage' -Name ACP).ACP
        macroAutomationSecurity = [int]$application.AutomationSecurity
        files = @($results)
    }
    $evidence | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath (Join-Path $root 'independent-row-edits.json') -Encoding utf8
    $results | Select-Object file, profile, writerOutputSha256, accessResavedSha256
} finally {
    if ($application) {
        $application.Quit(2)
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) | Out-Null
    }

    if ($engine) {
        [Runtime.InteropServices.Marshal]::FinalReleaseComObject($engine) | Out-Null
    }
}
