#requires -Version 5.1
<#
.SYNOPSIS
Creates native Access or Project fixtures and records read-only desktop observations.
.EXAMPLE
./Build/Project/New-AccessProjectOracle.ps1 -OutputDirectory ./artifacts/desktop-access -Product Access
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $OutputDirectory,
    [Parameter(Mandatory)][ValidateSet('Access', 'Project')][string] $Product
)

$ErrorActionPreference = 'Stop'
$root = (New-Item -ItemType Directory -Force -Path $OutputDirectory).FullName
$process = if ($Product -eq 'Access') { 'MSACCESS' } else { 'WINPROJ' }
if (Get-Process $process -ErrorAction SilentlyContinue) {
    throw "$process is already running. Generate fixtures in an otherwise idle Office session."
}

if ($Product -eq 'Access') {
    $app = New-Object -ComObject Access.Application
    try {
        $app.AutomationSecurity = 3
        if ([int]$app.AutomationSecurity -ne 3) { throw 'Access did not accept ForceDisable.' }
        $version = [string]$app.Version
        $build = (Get-Item (Join-Path $app.SysCmd(9) 'MSACCESS.EXE')).VersionInfo.FileVersion
        foreach ($profile in @(@{ Extension = 'accdb'; Format = 12 }, @{ Extension = 'mdb'; Format = 10 })) {
            $name = 'Batches.' + $profile.Extension
            $path = Join-Path $root $name
            $app.NewCurrentDatabase($path, $profile.Format)
            try {
                $db = $app.CurrentDb()
                try {
                    $db.Execute('CREATE TABLE Batches (BatchId LONG CONSTRAINT PK_Batches PRIMARY KEY, Item TEXT(20), Units LONG, UnitPrice CURRENCY)', 128)
                    $db.Execute("INSERT INTO Batches VALUES (1,'Birch',17,12.3456)", 128)
                    $db.Execute("INSERT INTO Batches VALUES (2,'Maple',NULL,-2.5000)", 128)
                    $query = $db.CreateQueryDef('StockByBatch', 'SELECT BatchId, Item, Units, UnitPrice FROM Batches ORDER BY BatchId;')
                    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($query)
                } finally {
                    $db.Close()
                    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($db)
                }
            } finally {
                $app.CloseCurrentDatabase()
            }

            $oracle = New-Object -ComObject DAO.DBEngine.120
            try {
                $db = $oracle.OpenDatabase($path, $false, $true)
                try {
                    $rows = $db.OpenRecordset('StockByBatch', 4)
                    try {
                        $observed = @(while (!$rows.EOF) {
                            $units = $rows.Fields.Item('Units').Value
                            [ordered]@{
                                Id = $rows.Fields.Item('BatchId').Value
                                Item = $rows.Fields.Item('Item').Value
                                Units = if ($units -is [DBNull]) { $null } else { $units }
                                UnitPrice = [decimal]$rows.Fields.Item('UnitPrice').Value
                            }
                            $rows.MoveNext()
                        })
                    } finally {
                        $rows.Close()
                        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($rows)
                    }
                    $data = [ordered]@{
                        Version = $version
                        Build = $build
                        Sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
                        Sql = $db.QueryDefs.Item('StockByBatch').SQL.TrimEnd()
                        Rows = $observed
                    }
                    $data | ConvertTo-Json -Depth 4 | Set-Content -Encoding ASCII (Join-Path $root "$name.json")
                } finally {
                    $db.Close()
                    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($db)
                }
            } finally {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($oracle)
            }
        }
    } finally {
        $app.Quit(2)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
} else {
    $path = Join-Path $root 'Workshop.mpp'
    $missing = [Type]::Missing
    $app = New-Object -ComObject MSProject.Application
    try {
        $app.AutomationSecurity = 3
        if ([int]$app.AutomationSecurity -ne 3) { throw 'Project did not accept ForceDisable.' }
        $app.DisplayAlerts = $false
        [void]$app.FileNew()
        $project = $app.ActiveProject
        $project.ProjectStart = [datetime]'2026-02-02T08:00:00'
        [void]$app.ProjectSummaryInfo($missing, 'Workshop inventory', 'Synthetic fixture', 'OfficeIMO', 'OfficeIMO', 'OfficeIMO')
        $count = $project.Tasks.Add('Count stock')
        $count.Manual = $false
        $count.Duration = 480
        $verify = $project.Tasks.Add('Verify stock')
        $verify.Manual = $false
        $verify.Duration = 240
        $verify.Predecessors = [string]$count.ID
        $verify.Notes = 'Check birch and maple separately.'
        $worker = $project.Resources.Add('Inventory clerk')
        [void]$verify.Assignments.Add($verify.ID, $worker.ID, 0.5)
        [void]$app.CalculateProject()
        [void]$app.FileSaveAs($path, 0, $false, $missing, $missing, $missing, $missing, $missing, 'MSProject.MPP')
        [void]$app.FileCloseEx(0)

        [void]$app.FileOpenEx($path, $true)
        try {
            $project = $app.ActiveProject
            $data = [ordered]@{
                Version = [string]$app.Version
                Build = (Get-Item (Join-Path $app.Path 'WINPROJ.EXE')).VersionInfo.FileVersion
                Sha256 = (Get-FileHash -LiteralPath $path).Hash.ToLowerInvariant()
                Tasks = @(foreach ($task in $project.Tasks) {
                    [ordered]@{
                        Name = $task.Name
                        UniqueId = [int]$task.UniqueID
                        DurationMinutes = [int]$task.Duration
                        Start = ([datetime]$task.Start).ToString('s')
                        Finish = ([datetime]$task.Finish).ToString('s')
                        Notes = $task.Notes
                    }
                })
                Predecessor = $project.Tasks.Item(2).Predecessors
                AssignmentUnits = [double]$project.Tasks.Item(2).Assignments.Item(1).Units
                Resource = $project.Resources.Item(1).Name
            }
            $data | ConvertTo-Json -Depth 4 | Set-Content -Encoding ASCII (Join-Path $root 'Workshop.mpp.json')
        } finally {
            [void]$app.FileCloseEx(0)
        }
    } finally {
        $app.Quit(0)
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}
