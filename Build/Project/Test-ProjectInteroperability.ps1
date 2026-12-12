#requires -Version 5.1
<#
.SYNOPSIS
Opens a Project/XML artifact in installed Microsoft Project and records semantic readback.
.DESCRIPTION
Run with Windows PowerShell 5.1. This opt-in interoperability oracle uses a new
application instance, disables macros, and closes without updating the input.
.EXAMPLE
powershell.exe -NoProfile -File Build/Project/Test-ProjectInteroperability.ps1 -InputPath ./authored.xml -OutputPath ./artifacts/project/readback
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string] $InputPath,
    [Parameter(Mandatory)][string] $OutputPath,
    [string] $ExpectedPath,
    [switch] $NativeRoundTrip,
    [switch] $ApplicationAlerts
)
$ErrorActionPreference = 'Stop'
$inputFile = [IO.Path]::GetFullPath($InputPath)
$outputDirectory = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $outputDirectory) { throw 'Choose a new output directory.' }
if (Get-Process WINPROJ -ErrorAction SilentlyContinue) { throw 'Close Microsoft Project before running the native oracle.' }
$inputHash = (Get-FileHash -LiteralPath $inputFile -Algorithm SHA256).Hash.ToLowerInvariant()
[void][IO.Directory]::CreateDirectory($outputDirectory)
$missing = [Type]::Missing
$app = New-Object -ComObject MSProject.Application
$ownsApplication = $false
try {
    if ([int]$app.Projects.Count -ne 0) { throw 'Project automation returned an instance with an open document.' }
    $ownsApplication = $true
    $app.AutomationSecurity = 3
    $app.Visible = $false
    $app.DisplayAlerts = [bool]$ApplicationAlerts
    if (!$app.FileOpenEx($inputFile, $true, 0)) { throw 'Microsoft Project did not open the input.' }
    function Read-ProjectModel($project) {
    $tasks = @($project.Tasks | Where-Object { $null -ne $_ } | ForEach-Object {
        $task = $_
        [ordered]@{
            uid = $task.UniqueID; id = $task.ID; name = $task.Name
            outlineLevel = $task.OutlineLevel; summary = $task.Summary
            parentUid = if ($task.OutlineLevel -gt 1) { $task.OutlineParent.UniqueID } else { 0 }
            durationMinutes = $task.Duration; workMinutes = $task.Work; cost = $task.Cost
            actualDurationMinutes = $task.ActualDuration; remainingDurationMinutes = $task.RemainingDuration
            critical = $task.Critical; totalSlackMinutes = $task.TotalSlack; freeSlackMinutes = $task.FreeSlack
            actualWorkMinutes = $task.ActualWork; remainingWorkMinutes = $task.RemainingWork
            percentComplete = $task.PercentComplete; percentWorkComplete = $task.PercentWorkComplete
            constraintType = [int]$task.ConstraintType; taskType = [int]$task.Type; priority = $task.Priority
            wbs = [string]$task.WBS
            start = [string]$task.Start; finish = [string]$task.Finish
            earlyStart = [string]$task.EarlyStart; earlyFinish = [string]$task.EarlyFinish
            lateStart = [string]$task.LateStart; lateFinish = [string]$task.LateFinish
            baselineStart = [string]$task.BaselineStart; baselineFinish = [string]$task.BaselineFinish; baselineWorkMinutes = $task.BaselineWork
            predecessors = [string]$task.Predecessors; notes = [string]$task.Notes
            text1 = [string]$task.Text1; baselineCost = $task.BaselineCost
            outlineCode1 = [string]$task.OutlineCode1
            recurring = [bool]$task.Recurring
            splitParts = @($task.SplitParts | ForEach-Object { [ordered]@{ start = [string]$_.Start; finish = [string]$_.Finish } })
            number1 = $task.Number1; number2 = $task.Number2; number3 = $task.Number3; flag1 = [bool]$task.Flag1; date1 = [string]$task.Date1
        }
    })
    # Project returns quantities for materials and minutes for labor through the same COM property.
    $materialUids = @{}
    $resources = @($project.Resources | Where-Object { $null -ne $_ } | ForEach-Object {
        $resourceRow = [ordered]@{ uid = $_.UniqueID; name = $_.Name; type = [int]$_.Type; standardRate = [string]$_.StandardRate; workMinutes = $_.Work; cost = $_.Cost; number1 = $_.Number1; text1 = [string]$_.Text1 }
        if ($resourceRow.type -eq 1) {
            $materialUids[[string]$resourceRow.uid] = $true
            $resourceRow.materialQuantity = $resourceRow.workMinutes
            $resourceRow.Remove('workMinutes')
        }
        $resourceRow
    })
    $calendars = @($project.BaseCalendars | ForEach-Object {
        [ordered]@{ name = $_.Name; exceptions = @($_.Exceptions | ForEach-Object {
            [ordered]@{ name = $_.Name; start = ([datetime]$_.Start).ToString('yyyy-MM-dd'); finish = ([datetime]$_.Finish).ToString('yyyy-MM-dd') }
        }) }
    })
    $assignments = @($project.Tasks | Where-Object { $null -ne $_ } | ForEach-Object { $_.Assignments } | Where-Object { $null -ne $_ } | ForEach-Object {
        $assignmentRow = [ordered]@{
            uid = $_.UniqueID; taskUid = $_.TaskUniqueID; resourceUid = $_.ResourceUniqueID
            units = $_.Units; cost = $_.Cost; workMinutes = $_.Work
            start = [string]$_.Start; finish = [string]$_.Finish
            actualWorkMinutes = $_.ActualWork; remainingWorkMinutes = $_.RemainingWork
            baselineStart = [string]$_.BaselineStart; baselineFinish = [string]$_.BaselineFinish
            baselineWorkMinutes = $_.BaselineWork; baselineCost = $_.BaselineCost
        }
        if ($materialUids.ContainsKey([string]$assignmentRow.resourceUid)) {
            $assignmentRow.materialQuantity = $assignmentRow.workMinutes
            $assignmentRow.Remove('workMinutes')
            foreach ($prefix in 'actual', 'remaining', 'baseline') {
                $assignmentRow[$prefix + 'MaterialQuantity'] = $assignmentRow[$prefix + 'WorkMinutes']
                $assignmentRow.Remove($prefix + 'WorkMinutes')
            }
        }
        $assignmentRow
    })
        return [ordered]@{ tasks = $tasks; resources = $resources; calendars = $calendars; assignments = $assignments }
    }
    $observed = Read-ProjectModel $app.ActiveProject
    $nativeRoundTripResult = $null
    if ($NativeRoundTrip) {
        $nativePath = Join-Path $outputDirectory 'application-save.mpp'
        if (!$app.FileSaveAs($nativePath, 0, $missing, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.mpp')) { throw 'Microsoft Project did not save its native round trip.' }
        if (!$app.FileCloseEx(0)) { throw 'Microsoft Project did not close its native save.' }
        $nativeHash = (Get-FileHash -LiteralPath $nativePath -Algorithm SHA256).Hash.ToLowerInvariant()
        if (!$app.FileOpenEx($nativePath, $true, 0)) { throw 'Microsoft Project did not reopen its native save.' }
        $reopened = Read-ProjectModel $app.ActiveProject
        $same = (ConvertTo-Json -InputObject $observed -Depth 8 -Compress) -ceq (ConvertTo-Json -InputObject $reopened -Depth 8 -Compress)
        $nativeRoundTripResult = [ordered]@{
            sha256 = $nativeHash
            sameObservedSemantics = $same
            reopened = $reopened
        }
    }
    $reexport = Join-Path $outputDirectory 'reexport.xml'
    if (!$app.FileSaveAs($reexport, 0, $missing, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.xml')) {
        throw 'Microsoft Project did not export the XML readback.'
    }
    # Project exports its compatibility baseline calendar but hides it in BaseCalendars.
    $export = New-Object System.Xml.XmlDocument
    $export.XmlResolver = $null
    $export.Load($reexport)
    $exportedCalendars = @($export.Project.Calendars.Calendar | Where-Object { $_.IsBaseCalendar -eq '1' } | ForEach-Object {
        [ordered]@{ uid = [int]$_.UID; name = [string]$_.Name; exceptionCount = $_.SelectNodes('./*[local-name()="Exceptions"]/*[local-name()="Exception"]').Count }
    })
    $result = [ordered]@{
        exportedCalendars = $exportedCalendars
        producer = 'Microsoft Project'; version = $app.Version; applicationAlertsEnabled = [bool]$ApplicationAlerts
        edition = [int]$app.Edition; comBuild = [string]$app.Build
        build = (Get-Item (Join-Path $app.Path 'WINPROJ.EXE')).VersionInfo.FileVersion
        inputSha256 = $inputHash
        tasks = $observed.tasks; resources = $observed.resources; calendars = $observed.calendars; assignments = $observed.assignments
        nativeRoundTrip = $nativeRoundTripResult
        reexportSha256 = (Get-FileHash -LiteralPath $reexport -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $result | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $outputDirectory 'readback.json') -Encoding UTF8
    if ($NativeRoundTrip -and !$nativeRoundTripResult.sameObservedSemantics) { throw 'Application save/reopen changed the observed semantics; inspect readback.json.' }
    if ($ExpectedPath) {
        # An expected file contains selected records and properties; omitted fields remain observable in readback.json.
        $expected = Get-Content -LiteralPath $ExpectedPath -Raw | ConvertFrom-Json
        if ($expected.PSObject.Properties['taskCount'] -and $expected.taskCount -ne $observed.tasks.Count) {
            throw "Expected $($expected.taskCount) tasks, observed $($observed.tasks.Count)."
        }
        if ($expected.PSObject.Properties['assignmentLinks']) {
            $links = @($observed.assignments | ForEach-Object { "$($_.taskUid)/$($_.resourceUid)" } | Sort-Object)
            if (($links -join ',') -cne (($expected.assignmentLinks | Sort-Object) -join ',')) {
                throw "Assignment relationships differ. Expected $($expected.assignmentLinks), observed $links."
            }
        }
        foreach ($section in @('tasks', 'resources', 'calendars', 'exportedCalendars', 'assignments')) {
            foreach ($record in @($expected.$section | Where-Object { $null -ne $_ })) {
                $key = if ($record.PSObject.Properties['uid']) { 'uid' } else { 'name' }
                $actual = @($result[$section] | Where-Object { $_[$key] -eq $record.$key })
                if ($actual.Count -ne 1) { throw "Expected exactly one $section record with $key=$($record.$key)." }
                foreach ($property in $record.PSObject.Properties) {
                    $actualJson = ConvertTo-Json -InputObject $actual[0][$property.Name] -Depth 6 -Compress
                    $expectedJson = ConvertTo-Json -InputObject $property.Value -Depth 6 -Compress
                    if ($actualJson -cne $expectedJson) { throw "Readback differs at $section/$($record.$key)/$($property.Name): expected $expectedJson, got $actualJson." }
                }
            }
        }
    }
} finally {
    try {
        if ($ownsApplication) { [void]$app.Quit(0) }
    } finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
}
if ((Get-FileHash -LiteralPath $inputFile -Algorithm SHA256).Hash.ToLowerInvariant() -cne $inputHash) {
    throw 'The input changed during read-only verification.'
}
$result | ConvertTo-Json -Depth 6
