#requires -Version 5.1
<#
.SYNOPSIS
Creates the synthetic flat and split native plans used to verify a weekly Project update.
.DESCRIPTION
Run in Windows PowerShell 5.1 with installed Microsoft Project. Each plan contains a
fixed-units work assignment with a dated resource exception and an unassigned milestone.
The before and after MPPs share their baseline and differ in a finish-to-start lag.
.PARAMETER OutputPath
A new directory to receive four MPP files and a producer manifest.
.EXAMPLE
powershell.exe -NoProfile -Sta -File Build/Project/New-ProjectWeeklyUpdateFixtures.ps1 -OutputPath ./artifacts/project/weekly-fixtures
.OUTPUTS
New native MPP fixture files and producer.json with their SHA-256 hashes.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string] $OutputPath)

$ErrorActionPreference = 'Stop'
$outputDirectory = [IO.Path]::GetFullPath($OutputPath)
if (Test-Path -LiteralPath $outputDirectory) { throw 'Choose a new output directory.' }
if (Get-Process WINPROJ -ErrorAction SilentlyContinue) { throw 'Close Microsoft Project before generating the weekly fixture plans.' }

$projectStart = [datetime]'2026-10-05T08:00:00'
$workdayStart = '08:00'
$lunchStart = '12:00'
$lunchFinish = '13:00'
$workdayFinish = '17:00'
$hoursPerDay = 8
$hoursPerWeek = 40
$splitStart = [datetime]'2026-10-06T08:00:00'
$splitFinish = [datetime]'2026-10-07T08:00:00'
$resourceException = [datetime]'2026-10-08'
$beforeLagMinutes = 0
$afterLagMinutes = $hoursPerDay * 60
$workMinutes = 4 * $afterLagMinutes
$finishToStart = 1
$missing = [Type]::Missing
$milestoneFinishes = @{
    flat = @([datetime]'2026-10-09T17:00:00', [datetime]'2026-10-12T17:00:00')
    split = @([datetime]'2026-10-12T17:00:00', [datetime]'2026-10-13T17:00:00')
}

$application = New-Object -ComObject MSProject.Application
$ownsApplication = $false
try {
    if ([int]$application.Projects.Count -ne 0) { throw 'Project automation returned an instance with an open document.' }
    $ownsApplication = $true
    $application.AutomationSecurity = 3
    $application.Visible = $false
    $application.DisplayAlerts = $false
    [void][IO.Directory]::CreateDirectory($outputDirectory)
    $producer = [ordered]@{
        producer = 'Microsoft Project'
        edition = [int]$application.Edition
        version = [string]$application.Version
        comBuild = [string]$application.Build
        build = (Get-Item (Join-Path $application.Path 'WINPROJ.EXE')).VersionInfo.FileVersion
        locale = (Get-Culture).Name
    }

    foreach ($shape in @('flat', 'split')) {
        Write-Verbose "Creating the $shape Project plan."
        if (!$application.FileNew()) { throw "Microsoft Project did not create the $shape plan." }
        $project = $application.ActiveProject
        $project.HoursPerDay = $hoursPerDay
        $project.HoursPerWeek = $hoursPerWeek
        $project.DefaultStartTime = $workdayStart
        $project.DefaultFinishTime = $workdayFinish
        if ($project.HoursPerDay -ne $hoursPerDay -or $project.HoursPerWeek -ne $hoursPerWeek) {
            throw 'Microsoft Project did not apply the weekly fixture duration units.'
        }

        $calendar = $project.Calendar
        if ($calendar.Exceptions.Count -ne 0 -or $calendar.WorkWeeks.Count -gt 1) {
            throw 'The weekly fixture base calendar must have no inherited date overrides.'
        }
        foreach ($dayIndex in 1..7) {
            $working = $dayIndex -in 2..6
            if ($working) {
                $day = $calendar.WeekDays.Item($dayIndex)
                [void]$day.Shift3.Clear()
                [void]$day.Shift4.Clear()
                [void]$day.Shift5.Clear()
                $changed = $application.BaseCalendarEditDays($calendar.Name, $missing, $missing, $dayIndex, $true, $workdayStart, $lunchStart, $lunchFinish, $workdayFinish)
            } else {
                $changed = $application.BaseCalendarEditDays($calendar.Name, $missing, $missing, $dayIndex, $false)
            }
            if (!$changed) { throw "Microsoft Project did not apply fixture calendar day $dayIndex." }
        }
        Write-Verbose "Calendar uses $($project.HoursPerDay) hours per day and $($project.HoursPerWeek) hours per week."

        $project.ProjectStart = $projectStart
        $project.CurrentDate = $projectStart
        $project.Title = "OfficeIMO weekly update $shape"
        $project.Author = 'OfficeIMO'
        $project.Company = 'OfficeIMO'
        $project.Manager = 'OfficeIMO'

        $resource = $project.Resources.Add('Engineer')
        $resource.BaseCalendar = $calendar.Name
        $resource.StandardRate = 100
        [void]$resource.Calendar.Exceptions.Add(1, $resourceException, $resourceException, 1, 'Resource maintenance')
        $build = $project.Tasks.Add('Weekly build')
        $build.Manual = $false
        $build.Type = 0
        $build.EffortDriven = $false
        $build.Duration = $workMinutes
        $assignment = $build.Assignments.Add($build.ID, $resource.ID, 1)
        $assignment.Work = $workMinutes

        $milestone = $project.Tasks.Add('Weekly milestone')
        $milestone.Manual = $false
        $milestone.Duration = 0
        $dependency = $milestone.TaskDependencies.Add($build, $finishToStart, $beforeLagMinutes)
        [void]$application.CalculateProject()
        if ($shape -eq 'split') {
            $build.Split($splitStart, $splitFinish)
            [void]$application.CalculateProject()
            if ($build.SplitParts.Count -ne 2) { throw 'The split fixture requires two task parts.' }
        }
        if ($assignment.Work -ne $workMinutes -or $assignment.ActualWork -ne 0) {
            throw "Unexpected work totals in the $shape fixture."
        }

        [void]$application.BaselineSave($true)
        $beforeFinish = [datetime]$milestone.Finish
        if ($beforeFinish -ne $milestoneFinishes[$shape][0]) {
            throw "Unexpected milestone finish in the $shape fixture before changing lag."
        }
        $beforePath = Join-Path $outputDirectory "$shape-before.mpp"
        Write-Verbose "Saving $shape-before.mpp."
        if (!$application.FileSaveAs($beforePath, 0, $missing, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.mpp')) { throw "Microsoft Project did not save $shape-before.mpp." }

        $dependency = $application.ActiveProject.Tasks.Item('Weekly milestone').TaskDependencies.Item(1)
        $dependency.Lag = $afterLagMinutes
        [void]$application.CalculateProject()
        $afterFinish = [datetime]$milestone.Finish
        if ($dependency.Lag -ne $afterLagMinutes -or $afterFinish -ne $milestoneFinishes[$shape][1] -or
            [datetime]$milestone.BaselineFinish -ne $beforeFinish) {
            throw "The $shape fixture did not move the milestone to the expected finish while retaining its baseline."
        }
        Write-Verbose "$shape milestone: $($beforeFinish.ToString('s')) to $($afterFinish.ToString('s')) with $afterLagMinutes minutes of lag."
        $afterPath = Join-Path $outputDirectory "$shape-after.mpp"
        Write-Verbose "Saving $shape-after.mpp."
        if (!$application.FileSaveAs($afterPath, 0, $missing, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.mpp')) { throw "Microsoft Project did not save $shape-after.mpp." }
        if (!$application.FileCloseEx(0)) { throw "Microsoft Project did not close the $shape plan." }
    }
} finally {
    try {
        if ($ownsApplication) { [void]$application.Quit(0) }
    } finally {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application)
    }
}

$producer.files = @(
    Get-ChildItem -LiteralPath $outputDirectory -Filter '*.mpp' -File | Sort-Object Name | ForEach-Object {
        [ordered]@{
            file = $_.Name
            sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            bytes = $_.Length
        }
    }
)
$producer | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $outputDirectory 'producer.json') -Encoding UTF8
