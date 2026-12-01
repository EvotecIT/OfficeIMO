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
$splitStart = [datetime]'2026-10-06T08:00:00'
$splitFinish = [datetime]'2026-10-07T08:00:00'
$resourceException = [datetime]'2026-10-08'
$beforeLagMinutes = 0
$afterLagMinutes = 480
$workMinutes = 1920
$finishToStart = 1
$missing = [Type]::Missing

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
        $project.ProjectStart = $projectStart
        $project.CurrentDate = $projectStart
        $project.Title = "OfficeIMO weekly update $shape"
        $project.Author = 'OfficeIMO'
        $project.Company = 'OfficeIMO'
        $project.Manager = 'OfficeIMO'

        $resource = $project.Resources.Add('Engineer')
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
        $beforeFinish = $milestone.Finish
        $beforePath = Join-Path $outputDirectory "$shape-before.mpp"
        Write-Verbose "Saving $shape-before.mpp."
        if (!$application.FileSaveAs($beforePath, 0, $missing, $missing, $missing, $missing, $missing, $missing, $missing, 'MSProject.mpp')) { throw "Microsoft Project did not save $shape-before.mpp." }

        $dependency = $application.ActiveProject.Tasks.Item('Weekly milestone').TaskDependencies.Item(1)
        $dependency.Lag = $afterLagMinutes
        [void]$application.CalculateProject()
        if ($dependency.Lag -ne $afterLagMinutes -or $milestone.Finish -eq $beforeFinish -or $milestone.BaselineFinish -ne $beforeFinish) {
            throw "The $shape fixture did not move the milestone while retaining its baseline."
        }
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
