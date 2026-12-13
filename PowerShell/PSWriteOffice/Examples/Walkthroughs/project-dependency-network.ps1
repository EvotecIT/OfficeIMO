$project = New-OfficeProject -Name 'Platform release / dependency map' -StartDate '2026-10-05 08:00'
$plan = @(
    @{ Name = 'Discovery';           Days = 2; After = @() }
    @{ Name = 'API design';          Days = 2; After = 'Discovery' }
    @{ Name = 'Interface design';    Days = 2; After = 'Discovery' }
    @{ Name = 'Migration plan';      Days = 2; After = 'Discovery' }
    @{ Name = 'Build and integrate'; Days = 4; After = 'API design', 'Interface design' }
    @{ Name = 'Migration rehearsal'; Days = 2; After = 'Migration plan' }
    @{ Name = 'Acceptance';          Days = 2; After = 'Build and integrate', 'Migration rehearsal' }
    @{ Name = 'Release';             Days = 0; After = 'Acceptance' }
)

$tasks = @{}
foreach ($item in $plan) {
    $tasks[$item.Name] = $project | Add-OfficeProjectTask -Name $item.Name -DurationDays $item.Days -PassThru
    foreach ($name in $item.After) {
        $project | Add-OfficeProjectDependency -Predecessor $tasks[$name] -Successor $tasks[$item.Name]
    }
}
$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
Set-OfficeProjectTask -Task $tasks['Discovery'] -PercentComplete 100
Set-OfficeProjectTask -Task $tasks['API design'] -PercentComplete 50
$project | Save-OfficeProject -Path .\dependency-map.xml

$options = New-OfficeProjectViewOptions -Kind Network -NetworkLayout Dependency -PageWidth 1600pt -PageHeight 900pt
$project | Get-OfficeProjectView -Options $options -StoredDates | Export-OfficeProjectReport -Path .\dependency-map.pdf
