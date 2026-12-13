$project = New-OfficeProject -Name 'Customer portal / team workload' -StartDate '2026-10-05 08:00'
$work = @(
    @{ Name = 'Design the sign-in page'; Days = 3; Person = 'Maya Ellis' }
    @{ Name = 'Review access rights';    Days = 2; Person = 'Maya Ellis' }
    @{ Name = 'Build the order page';    Days = 4; Person = 'Leon Brooks' }
    @{ Name = 'Fix reported defects';    Days = 2; Person = 'Leon Brooks' }
    @{ Name = 'Write the user guide';    Days = 3; Person = 'Sofia Chen' }
    @{ Name = 'Test the release';        Days = 2; Person = 'Sofia Chen' }
)

$people = @{}
$tasks = @{}
foreach ($item in $work) {
    if (-not $people[$item.Person]) {
        $people[$item.Person] = $project | Add-OfficeProjectResource -Name $item.Person -PassThru
    }
    $tasks[$item.Name] = $project | Add-OfficeProjectTask -Name $item.Name -DurationDays $item.Days -PassThru
    $project | Add-OfficeProjectAssignment -Task $tasks[$item.Name] -Resource $people[$item.Person]
}
$project | Add-OfficeProjectDependency -Predecessor $tasks['Design the sign-in page'] -Successor $tasks['Build the order page']
$project | Add-OfficeProjectDependency -Predecessor $tasks['Build the order page'] -Successor $tasks['Test the release']
$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null

$options = New-OfficeProjectViewOptions -Kind ResourceHistogram -Timescale Day -PageWidth 1200pt -PageHeight 675pt -Column Name
$project | Get-OfficeProjectView -Options $options | Export-OfficeProjectReport -Path .\workload-before.pdf

# Leveling keeps the links and delays tasks until each person has one full day of work at most.
$leveling = $project | Invoke-OfficeProjectLeveling -Apply
$leveling.Moves | Format-Table TaskUid, OriginalStart, NotBefore

$project | Get-OfficeProjectView -Options $options | Export-OfficeProjectReport -Path .\workload.pdf
$project | Save-OfficeProject -Path .\workload.xml
