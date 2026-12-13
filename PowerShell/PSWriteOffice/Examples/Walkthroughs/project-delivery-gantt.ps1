$project = New-OfficeProject -Name 'Service launch / delivery plan' -StartDate '2026-10-05 08:00'
$scope  = $project | Add-OfficeProjectTask -Name 'Agree scope and acceptance' -DurationDays 2 -PassThru
$design = $project | Add-OfficeProjectTask -Name 'Design the service' -DurationDays 2 -PassThru
$build  = $project | Add-OfficeProjectTask -Name 'Build and integrate' -DurationDays 4 -PassThru
$verify = $project | Add-OfficeProjectTask -Name 'Verify the release' -DurationDays 2 -PassThru
$launch = $project | Add-OfficeProjectTask -Name 'Launch milestone' -DurationDays 0 -PassThru

$project | Add-OfficeProjectDependency -Predecessor $scope -Successor $design
$project | Add-OfficeProjectDependency -Predecessor $design -Successor $build
$project | Add-OfficeProjectDependency -Predecessor $build -Successor $verify
$project | Add-OfficeProjectDependency -Predecessor $verify -Successor $launch
$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null

# The first task is done and the second is half done on the status date.
Set-OfficeProjectTask -Task $scope -PercentComplete 100
Set-OfficeProjectTask -Task $design -PercentComplete 50
$project | Save-OfficeProject -Path .\delivery-plan.xml

$options = New-OfficeProjectViewOptions -Kind Gantt -Timescale Day -StatusDate '2026-10-08' -Column Uid, Name -PageWidth 1200pt -PageHeight 675pt
$gantt = $project | Get-OfficeProjectView -Options $options -StoredDates
$gantt | Export-OfficeProjectReport -Path .\delivery-plan.pdf
$gantt | Export-OfficeProjectReport -Path .\delivery-plan.docx
