$project = New-OfficeProject -Name 'Autumn release / milestone timeline' -StartDate '2026-10-05 08:00'
$previous = $null
foreach ($name in 'Prepare the pilot', 'Pilot ready', 'Run the pilot', 'Pilot accepted', 'Roll out the service', 'Service handover') {
    # A task without a duration is a milestone.
    $days = if ($name -in 'Pilot ready', 'Pilot accepted', 'Service handover') { 0 } else { 3 }
    $task = $project | Add-OfficeProjectTask -Name $name -DurationDays $days -PassThru
    if ($previous) { $project | Add-OfficeProjectDependency -Predecessor $previous -Successor $task }
    $previous = $task
}
$project | Invoke-OfficeProjectSchedule -Apply | Out-Null
$project | Save-OfficeProject -Path .\milestones.xml

$options = New-OfficeProjectViewOptions -Kind Timeline -Timescale Day -Column Name -PageWidth 1200pt -PageHeight 675pt
$timeline = $project | Get-OfficeProjectView -Options $options -StoredDates
$timeline | Export-OfficeProjectReport -Path .\milestones.pdf
$timeline | Export-OfficeProjectReport -Path .\milestones.pptx
$timeline | Export-OfficeProjectReport -Path .\milestones.xlsx
