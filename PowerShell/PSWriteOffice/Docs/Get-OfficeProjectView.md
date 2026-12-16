---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeProjectView
## SYNOPSIS
Captures a Gantt chart, timeline, network, usage view or table of a project for Export-OfficeProjectReport.

## SYNTAX
### Calculated (Default)
```powershell
Get-OfficeProjectView [-Document <ProjectDocument>] [-Schedule <ProjectScheduleResult>] [-Kind <ProjectViewKind>] [-Options <ProjectViewOptions>] [<CommonParameters>]
```

### StoredDates
```powershell
Get-OfficeProjectView -StoredDates [-Document <ProjectDocument>] [-Kind <ProjectViewKind>] [-Options <ProjectViewOptions>] [<CommonParameters>]
```

## DESCRIPTION
The view uses calculated dates unless you add -StoredDates. The project itself does not change.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Get-OfficeProjectView -Kind Gantt | Export-OfficeProjectReport -Path ./delivery.pdf
```


### EXAMPLE 2
```powershell
Open-OfficeProject ./delivery.mpp -ReadOnly | Get-OfficeProjectView -StoredDates | Export-OfficeProjectReport -Path ./delivery.pdf
```


## PARAMETERS

### -Document
Project document.

```yaml
Type: ProjectDocument
Parameter Sets: Calculated, StoredDates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Kind
Layout of the view. Use -Options instead for selection, timescale and page settings.

```yaml
Type: ProjectViewKind
Parameter Sets: Calculated, StoredDates
Aliases: None
Possible values: Gantt, TaskUsage, ResourceUsage, ResourceHistogram, Network, Timeline, Table

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Options
Selection, timescale and page settings from New-OfficeProjectViewOptions.

```yaml
Type: ProjectViewOptions
Parameter Sets: Calculated, StoredDates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Schedule
Schedule to show, from Invoke-OfficeProjectSchedule. Omit it to calculate one for this view.

```yaml
Type: ProjectScheduleResult
Parameter Sets: Calculated
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StoredDates
Show the dates stored in the project instead of calculating them. Usage views and histograms need a calculated schedule.

```yaml
Type: SwitchParameter
Parameter Sets: StoredDates
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `OfficeIMO.Project.ProjectView`

## RELATED LINKS

- None
