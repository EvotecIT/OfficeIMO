---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeProjectBaseline
## SYNOPSIS
Stores the current schedule as a baseline, so later progress can be compared with it.

## SYNTAX
### Document (Default)
```powershell
Set-OfficeProjectBaseline [[-Number] <int>] [-Document <ProjectDocument>] [-Schedule <ProjectScheduleResult>] [-Force] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Stores the current schedule as a baseline, so later progress can be compared with it.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Invoke-OfficeProjectSchedule -CalculateAssignments -Apply | Out-Null
            $project | Set-OfficeProjectBaseline
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Website.mpp
Invoke-OfficeProjectSchedule -Document $project -CalculateAssignments -Apply | Out-Null
Set-OfficeProjectBaseline -Document $project -Number 1 -Force
Save-OfficeProject -Document $project
Close-OfficeProject -Document $project
```

Recalculates the plan, stores baseline 1 and saves the file.

## PARAMETERS

### -Document
Project to change.

```yaml
Type: ProjectDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Force
Replace the baseline when that number is already in use.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Number
Baseline number, 0 to 10.

```yaml
Type: Int32
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the project.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Schedule
Schedule to store. It must include assignments and match the project's current state. Omit it to calculate one.

```yaml
Type: ProjectScheduleResult
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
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

- `OfficeIMO.Project.ProjectDocument`

## RELATED LINKS

- None
