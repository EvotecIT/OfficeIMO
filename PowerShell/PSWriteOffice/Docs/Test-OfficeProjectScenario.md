---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeProjectScenario
## SYNOPSIS
Shows how an edit would move the schedule without changing the project.

## SYNTAX
### Document (Default)
```powershell
Test-OfficeProjectScenario [-ScriptBlock] <scriptblock> [-Document <ProjectDocument>] [-DatesOnly] [<CommonParameters>]
```

## DESCRIPTION
The script block edits a copy of the project, passed as its first argument. The result holds the schedule before and after, and each task that moves.

## EXAMPLES

### EXAMPLE 1
```powershell
$impact = $project | Test-OfficeProjectScenario { param($plan) $plan.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays(2) }
$impact.Changes | Format-Table TaskUid, FinishChange, CostChange
```


### EXAMPLE 2
```powershell
PS> foreach ($days in 1, 3, 5) {
                $impact = Test-OfficeProjectScenario -Document $project -DatesOnly { param($copy) $copy.Dependencies[0].Lag = [OfficeIMO.Project.ProjectDuration]::WorkingDays($days) }
                [pscustomobject]@{ LagDays = $days; Finish = ($impact.After.Tasks | Measure-Object Finish -Maximum).Maximum }
            }
```

Reports the project finish for a lag of one, three and five days.

## PARAMETERS

### -DatesOnly
Calculate task dates only, without assignments and costs.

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

### -Document
Project to examine.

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

### -ScriptBlock
Edit to try. It receives the copy as its first argument.

```yaml
Type: ScriptBlock
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `OfficeIMO.Project.ProjectScenarioResult`

## RELATED LINKS

- None
