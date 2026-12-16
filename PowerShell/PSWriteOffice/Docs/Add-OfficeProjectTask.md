---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeProjectTask
## SYNOPSIS
Adds a task or summary with a duration expressed in working days.

## SYNTAX
### Document (Default)
```powershell
Add-OfficeProjectTask [-Name] <string> [-Document <ProjectDocument>] [-DurationDays <Decimal>] [-Parent <OfficeProjectTaskSelector>] [-Summary] [-Manual] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a task or summary with a duration expressed in working days.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Add-OfficeProjectTask -Name Design -DurationDays 3 -PassThru
```


### EXAMPLE 2
```powershell
PS> $phases = [ordered]@{
    Discovery = @{ 'Stakeholder interviews' = 4; 'Requirements sign-off' = 1 }
    Delivery = @{ 'Build' = 15; 'User acceptance testing' = 5 }
}
New-OfficeProject -Path .\Plans\Website.mpp -Name 'Website redesign' -StartDate '2026-11-09' {
    foreach ($phase in $phases.Keys) {
        $summary = Add-OfficeProjectTask $phase -Summary -PassThru
        foreach ($task in $phases[$phase].GetEnumerator()) {
            Add-OfficeProjectTask $task.Key -DurationDays $task.Value -Parent $summary
        }
    }
    Add-OfficeProjectTask 'Go live' -DurationDays 0
}
```

Adds a summary task per phase with child tasks and a milestone at the end.

## PARAMETERS

### -Document
Project to inspect or change.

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

### -DurationDays
Working duration in days.

```yaml
Type: Decimal
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Manual
Use manual task scheduling instead of automatic scheduling.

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

### -Name
Task name.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Parent
Parent summary UID; omission adds a root task.

```yaml
Type: OfficeProjectTaskSelector
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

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

### -Summary
Create a summary task.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `OfficeIMO.Project.ProjectTask`

## RELATED LINKS

- None
