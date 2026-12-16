---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeProjectAssignment
## SYNOPSIS
Assigns a project resource to a task by stable UID.

## SYNTAX
### Document (Default)
```powershell
Add-OfficeProjectAssignment [-Task] <OfficeProjectTaskSelector> [-Resource] <OfficeProjectResourceSelector> [-Document <ProjectDocument>] [-UnitsPercent <decimal>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Assigns a project resource to a task by stable UID.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Add-OfficeProjectAssignment -Task 1 -Resource 1 -UnitsPercent 50
```


### EXAMPLE 2
```powershell
PS> New-OfficeProject -Path .\Plans\Upgrade.mpp -Name 'SQL upgrade' -StartDate '2026-11-16' {
    $dba = Add-OfficeProjectResource 'Database team' -StandardRate 85 -PassThru
    $test = Add-OfficeProjectTask 'Test upgrade on staging' -DurationDays 4 -PassThru
    $docs = Add-OfficeProjectTask 'Update runbooks' -DurationDays 4 -PassThru
    Add-OfficeProjectAssignment -Task $test -Resource $dba -UnitsPercent 50
    Add-OfficeProjectAssignment -Task $docs -Resource $dba -UnitsPercent 50
}
```

Assigns one engineer at 50% to two parallel tasks.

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

### -Resource
Stable resource UID.

```yaml
Type: OfficeProjectResourceSelector
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Task
Stable task UID.

```yaml
Type: OfficeProjectTaskSelector
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -UnitsPercent
Assignment units as a percentage.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `OfficeIMO.Project.ProjectAssignment`

## RELATED LINKS

- None
