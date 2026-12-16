---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Compare-OfficeProject
## SYNOPSIS
Lists what changed between two revisions of a project.

## SYNTAX
### Document (Default)
```powershell
Compare-OfficeProject [-ReferenceDocument] <ProjectDocument> [-DifferenceDocument] <ProjectDocument> [<CommonParameters>]
```

## DESCRIPTION
Each result names the changed part, its UID and property, and the values before and after.

## EXAMPLES

### EXAMPLE 1
```powershell
$before = Open-OfficeProject ./plan-monday.mpp -ReadOnly
$after = Open-OfficeProject ./plan-friday.mpp -ReadOnly
Compare-OfficeProject $before $after | Where-Object Target -eq 'Task' | Format-Table EntityUid, PropertyName, Before, After
```


### EXAMPLE 2
```powershell
PS> $before = Open-OfficeProject -Path .\Plans\Monday.mpp -ReadOnly
$after = Open-OfficeProject -Path .\Plans\Friday.mpp -ReadOnly
Compare-OfficeProject $before $after |
    Where-Object { $_.Target -eq 'Task' -and $_.PropertyName -eq 'Finish' } |
    Select-Object EntityUid, Before, After
Close-OfficeProject -Document $before
Close-OfficeProject -Document $after
```

Shows the tasks whose finish date changed.

## PARAMETERS

### -DifferenceDocument
Changed project.

```yaml
Type: ProjectDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -ReferenceDocument
Original project.

```yaml
Type: ProjectDocument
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

- `OfficeIMO.Project.ProjectChange`

## RELATED LINKS

- None
