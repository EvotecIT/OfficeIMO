---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeProjectAssignment
## SYNOPSIS
Returns project assignments.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeProjectAssignment [-Document <ProjectDocument>] [-Uid <int[]>] [<CommonParameters>]
```

## DESCRIPTION
Returns project assignments.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Get-OfficeProjectAssignment
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Migration.mpp -ReadOnly
Get-OfficeProjectAssignment -Document $project |
    Select-Object @{ Name = 'Task'; Expression = { $_.Task.Name } }, @{ Name = 'Resource'; Expression = { $_.Resource.Name } }, Units
```

Lists each assignment with its task and resource names.

## PARAMETERS

### -Document
Project document.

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

### -Uid
Optional stable identities.

```yaml
Type: Int32[]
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
