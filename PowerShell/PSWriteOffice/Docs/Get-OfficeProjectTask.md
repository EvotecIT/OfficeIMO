---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeProjectTask
## SYNOPSIS
Returns project tasks as pipeline objects.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeProjectTask [-Document <ProjectDocument>] [-Uid <int[]>] [<CommonParameters>]
```

## DESCRIPTION
Returns project tasks as pipeline objects.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Get-OfficeProjectTask | Select-Object Uid, Name, Start, Finish
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Website.mpp -ReadOnly
Get-OfficeProjectTask -Document $project |
    Where-Object { $_.PercentComplete -lt 100 } |
    Select-Object Uid, Name, Start, Finish, PercentComplete |
    Export-OfficeExcel -Path .\Reports\Open-Tasks.xlsx -Sheet 'Open tasks'
Close-OfficeProject -Document $project
```

Exports tasks that are not complete to a workbook for the weekly status meeting.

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

### -Uid
Optional stable task UIDs.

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

- `OfficeIMO.Project.ProjectTask`

## RELATED LINKS

- None
