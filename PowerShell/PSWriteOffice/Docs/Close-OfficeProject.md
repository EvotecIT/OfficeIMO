---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeProject
## SYNOPSIS
Closes a project without implicitly saving it.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeProject -Document <ProjectDocument> [<CommonParameters>]
```

## DESCRIPTION
Closes a project without implicitly saving it.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Close-OfficeProject
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Office-Move.mpp -ReadOnly
Get-OfficeProjectTask -Document $project | Select-Object Uid, Name, Start, Finish
Close-OfficeProject -Document $project
```

Lists the tasks of a plan and releases it.

## PARAMETERS

### -Document
Project to inspect or change.

```yaml
Type: ProjectDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Project.ProjectDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
