---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeProjectResource
## SYNOPSIS
Returns project resources.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeProjectResource [-Document <ProjectDocument>] [-Uid <int[]>] [<CommonParameters>]
```

## DESCRIPTION
Returns project resources.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Get-OfficeProjectResource
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Migration.mpp -ReadOnly
Get-OfficeProjectResource -Document $project -Uid 1, 2 | Select-Object Uid, Name
```

Returns only the resources with the given UIDs.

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

- `OfficeIMO.Project.ProjectResource`

## RELATED LINKS

- None
