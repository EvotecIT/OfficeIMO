---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeProjectResource
## SYNOPSIS
Adds a work resource with an optional standard rate.

## SYNTAX
### Document (Default)
```powershell
Add-OfficeProjectResource [-Name] <string> [-Document <ProjectDocument>] [-StandardRate <Decimal>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a work resource with an optional standard rate.

## EXAMPLES

### EXAMPLE 1
```powershell
$project | Add-OfficeProjectResource -Name Engineer -StandardRate 125 -PassThru
```


### EXAMPLE 2
```powershell
PS> $team = Import-OfficeCsv -Path .\Data\Team.csv
New-OfficeProject -Path .\Plans\Migration.mpp -Name 'Mail migration' {
    foreach ($member in $team) {
        Add-OfficeProjectResource $member.Name -StandardRate ([decimal]$member.HourlyRate)
    }
}
```

Adds one resource per team member with an hourly standard rate from a CSV.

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

### -Name
Resource name.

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

### -StandardRate
Standard work rate in the project currency.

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

- `OfficeIMO.Project.ProjectResource`

## RELATED LINKS

- None
