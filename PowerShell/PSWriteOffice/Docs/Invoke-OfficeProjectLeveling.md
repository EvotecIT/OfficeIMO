---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Invoke-OfficeProjectLeveling
## SYNOPSIS
Delays tasks until no work resource is booked beyond its available units.

## SYNTAX
### Document (Default)
```powershell
Invoke-OfficeProjectLeveling [-Document <ProjectDocument>] [-WithinAvailableSlack] [-AllowSplitting] [-MaxDelayDays <int>] [-Apply] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Without -Apply the project stays unchanged and the result shows the planned moves.

## EXAMPLES

### EXAMPLE 1
```powershell
($project | Invoke-OfficeProjectLeveling).Moves
            $project | Invoke-OfficeProjectLeveling -Apply
```


### EXAMPLE 2
```powershell
PS> $project = Open-OfficeProject -Path .\Plans\Website.mpp
Invoke-OfficeProjectLeveling -Document $project -WithinAvailableSlack -Apply | Out-Null
Save-OfficeProject -Document $project
Close-OfficeProject -Document $project
```

Uses only the available slack, then saves the file.

## PARAMETERS

### -AllowSplitting
Allow remaining work to be split around a conflict.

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

### -Apply
Apply the result when it has no errors.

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
Project to level.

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

### -MaxDelayDays
Longest delay of one task, in days.

```yaml
Type: Int32
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WithinAvailableSlack
Move tasks only within their slack, so the project finish stays the same.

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

- `OfficeIMO.Project.ProjectLevelingResult`

## RELATED LINKS

- None
