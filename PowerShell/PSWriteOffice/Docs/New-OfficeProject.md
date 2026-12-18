---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeProject
## SYNOPSIS
Creates a live project with an optional standard working calendar.

## SYNTAX
### Live (Default)
```powershell
New-OfficeProject [[-Path] <string>] [-Force] [-Name <string>] [-StartDate <DateTime>] [-NoStandardCalendar] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Content
```powershell
New-OfficeProject [-Path] <string> [-Content] <scriptblock> [-Force] [-SaveOptions <ProjectSaveOptions>] [-Name <string>] [-StartDate <DateTime>] [-NoStandardCalendar] [-PassThru] [-AllowLoss] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Creates a live project with an optional standard working calendar.

## EXAMPLES

### EXAMPLE 1
```powershell
$project = New-OfficeProject -Name Delivery -StartDate '2026-10-20 08:00'
```


### EXAMPLE 2
```powershell
New-OfficeProject -Path .\Plans\Office-Move.mpp -Name 'Office move' -StartDate '2026-11-02' {
    ProjectTask 'Plan the move' -DurationDays 5
    ProjectTask 'Pack and label' -DurationDays 3
    ProjectTask 'Move day' -DurationDays 1
    ProjectTask 'Office open' -DurationDays 0
    ProjectDependency 'Plan the move' 'Pack and label'
    ProjectDependency 'Pack and label' 'Move day'
    ProjectDependency 'Move day' 'Office open'
}
```

Adds tasks and finish-to-start links and saves the plan when the block ends.

## PARAMETERS

### -AllowLoss
Explicitly accept reductions reported by the content block's native save.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Authoring block to complete before the document is atomically saved and closed.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Force
Permit replacement of the associated destination.

```yaml
Type: SwitchParameter
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Project name.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoStandardCalendar
Do not create a Monday-to-Friday working calendar.

```yaml
Type: SwitchParameter
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved FileInfo after a completed content block.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Optional associated destination for a live document; required when a content block saves a file.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: FilePath
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.

```yaml
Type: ProjectSaveOptions
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved result in its registered application after the content block succeeds.

```yaml
Type: SwitchParameter
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StartDate
Explicit project start; omitted dates remain unspecified.

```yaml
Type: DateTime
Parameter Sets: Live, Content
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

- `None`

## OUTPUTS

- `OfficeIMO.Project.ProjectDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
