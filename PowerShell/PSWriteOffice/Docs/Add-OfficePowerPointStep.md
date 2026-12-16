---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePowerPointStep
## SYNOPSIS
Adds a process step to the current designed slide.

## SYNTAX
### Step (Default)
```powershell
Add-OfficePowerPointStep [-Title] <string> [[-Text] <string>] [-Number <string>] [<CommonParameters>]
```

## DESCRIPTION
Adds a process step to the current designed slide.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> PowerPointSlide -Title 'Operating rhythm' {
    PowerPointStep 'Collect' 'Gather health signals'
    PowerPointStep 'Review' 'Confirm decisions with owners'
    PowerPointStep 'Act' 'Track actions to closure'
}
```

Adds steps to a slide, which gives it the Process layout.

### EXAMPLE 2
```powershell
PS> New-OfficePowerPoint -Path .\Projects\Mail-Migration.pptx {
    PowerPointSlide -Title 'Mail migration' -Subtitle 'Plan for November'
    PowerPointSlide -Title 'Five-week plan' {
        PowerPointStep 'Pilot' 'IT and two volunteer teams' -Number 'Week 1'
        PowerPointStep 'Wave 1' 'Head office, 400 mailboxes' -Number 'Week 2'
        PowerPointStep 'Wave 2' 'Regional offices, 650 mailboxes' -Number 'Week 3'
        PowerPointStep 'Shared mailboxes' 'Rooms and team mailboxes' -Number 'Week 4'
        PowerPointStep 'Decommission' 'Retire the old mail servers' -Number 'Week 5'
    }
}
```

Shows the migration as numbered weeks with what happens in each.

## PARAMETERS

### -Number
Gets or sets the number.

```yaml
Type: String
Parameter Sets: Step
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Gets or sets the text.

```yaml
Type: String
Parameter Sets: Step
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Gets or sets the title.

```yaml
Type: String
Parameter Sets: Step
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

- `None`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
