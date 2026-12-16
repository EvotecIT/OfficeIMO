---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordCheckBox
## SYNOPSIS
Adds a checkbox content control to the current paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordCheckBox [-Checked] [-Alias <string>] [-Tag <string>] [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a checkbox content control to the current paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeWordParagraph { Add-OfficeWordCheckBox -Checked -Alias 'Approved' }
```

Creates a checked checkbox content control.

### EXAMPLE 2
```powershell
PS> $tasks = @(
    [pscustomobject]@{ Tag = 'DnsUpdated'; Task = 'DNS records updated'; Done = $true }
    [pscustomobject]@{ Tag = 'CertsRenewed'; Task = 'Certificates renewed'; Done = $true }
    [pscustomobject]@{ Tag = 'MonitoringOn'; Task = 'Monitoring enabled'; Done = $false }
)

New-OfficeWord -Path .\Projects\Go-Live-Checklist.docx {
    WordHeading 'Go-live checklist'
    foreach ($task in $tasks) {
        WordParagraph {
            WordCheckBox -Checked:$task.Done -Alias $task.Task -Tag $task.Tag
            WordText " $($task.Task)"
        }
    }
}
```

Writes one tagged check box per task, with completed tasks already checked.

## PARAMETERS

### -Alias
Optional alias for the control.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Checked
Set the checkbox as checked.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Paragraph
Explicit paragraph to receive the control.

```yaml
Type: WordParagraph
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the created control.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Tag
Optional tag for the control.

```yaml
Type: String
Parameter Sets: Default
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

- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordCheckBox`

## RELATED LINKS

- None
