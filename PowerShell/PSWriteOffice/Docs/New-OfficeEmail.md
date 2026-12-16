---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeEmail
## SYNOPSIS
Creates an email message, or builds one in a content block and saves it.

## SYNTAX
### Live (Default)
```powershell
New-OfficeEmail [[-Path] <string>] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Content
```powershell
New-OfficeEmail [-Path] <string> [-Content] <scriptblock> [-AllowLoss] [-PassThru] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Without a content block the new message is returned. With one, the message is available as $_ and is saved to Path when the block completes; the extension selects EML, EMLX, MSG, OFT or TNEF.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeEmail -Path .\Notice.eml {
    $_.Subject = 'Maintenance on Saturday'
    $_.Body.Text = 'The file servers restart at 22:00.'
}
```


### EXAMPLE 2
```powershell
PS> $draft = New-OfficeEmail -Path ./Draft.eml
try {
    $draft.Subject = 'Agenda'
    $draft.Body.Text = 'Review the May forecast.'
    $draft | Save-OfficeEmail
} finally { $draft | Close-OfficeEmail }
```

Saves the message to the path associated with it at creation.

## PARAMETERS

### -AllowLoss
Accept reductions reported when the message is saved.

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
Block that fills in the message, available as $_. The message is saved when the block completes.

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
Replace an existing file at Path.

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
Return the saved FileInfo after the block completes.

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
Destination file; required with a content block.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: None
Possible values:

Required: False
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

- `OfficeIMO.Email.EmailDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
