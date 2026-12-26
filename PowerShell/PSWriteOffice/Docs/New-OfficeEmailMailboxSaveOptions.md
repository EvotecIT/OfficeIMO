---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeEmailMailboxSaveOptions
## SYNOPSIS
Creates deterministic mbox writer settings through ordinary PowerShell parameters.

## SYNTAX
### Options (Default)
```powershell
New-OfficeEmailMailboxSaveOptions [-MessageOptions <EmailSaveOptions>] [-Variant <MboxVariant>] [<CommonParameters>]
```

## DESCRIPTION
Creates deterministic mbox writer settings through ordinary PowerShell parameters.

## EXAMPLES

### EXAMPLE 1
```powershell
$messageOptions = New-OfficeEmailSaveOptions -IncludeBccHeader
$options = New-OfficeEmailMailboxSaveOptions -MessageOptions $messageOptions -Variant Mboxo
$mailbox | Save-OfficeEmailMailbox -Path .\Archive.mbox -SaveOptions $options
```


### EXAMPLE 2
```powershell
$message = New-OfficeEmailSaveOptions -PreserveRawSource
$options = New-OfficeEmailMailboxSaveOptions -MessageOptions $message -Variant Mboxrd
Save-OfficeEmailMailbox -Document $mailbox -Path .\Archive\copy.mbox -SaveOptions $options
```

Uses the preserved raw source of each message where possible.

## PARAMETERS

### -MessageOptions
Settings for each message. Their loss and file conflict settings apply to the whole mailbox.

```yaml
Type: EmailSaveOptions
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Variant
Concrete mbox escaping convention to write.

```yaml
Type: MboxVariant
Parameter Sets: Options
Aliases: None
Possible values: Auto, Mboxo, Mboxrd, Mboxcl, Mboxcl2

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Email.EmailSaveOptions`

## OUTPUTS

- `OfficeIMO.Email.EmailMailboxSaveOptions`

## RELATED LINKS

- None
