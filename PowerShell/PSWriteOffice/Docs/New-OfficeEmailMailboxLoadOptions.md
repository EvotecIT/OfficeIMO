---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeEmailMailboxLoadOptions
## SYNOPSIS
Creates bounded mbox reader settings through ordinary PowerShell parameters.

## SYNTAX
### Options (Default)
```powershell
New-OfficeEmailMailboxLoadOptions [-MessageOptions <EmailLoadOptions>] [-Variant <MboxVariant>] [-MaxMessageCount <int>] [-MaxInputBytes <long>] [<CommonParameters>]
```

## DESCRIPTION
Creates bounded mbox reader settings through ordinary PowerShell parameters.

## EXAMPLES

### EXAMPLE 1
```powershell
$messageOptions = New-OfficeEmailLoadOptions -NoAttachmentContent
$options = New-OfficeEmailMailboxLoadOptions -MessageOptions $messageOptions -MaxMessageCount 5000
Open-OfficeEmailMailbox -Path .\Archive.mbox -LoadOptions $options -ReportVariable report
```


### EXAMPLE 2
```powershell
$message = New-OfficeEmailLoadOptions -NoAttachmentContent -MaxInputBytes 25MB
$options = New-OfficeEmailMailboxLoadOptions -MessageOptions $message -MaxInputBytes 2GB -Variant Auto
Open-OfficeEmailMailbox -Path .\Archive\2025.mbox -LoadOptions $options -ReportVariable report
```

Combines per-message limits with a mailbox size cap.

## PARAMETERS

### -MaxInputBytes
Maximum aggregate source bytes consumed from one mailbox.

```yaml
Type: Int64
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxMessageCount
Maximum messages in one mailbox.

```yaml
Type: Int32
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MessageOptions
Bounded policy applied independently to each message.

```yaml
Type: EmailLoadOptions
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
Escaping convention to decode.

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

- `OfficeIMO.Email.EmailLoadOptions`

## OUTPUTS

- `OfficeIMO.Email.EmailMailboxLoadOptions`

## RELATED LINKS

- None
