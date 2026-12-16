---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeEmailMailbox
## SYNOPSIS
Closes an mbox mailbox without saving it.

## SYNTAX
### __AllParameterSets
```powershell
Close-OfficeEmailMailbox -Document <EmailMailbox> [<CommonParameters>]
```

## DESCRIPTION
Closes an mbox mailbox without saving it.

## EXAMPLES

### EXAMPLE 1
```powershell
$mailbox | Close-OfficeEmailMailbox
```


### EXAMPLE 2
```powershell
PS> $mailbox = Open-OfficeEmailMailbox -Path ./Archive.mbox
try { $mailbox.Messages.Count } finally { Close-OfficeEmailMailbox -Document $mailbox }
```

Releases the open file in the finally block.

## PARAMETERS

### -Document
Mailbox to close.

```yaml
Type: EmailMailbox
Parameter Sets: __AllParameterSets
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

- `OfficeIMO.Email.EmailMailbox`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
