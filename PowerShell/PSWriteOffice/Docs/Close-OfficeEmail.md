---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeEmail
## SYNOPSIS
Closes an email message without saving it, deleting any temporary attachment files it holds.

## SYNTAX
### __AllParameterSets
```powershell
Close-OfficeEmail -Document <EmailDocument> [<CommonParameters>]
```

## DESCRIPTION
Closes an email message without saving it, deleting any temporary attachment files it holds.

## EXAMPLES

### EXAMPLE 1
```powershell
$message | Close-OfficeEmail
```


### EXAMPLE 2
```powershell
PS> $message = Open-OfficeEmail -Path ./Update.eml
try { $message.Subject } finally { Close-OfficeEmail -Document $message }
```

Releases the open file in the finally block.

## PARAMETERS

### -Document
Message to close.

```yaml
Type: EmailDocument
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

- `OfficeIMO.Email.EmailDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
