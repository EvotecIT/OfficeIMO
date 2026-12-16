---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeEmailMailbox
## SYNOPSIS
Reads a native mbox mailbox with bounded per-message diagnostics.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeEmailMailbox [-Path] <string> [-LoadOptions <EmailMailboxLoadOptions>] [-AsResult] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeEmailMailbox -LiteralPath <string> [-LoadOptions <EmailMailboxLoadOptions>] [-AsResult] [<CommonParameters>]
```

## DESCRIPTION
Reads a native mbox mailbox with bounded per-message diagnostics.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeEmailMailboxLoadOptions -MaxMessageCount 5000
Open-OfficeEmailMailbox -Path .\Archive.mbox -LoadOptions $options -AsResult
```


## PARAMETERS

### -AsResult
Return the load report with diagnostics instead of the mailbox.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact input path without wildcard expansion.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Optional mailbox variant and input limits.

```yaml
Type: EmailMailboxLoadOptions
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Path to an mbox or mbx file.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`

## OUTPUTS

- `OfficeIMO.Email.EmailMailbox`
- `OfficeIMO.Email.EmailLoadReport`

## RELATED LINKS

- None
