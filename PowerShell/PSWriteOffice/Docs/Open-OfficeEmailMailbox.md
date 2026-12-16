---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeEmailMailbox
## SYNOPSIS
Reads an mbox mailbox, or edits it in a content block that saves it back.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeEmailMailbox [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-AllowLoss] [-LoadOptions <EmailMailboxLoadOptions>] [-ReportVariable <string>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeEmailMailbox [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-AllowLoss] [-LoadOptions <EmailMailboxLoadOptions>] [-ReportVariable <string>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Reads a native mbox mailbox with bounded per-message diagnostics.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $mailbox = Open-OfficeEmailMailbox -Path .\Archive.mbox -LoadOptions @{ MaxMessageCount = 5000 } -ReportVariable report
$mailbox.Messages.Count
```


### EXAMPLE 2
```powershell
PS> Open-OfficeEmailMailbox -Path .\Archive.mbox { $null = $_.RemoveMessage($_.Messages[0]) }
```


## PARAMETERS

### -AllowLoss
Accept reductions reported when the block's changes are saved.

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

### -Content
Block that edits the mailbox, available as $_. The file is saved when the block completes; without a block the mailbox is returned.

```yaml
Type: ScriptBlock
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: 1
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
Mailbox variant, message limits and size limits, or a hashtable of their properties.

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

### -PassThru
Return the saved FileInfo after the block completes.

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

### -ReportVariable
Name of a variable that receives the read report with its diagnostics, without the dollar sign. Several mailboxes store an array in pipeline order.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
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

- `System.String`

## OUTPUTS

- `OfficeIMO.Email.EmailMailbox`
- `System.IO.FileInfo`

## RELATED LINKS

- None
