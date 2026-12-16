---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeEmailMailbox
## SYNOPSIS
Creates an mbox mailbox, or builds one in a content block and saves it.

## SYNTAX
### Live (Default)
```powershell
New-OfficeEmailMailbox [[-Path] <string>] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Content
```powershell
New-OfficeEmailMailbox [-Path] <string> [-Content] <scriptblock> [-AllowLoss] [-PassThru] [-Force] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Without a content block the new mailbox is returned. With one, the mailbox is available as $_ and is saved to Path when the block completes.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeEmailMailbox -Path .\Archive.mbox {
    $mailbox = $_
    Get-ChildItem .\Messages -Filter *.eml | ForEach-Object {
        $null = $mailbox.AddMessage([OfficeIMO.Email.EmailMailboxEntry]::new((Open-OfficeEmail -LiteralPath $_.FullName)))
    }
}
```


### EXAMPLE 2
```powershell
PS> $mailbox = New-OfficeEmailMailbox
try { $mailbox | Save-OfficeEmailMailbox -Path ./Archive.mbox }
finally { $mailbox | Close-OfficeEmailMailbox }
```

Chooses the file name when saving the mailbox.

## PARAMETERS

### -AllowLoss
Accept reductions reported when the mailbox is saved.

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
Block that fills in the mailbox, available as $_. The mailbox is saved when the block completes.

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

- `OfficeIMO.Email.EmailMailbox`
- `System.IO.FileInfo`

## RELATED LINKS

- None
