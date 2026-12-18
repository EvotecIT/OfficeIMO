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
New-OfficeEmailMailbox [-Path] <string> [-Content] <scriptblock> [-Force] [-SaveOptions <EmailMailboxSaveOptions>] [-PassThru] [-AllowLoss] [-Show] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Without a content block the new mailbox is returned. With one, the mailbox is available as $_ and is saved to Path when the block completes.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeEmailMailbox -Path .\Archive.mbox {
    $mailbox = $_
    Get-ChildItem .\Messages -Filter *.eml | ForEach-Object {
        $null = $mailbox.AddMessage([OfficeIMO.Email.EmailMailboxEntry]::new((Open-OfficeEmail -LiteralPath $_.FullName)))
    }
}
```


### EXAMPLE 2
```powershell
$mailbox = New-OfficeEmailMailbox
try { $mailbox | Save-OfficeEmailMailbox -Path ./Archive.mbox }
finally { $mailbox | Close-OfficeEmailMailbox }
```

Chooses the file name when saving the mailbox.

## PARAMETERS

### -AllowLoss
Explicitly accept reductions reported by the content block's native save.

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
Authoring block to complete before the document is atomically saved and closed.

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
Return the saved FileInfo after a completed content block.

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
Optional associated destination for a live document; required when a content block saves a file.

```yaml
Type: String
Parameter Sets: Live, Content
Aliases: FilePath
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Save options for the content block, or a hashtable of their properties. -AllowLoss overrides their loss policy.

```yaml
Type: EmailMailboxSaveOptions
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved result in its registered application after the content block succeeds.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Email.EmailMailbox`
- `System.IO.FileInfo`

## RELATED LINKS

- None
