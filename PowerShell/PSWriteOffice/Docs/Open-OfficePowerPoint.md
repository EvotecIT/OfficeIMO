---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficePowerPoint
## SYNOPSIS
Opens a presentation for explicit editing, or atomically saves a completed content block.

## SYNTAX
### Path (Default)
```powershell
Open-OfficePowerPoint [-Path] <string> [-ReadOnly] [-Password <securestring>] [-LoadOptions <PowerPointLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathContent
```powershell
Open-OfficePowerPoint [-Path] <string> [-Content] <scriptblock> [-PassThru] [-AllowLoss] [-Show] [-SaveOptions <PowerPointSaveOptions>] [-Password <securestring>] [-LoadOptions <PowerPointLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathContent
```powershell
Open-OfficePowerPoint [-Content] <scriptblock> -LiteralPath <string> [-PassThru] [-AllowLoss] [-Show] [-SaveOptions <PowerPointSaveOptions>] [-Password <securestring>] [-LoadOptions <PowerPointLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficePowerPoint -LiteralPath <string> [-ReadOnly] [-Password <securestring>] [-LoadOptions <PowerPointLoadOptions>] [-Untrusted] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Opening preserves the document's theme and encryption. Without a block, the returned document stays open until Close-OfficePowerPoint. A failed block leaves the source unchanged.

## EXAMPLES

### EXAMPLE 1
```powershell
$deck = Open-OfficePowerPoint -LiteralPath './Review[final].pptx'
Save-OfficePowerPoint -Document $deck -Path ./Review.pptx
Close-OfficePowerPoint -Document $deck
```


### EXAMPLE 2
```powershell
PS> Get-ChildItem -Path .\Decks -Filter *.pptx | ForEach-Object {
                Open-OfficePowerPoint -LiteralPath $_.FullName {
                    Update-OfficePowerPointText -Pattern 'FY2025' -Replacement 'FY2026' -SimpleMatch -IncludeNotes
                }
            }
```

Opens each presentation by its literal path and replaces the old fiscal year in slides and speaker notes.

## PARAMETERS

### -AllowLoss
Explicitly accept native-save loss for an authoring block; overrides SaveOptions.

```yaml
Type: SwitchParameter
Parameter Sets: PathContent, LiteralPathContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
An authoring block; the presentation is saved only after the block completes.

```yaml
Type: ScriptBlock
Parameter Sets: PathContent, LiteralPathContent
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Presentation path without wildcard expansion; accepts FileInfo.FullName and provider PSPath.

```yaml
Type: String
Parameter Sets: LiteralPathContent, LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Native load options or a hashtable, for example @{ MaxInputBytes = 50MB }.

```yaml
Type: PowerPointLoadOptions
Parameter Sets: Path, PathContent, LiteralPathContent, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the FileInfo after a completed authoring block.

```yaml
Type: SwitchParameter
Parameter Sets: PathContent, LiteralPathContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Source password as a SecureString, credential, or warned plaintext value.

```yaml
Type: SecureString
Parameter Sets: Path, PathContent, LiteralPathContent, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Presentation paths with FileSystem wildcard expansion.

```yaml
Type: String
Parameter Sets: Path, PathContent
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -ReadOnly
Return a read-only live presentation.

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

### -SaveOptions
Native save options or a hashtable, applied when a completed authoring block is saved.

```yaml
Type: PowerPointSaveOptions
Parameter Sets: PathContent, LiteralPathContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved document after a completed authoring block.

```yaml
Type: SwitchParameter
Parameter Sets: PathContent, LiteralPathContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Untrusted
Apply the engine's untrusted package limits, for presentations from outside.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathContent, LiteralPathContent, LiteralPath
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

- `OfficeIMO.PowerPoint.PowerPointDocument`
- `System.IO.FileInfo`

## RELATED LINKS

- None
