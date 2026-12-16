---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeOpenDocument
## SYNOPSIS
Loads a native ODT, ODS, ODP, or ODG document.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeOpenDocument [-Path] <string> [[-Content] <scriptblock>] [-PassThru] [-Show] [-Password <securestring>] [-LoadOptions <OdfLoadOptions>] [-AllowLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeOpenDocument [[-Content] <scriptblock>] -LiteralPath <string> [-PassThru] [-Show] [-Password <securestring>] [-LoadOptions <OdfLoadOptions>] [-AllowLoss] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Loads a native ODT, ODS, ODP, or ODG document.

## EXAMPLES

### EXAMPLE 1
```powershell
$doc = Open-OfficeOpenDocument -Path .\Report.odt
```

Returns the text, spreadsheet, presentation or drawing document.

### EXAMPLE 2
```powershell
Open-OfficeOpenDocument -Path .\Minutes.odt {
    OpenDocumentHeading 'Action items' -Level 2
    OpenDocumentParagraph 'Anna: renew the support contract by 15 November.'
    OpenDocumentParagraph 'Tomasz: schedule the failover test.'
}
```

Adds a section to an existing .odt file and saves it when the block ends.

### EXAMPLE 3
```powershell
$password = Read-Host -Prompt 'Spreadsheet password' -AsSecureString
$doc = Open-OfficeOpenDocument -Path .\Uploads\Budget.ods -Password $password -LoadOptions @{ MaxInputBytes = 50MB }
```

Prompts for the password and caps the package size before reading.

## PARAMETERS

### -AllowLoss
Accept content the editing block's save reports as lost.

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
An optional authoring block; omission returns the live document.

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
Exact source path without wildcard expansion.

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
Load options, or a hashtable of their properties: package, entry, XML and key-derivation limits. -Password overrides the options' password.

```yaml
Type: OdfLoadOptions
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
Emit the FileInfo after a completed authoring block.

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

### -Password
Password used to decrypt an encrypted OpenDocument package.

```yaml
Type: SecureString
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
Path to an ODT, ODS, ODP, or ODG file.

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

### -Show
Open the saved document after a completed authoring block.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`

## OUTPUTS

- `OfficeIMO.OpenDocument.OdfDocument`
- `OfficeIMO.OpenDocument.OdtDocument`
- `OfficeIMO.OpenDocument.OdsDocument`
- `OfficeIMO.OpenDocument.OdpDocument`
- `OfficeIMO.OpenDocument.OdgDocument`

## RELATED LINKS

- None
