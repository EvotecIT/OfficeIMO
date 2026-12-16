---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeOpenDocument
## SYNOPSIS
Saves a native OpenDocument model with entry-level preservation diagnostics.

## SYNTAX
### Document (Default)
```powershell
Save-OfficeOpenDocument [[-Path] <string>] -Document <OdfDocument> [-SaveOptions <OdfSaveOptions>] [-AllowLoss] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Saves a native OpenDocument model with entry-level preservation diagnostics.

## EXAMPLES

### EXAMPLE 1
```powershell
$document = New-OfficeOpenDocument -Path ./Proposal.odt
Save-OfficeOpenDocument -Document $document
```


### EXAMPLE 2
```powershell
PS> $doc = Open-OfficeOpenDocument -Path .\Reports\Budget.ods
Save-OfficeOpenDocument -Document $doc -Path .\Archive\Budget-2026.ods -PassThru -ReportVariable report
Close-OfficeOpenDocument -Document $doc
```

Fails if any content cannot be written and returns the save result.

## PARAMETERS

### -AllowLoss
Accept the content loss the save reports. Without it, a save that would lose content is refused.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
OpenDocument model to save.

```yaml
Type: OdfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Destination path; defaults to the document's associated save path.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReportVariable
Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SaveOptions
Optional package save and preservation settings.

```yaml
Type: OdfSaveOptions
Parameter Sets: Document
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

- `OfficeIMO.OpenDocument.OdfDocument`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
