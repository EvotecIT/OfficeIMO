---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeRtf
## SYNOPSIS
Saves an RtfDocument to its original path or to a new path.

## SYNTAX
### Document (Default)
```powershell
Save-OfficeRtf [[-Path] <string>] -Document <RtfDocument> [-SaveOptions <RtfSaveOptions>] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Unlike the other Save-Office commands, this one saves even when something in the original file can't be kept, and names it in a warning.

## EXAMPLES

### EXAMPLE 1
```powershell
Save-OfficeRtf -Document $rtf -Path .\Copy.rtf
```


### EXAMPLE 2
```powershell
PS> Get-ChildItem -Path .\Export -Filter *.rtf | ForEach-Object {
                $rtf = Open-OfficeRtf -LiteralPath $_.FullName
                Save-OfficeRtf -Document $rtf.Document -Path (Join-Path .\Archive $_.Name) -PassThru
            }
```

Reads each exported file and writes a clean copy into the archive folder.

## PARAMETERS

### -Document
RTF document to save.

```yaml
Type: RtfDocument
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
Optional destination, which becomes the document's FilePath; omission saves to its FilePath.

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
Save options, or a hashtable of their properties. RTF saves keep going when content can't be kept and name it in a warning, unless the options set LossPolicy to Fail.

```yaml
Type: RtfSaveOptions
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

- `OfficeIMO.Rtf.RtfDocument`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
