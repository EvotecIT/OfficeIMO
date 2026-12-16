---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficeAccess
## SYNOPSIS
Writes a qualified native database with strict loss protection.

## SYNTAX
### Document (Default)
```powershell
Save-OfficeAccess [[-Path] <string>] -Document <AccessDocument> [-AllowLoss] [-SaveOptions <AccessSaveOptions>] [-Assess] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Writes a qualified native database with strict loss protection.

## EXAMPLES

### EXAMPLE 1
```powershell
$database | Save-OfficeAccess -Path ./contacts.accdb
```


### EXAMPLE 2
```powershell
PS> Save-OfficeAccess -Document $database -Path .\Export\Contacts.mdb -AllowLoss -PassThru
```

Writes the same model as an Access 2003 database for an older line-of-business tool.

## PARAMETERS

### -AllowLoss
Explicitly accept reported native-save loss. Overrides SaveOptions.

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

### -Assess
Return the preflight assessment and leave the destination untouched.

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
Live database document.

```yaml
Type: AccessDocument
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
Destination filename.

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
Native save options or a hashtable of their properties, such as Format and Profile.

```yaml
Type: AccessSaveOptions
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

- `OfficeIMO.Access.AccessDocument`

## OUTPUTS

- `System.IO.FileInfo`
- `OfficeIMO.Access.AccessOperationReport`

## RELATED LINKS

- None
