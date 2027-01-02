---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Merge-OfficeDocumentChange
## SYNOPSIS
Combines two people's changes to copies of the same Word, Excel or PowerPoint file.

## SYNTAX
### __AllParameterSets
```powershell
Merge-OfficeDocumentChange [-AncestorPath] <string> [-Path] <string> [-IncomingPath] <string> -OutputPath <string> [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The command compares both files with the version they started from and writes one file with the changes of both.
When both changed the same paragraph, cell or shape, nothing is written and the error lists every such place; the
conflicts are also in the TargetObject of the error. To join different documents one after another, use
Merge-OfficeDocument.

## EXAMPLES

### EXAMPLE 1
```powershell
Merge-OfficeDocumentChange -AncestorPath ./Contract.docx -Path ./Contract-Anna.docx -IncomingPath ./Contract-Ben.docx -OutputPath ./Contract-Merged.docx -PassThru
```


### EXAMPLE 2
```powershell
try { Merge-OfficeDocumentChange ./Budget.xlsx ./Budget-Anna.xlsx ./Budget-Ben.xlsx -OutputPath ./Budget-Merged.xlsx }
            catch { $_.TargetObject | Format-Table Location, Ancestor, Local, Incoming }
```


## PARAMETERS

### -AncestorPath
The version both copies started from.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncomingPath
The other changed copy.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file at OutputPath. Without it the command replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
File to write, with the extension of the three inputs. It must differ from them.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the saved file.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Your changed copy. The result is this file with the other changes added.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
