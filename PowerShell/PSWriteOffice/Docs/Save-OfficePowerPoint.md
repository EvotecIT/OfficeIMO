---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Save-OfficePowerPoint
## SYNOPSIS
Saves a live presentation without closing it.

## SYNTAX
### Document (Default)
```powershell
Save-OfficePowerPoint [-Document] <PowerPointDocument> [-Path <string>] [-Password <securestring>] [-SaveOptions <PowerPointSaveOptions>] [-AllowLoss] [-Show] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Uses the supplied path or the document's associated destination and replaces an existing file unless NoClobber is set. Omitted Password preserves loaded encryption. SaveOptions accepts native options or a hashtable. PassThru returns the saved FileInfo.

## EXAMPLES

### EXAMPLE 1
```powershell
$deck = New-OfficePowerPoint
Save-OfficePowerPoint -Document $deck -Path ./Review.pptx -PassThru
Close-OfficePowerPoint -Document $deck
```


### EXAMPLE 2
```powershell
PS> $deck = Open-OfficePowerPoint -Path .\Templates\Monthly-Ops.pptx
Update-OfficePowerPointText -Document $deck -Pattern '{{Month}}' -Replacement (Get-Date -Format 'MMMM yyyy') -SimpleMatch
Save-OfficePowerPoint -Document $deck -Path .\Reports\Ops-October.pptx -Show
Close-OfficePowerPoint -Document $deck
```

Opens a monthly template, replaces its placeholder token, saves the result as this month's deck and opens it.

## PARAMETERS

### -AllowLoss
Explicitly accept reported native-save reductions; overrides SaveOptions when supplied.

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
Live presentation to save.

```yaml
Type: PowerPointDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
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

### -Password
Override the output password; omission preserves the document's loaded encryption.

```yaml
Type: SecureString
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
Optional new destination; omission uses the associated path.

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
Native save options or a hashtable of their property names.

```yaml
Type: PowerPointSaveOptions
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the saved file in its registered default application.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.PowerPoint.PowerPointDocument`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
