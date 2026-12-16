---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Find-OfficeEntity
## SYNOPSIS
Finds identifiers in text or the extracted text of a supported document.

## SYNTAX
### Text (Default)
```powershell
Find-OfficeEntity [-Text] <string> [-Entity <string[]>] [-MinimumConfidence <double>] [-IncludeValue] [<CommonParameters>]
```

### Path
```powershell
Find-OfficeEntity -Path <string[]> [-Entity <string[]>] [-MinimumConfidence <double>] [-IncludeValue] [<CommonParameters>]
```

### LiteralPath
```powershell
Find-OfficeEntity -LiteralPath <string[]> [-Entity <string[]>] [-MinimumConfidence <double>] [-IncludeValue] [<CommonParameters>]
```

## DESCRIPTION
Finds identifiers in text or the extracted text of a supported document.

## EXAMPLES

### EXAMPLE 1
```powershell
Find-OfficeEntity -Path ./contract.docx -Kind NationalId
```


### EXAMPLE 2
```powershell
PS> $text | Find-OfficeEntity -Entity Email -IncludeValue
```

Include matched values in the result.

## PARAMETERS

### -Entity
Entity kinds or scheme IDs. Omit to search the whole catalog.

```yaml
Type: String[]
Parameter Sets: Text, Path, LiteralPath
Aliases: Kind, Scheme
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeValue
Return the source spelling and normalized and formatted values.

```yaml
Type: SwitchParameter
Parameter Sets: Text, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Document paths taken literally.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -MinimumConfidence
Lowest confidence to report.

```yaml
Type: Double
Parameter Sets: Text, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Document paths supporting wildcards.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -Text
Text to inspect.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`
- `System.String[]`

## OUTPUTS

- `System.Management.Automation.PSObject`

## RELATED LINKS

- None
