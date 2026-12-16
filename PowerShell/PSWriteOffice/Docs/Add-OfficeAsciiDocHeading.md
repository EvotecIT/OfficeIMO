---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeAsciiDocHeading
## SYNOPSIS
Appends a section heading to an AsciiDoc document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeAsciiDocHeading [-Text] <string> [-Level <int>] [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeAsciiDocHeading [-Text] <string> -Document <AsciiDocDocument> [-Level <int>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Appends a section heading to an AsciiDoc document.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeAsciiDoc -Path ./notes.adoc { AsciiDocHeading 'Install' -Level 2 }
```


### EXAMPLE 2
```powershell
PS> New-OfficeAsciiDoc -Path ./runbook.adoc {
    foreach ($phase in 'Prepare', 'Deploy', 'Verify') {
        AsciiDocHeading $phase -Level 2
        AsciiDocParagraph "Record the results of $phase here."
    }
}
```

Starts each deployment phase with a heading at the same level.

## PARAMETERS

### -Document
Document to change. Omission uses the document of the enclosing New-OfficeAsciiDoc or Open-OfficeAsciiDoc block.

```yaml
Type: AsciiDocDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Level
Section level from 1 to 5. Defaults to 1.

```yaml
Type: Int32
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the added heading block.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Heading text, with AsciiDoc inline markup.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.AsciiDoc.AsciiDocDocument`

## OUTPUTS

- `System.Void`
- `OfficeIMO.AsciiDoc.AsciiDocBlock`

## RELATED LINKS

- None
