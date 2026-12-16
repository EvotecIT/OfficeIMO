---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordHeader
## SYNOPSIS
Adds content to a section header.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordHeader [[-Content] <scriptblock>] [-Type <OfficeHeaderFooterKind>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Ensures the requested header part (default/first/even) exists and executes the DSL scriptblock within it.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeWordSection { Add-OfficeWordHeader { Add-OfficeWordParagraph -Text 'Confidential' -Style Heading3 } }
```

Creates a section header that prints “Confidential”.

### EXAMPLE 2
```powershell
PS> New-OfficeWord -Path .\Reports\Q3-Service-Report.docx {
    WordHeader -Type First {
        WordParagraph 'Contoso IT · Service report'
    }
    WordHeader {
        WordParagraph {
            WordImage -Path .\Assets\Logo.png -Width 2.5cm
            WordText '  Q3 2026 service report'
        }
    }
    WordHeading 'Q3 2026 service report'
}
```

Shows the logo and title on later pages while the cover page gets its own header.

## PARAMETERS

### -Content
DSL scriptblock to execute inside the header.

```yaml
Type: ScriptBlock
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the object created or changed by the command.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
The header type to modify.

```yaml
Type: OfficeHeaderFooterKind
Parameter Sets: Default
Aliases: None
Possible values: Default, First, Even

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

- `OfficeIMO.Word.WordHeader`

## RELATED LINKS

- None
