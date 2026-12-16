---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficePdfHeader
## SYNOPSIS
Composes running PDF Header text, child runs or the native builder inside New-OfficePdf.

## SYNTAX
### Text (Default)
```powershell
Set-OfficePdfHeader [-Text] <string> [-Alignment <OfficeAlignment>] [-Size <OfficeLength>] [-Type <OfficeHeaderFooterKind>] [<CommonParameters>]
```

### Content
```powershell
Set-OfficePdfHeader [-Content] <scriptblock> [-Alignment <OfficeAlignment>] [-Size <OfficeLength>] [-Type <OfficeHeaderFooterKind>] [<CommonParameters>]
```

### Builder
```powershell
Set-OfficePdfHeader -Compose <scriptblock> [<CommonParameters>]
```

## DESCRIPTION
Composes running PDF Header text, child runs or the native builder inside New-OfficePdf.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdf ./Report.pdf { Set-OfficePdfHeader { PdfText 'Internal' -Italic }; PdfParagraph 'Report' }
```


### EXAMPLE 2
```powershell
PS> New-OfficePdf -Path .\Reports\Quarterly-Ops.pdf {
    Set-OfficePdfHeader -Alignment Right {
        PdfImage .\Branding\Logo.png -Height 0.8cm
        PdfText ' Quarterly operations report' -Bold
    }
    PdfHeading 'Quarterly operations report'
}
```

Combines a logo and a bold report name, aligned right, using child commands.

## PARAMETERS

### -Alignment
Text alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Text, Content
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Compose
Advanced native Header builder, passed as the script argument.

```yaml
Type: ScriptBlock
Parameter Sets: Builder
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Content
Styled PdfText child commands.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Size
Text size; bare numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Running text supporting {page} and {pages} tokens.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Pages the header appears on: Default (every page without its own variant), First or Even.

```yaml
Type: OfficeHeaderFooterKind
Parameter Sets: Text, Content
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

- `System.Void`

## RELATED LINKS

- None
