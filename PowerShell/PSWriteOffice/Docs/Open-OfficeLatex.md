---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Open-OfficeLatex
## SYNOPSIS
Parses a LaTeX file or source string into OfficeIMO's native document model, with its parser diagnostics on Diagnostics.

## SYNTAX
### Path (Default)
```powershell
Open-OfficeLatex [-Path] <string> [-LoadOptions <LatexLoadOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Open-OfficeLatex -LiteralPath <string> [-LoadOptions <LatexLoadOptions>] [<CommonParameters>]
```

### Text
```powershell
Open-OfficeLatex -Text <string> [-LoadOptions <LatexLoadOptions>] [<CommonParameters>]
```

## DESCRIPTION
Parses a LaTeX file or source string into OfficeIMO's native document model.

## EXAMPLES

### EXAMPLE 1
```powershell
$doc = Open-OfficeLatex -Path .\paper.tex
```

Parses the file into a LatexDocument.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\thesis\chapters -Filter *.tex | ForEach-Object {
                $doc = Open-OfficeLatex -LiteralPath $_.FullName
                [pscustomobject]@{ File = $_.Name; Diagnostics = $doc.Diagnostics.Count }
            }
```

Counts the parse diagnostics for each chapter file.

## PARAMETERS

### -LiteralPath
Exact input path without wildcard expansion.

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
Load options, or a hashtable of their properties: parser settings, limits and encoding.

```yaml
Type: LatexLoadOptions
Parameter Sets: Path, LiteralPath, Text
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Path to a LaTeX file.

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

### -Text
LaTeX source text.

```yaml
Type: String
Parameter Sets: Text
Aliases: None
Possible values:

Required: True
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

- `OfficeIMO.Latex.LatexDocument`

## RELATED LINKS

- None
