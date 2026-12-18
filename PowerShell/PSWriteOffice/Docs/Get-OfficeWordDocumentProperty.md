---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordDocumentProperty
## SYNOPSIS
Gets built-in, application and custom document properties.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordDocumentProperty [-Name <string[]>] [-Kind <OfficeDocumentPropertyKind[]>] [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordDocumentProperty [-Path] <string[]> [-Name <string[]>] [-Kind <OfficeDocumentPropertyKind[]>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordDocumentProperty -LiteralPath <string[]> [-Name <string[]>] [-Kind <OfficeDocumentPropertyKind[]>] [<CommonParameters>]
```

## DESCRIPTION
Gets built-in and custom document properties.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordDocumentProperty -Path .\Reports\Q3-Status.docx
```

Returns the built-in, application and custom properties of the document.

### EXAMPLE 2
```powershell
foreach ($file in Get-ChildItem -Path .\Reports\Q3 -Filter *.docx) {
                $status = Get-OfficeWordDocumentProperty -LiteralPath $file.FullName -Name ReleaseStatus -Kind Custom
                if ($status.Value -ne 'Approved') {
                    [pscustomobject]@{ Report = $file.Name; Status = $status.Value }
                }
            }
```

Reads the custom ReleaseStatus property of every report to find the ones not yet approved.

## PARAMETERS

### -Document
Live document; omission uses the enclosing Word content block.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Kind
Property families to return; all of them by default.

```yaml
Type: OfficeDocumentPropertyKind[]
Parameter Sets: Document, Path, LiteralPath
Aliases: None
Possible values: BuiltIn, Application, Custom

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal Word document paths, including FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Name
Property name filter; wildcards are supported.

```yaml
Type: String[]
Parameter Sets: Document, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Word document paths with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `PSWriteOffice.Models.OfficeDocumentPropertyInfo`: One Word or Excel document property.

## RELATED LINKS

- None
