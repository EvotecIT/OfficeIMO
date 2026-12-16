---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeEpubResource
## SYNOPSIS
Adds an image, font, stylesheet or media payload without executing it.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeEpubResource [-Path] <string> -Id <string> -MediaType <string> [-ContainerPath <string>] [-MaxInputBytes <long>] [-PassThru] [-Document <EpubPublication>] [<CommonParameters>]
```

## DESCRIPTION
Adds an image, font, stylesheet or media payload without executing it.

## EXAMPLES

### EXAMPLE 1
```powershell
$book | Add-OfficeEpubResource -Path ./cover.png -Id cover -MediaType image/png
```


### EXAMPLE 2
```powershell
PS> New-OfficeEpub -Path .\Out\Brand-Guide.epub -Title 'Brand guide' {
    EpubResource -Path .\Book\styles\book.css -Id css -MediaType text/css -ContainerPath 'Styles/book.css'
    EpubResource -Path .\Book\fonts\Inter.woff2 -Id inter -MediaType font/woff2 -ContainerPath 'Fonts/Inter.woff2'
    EpubChapter 'Typography' -Markdown (Get-Content -Path .\Book\typography.md -Raw)
}
```

Adds the house stylesheet and font so chapters can reference them.

## PARAMETERS

### -ContainerPath
Optional package-relative path; omission uses EPUB/assets and the source filename.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Gets or sets an explicit live document; omission uses the enclosing content block.

```yaml
Type: EpubPublication
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Id
Unique manifest identifier.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxInputBytes
Maximum input payload bytes.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MediaType
Explicit MIME type.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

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

### -Path
Literal payload path.

```yaml
Type: String
Parameter Sets: Default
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

- `OfficeIMO.Epub.EpubPublication`

## OUTPUTS

- `OfficeIMO.Epub.EpubManifestItem`

## RELATED LINKS

- None
