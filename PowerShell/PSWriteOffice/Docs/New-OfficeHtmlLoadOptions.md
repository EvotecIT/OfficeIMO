---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeHtmlLoadOptions
## SYNOPSIS
Creates HTML load options: the parsing profile, input trust, base URI and what the loaded document keeps.

## SYNTAX
### Default (Default)
```powershell
New-OfficeHtmlLoadOptions [-Profile <HtmlConversionProfile>] [-Trust <HtmlInputTrust>] [-BaseUri <string>] [-NoBodyContentsOnly] [-NoNormalizedHtml] [<CommonParameters>]
```

## DESCRIPTION
Creates HTML load options: the parsing profile, input trust, base URI and what the loaded document keeps.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeHtmlLoadOptions -BaseUri (Resolve-Path .\Assets) -NoBodyContentsOnly
Export-OfficeDocumentImage -Path .\Report.html -OutputPath .\Report.svg -Options $options
```


### EXAMPLE 2
```powershell
PS> $html = New-OfficeHtmlLoadOptions -Profile Document -BaseUri 'https://intranet.example.com/policies/' -Trust Untrusted
Get-ChildItem -Path .\SavedPages -Filter *.html | Convert-OfficeDocument -To Word -OutputDirectory .\Policies -Options $html
```

Uses the document profile and resolves relative links against the original site.

## PARAMETERS

### -BaseUri
Base URI used to resolve relative references.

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

### -NoBodyContentsOnly
Convert the whole document instead of only the body contents.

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

### -NoNormalizedHtml
Leave the normalized HTML out of the loaded document.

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

### -Profile
Built-in conversion profile.

```yaml
Type: HtmlConversionProfile
Parameter Sets: Default
Aliases: None
Possible values: Semantic, Document, HighFidelityPrint, PositionedReview

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Trust
Input trust level.

```yaml
Type: HtmlInputTrust
Parameter Sets: Default
Aliases: None
Possible values: Untrusted, Trusted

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

- `OfficeIMO.Html.HtmlLoadOptions`

## RELATED LINKS

- None
