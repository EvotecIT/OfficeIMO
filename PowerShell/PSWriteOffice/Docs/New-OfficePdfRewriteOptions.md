---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfRewriteOptions
## SYNOPSIS
Creates native PDF rewrite preservation checks for Test-OfficeDocument.

## SYNTAX
### Default (Default)
```powershell
New-OfficePdfRewriteOptions [-NoPageCount] [-NoPageGeometry] [-NoMetadata] [-NoOutlines] [-NoNamedDestinations] [-NoPageLabels] [-NoLinkAnnotations] [-NoAnnotations] [-NoForms] [-NoEmbeddedFiles] [-NoXmpMetadata] [-NoOutputIntents] [-NoOptionalContent] [-NoTaggedContent] [-NoCatalogViewSettings] [-NoOpenAction] [-NoCatalogActions] [-NoPageActions] [-NoViewerPreferences] [-NoDocumentVersionState] [-NoRevisionStructure] [-NoSecurityState] [-FormWidgetActions] [<CommonParameters>]
```

## DESCRIPTION
Creates native PDF rewrite preservation checks for Test-OfficePdfRewrite.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficePdfRewriteOptions -NoMetadata -NoXmpMetadata
(Test-OfficeDocument -Path ./Original.pdf -Options $options, @{ DifferencePath = './Updated.pdf' }).ThrowIfFailed()
```

The rewrite comparison runs with the Structure check; its PdfRewritePreservationReport is in NativeReports.

### EXAMPLE 2
```powershell
PS> Optimize-OfficePdf -Path .\Reports\Annual.pdf -OutputPath .\Out\Annual.pdf
            $options = New-OfficePdfRewriteOptions -NoDocumentVersionState -FormWidgetActions
            (Test-OfficeDocument -Path .\Reports\Annual.pdf -Check Structure -Options $options, @{ DifferencePath = '.\Out\Annual.pdf' }).ThrowIfFailed()
```

Fail the job when anything but the document version changed.

## PARAMETERS

### -FormWidgetActions
Require preservation of form field and widget actions.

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

### -NoAnnotations
Exclude annotations from preservation checks.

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

### -NoCatalogActions
Exclude catalog actions from preservation checks.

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

### -NoCatalogViewSettings
Exclude catalog view settings from preservation checks.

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

### -NoDocumentVersionState
Exclude document version state from preservation checks.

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

### -NoEmbeddedFiles
Exclude embedded files from preservation checks.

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

### -NoForms
Exclude forms from preservation checks.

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

### -NoLinkAnnotations
Exclude link annotations from preservation checks.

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

### -NoMetadata
Exclude metadata from preservation checks.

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

### -NoNamedDestinations
Exclude named destinations from preservation checks.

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

### -NoOpenAction
Exclude open action from preservation checks.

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

### -NoOptionalContent
Exclude optional content from preservation checks.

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

### -NoOutlines
Exclude outlines from preservation checks.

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

### -NoOutputIntents
Exclude output intents from preservation checks.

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

### -NoPageActions
Exclude page actions from preservation checks.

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

### -NoPageCount
Exclude page count from preservation checks.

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

### -NoPageGeometry
Exclude page geometry from preservation checks.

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

### -NoPageLabels
Exclude page labels from preservation checks.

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

### -NoRevisionStructure
Exclude revision structure from preservation checks.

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

### -NoSecurityState
Exclude security state from preservation checks.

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

### -NoTaggedContent
Exclude tagged content from preservation checks.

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

### -NoViewerPreferences
Exclude viewer preferences from preservation checks.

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

### -NoXmpMetadata
Exclude xmp metadata from preservation checks.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Pdf.PdfRewritePreservationOptions`

## RELATED LINKS

- None
