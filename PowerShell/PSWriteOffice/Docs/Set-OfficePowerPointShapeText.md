---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficePowerPointShapeText
## SYNOPSIS
Sets text on an existing PowerPoint text box or slide placeholder.

## SYNTAX
### Text (Default)
```powershell
Set-OfficePowerPointShapeText [-InputObject] <Object> [-Text] <string> [-PassThru] [<CommonParameters>]
```

### Content
```powershell
Set-OfficePowerPointShapeText [-InputObject] <Object> [-Content] <scriptblock> [-PassThru] [<CommonParameters>]
```

### PlaceholderText
```powershell
Set-OfficePowerPointShapeText [-Text] <string> -Type <PowerPointPlaceholderType> [-Slide <PowerPointSlideSelector>] [-Index <UInt32>] [-IgnoreMissing] [-PassThru] [<CommonParameters>]
```

### PlaceholderContent
```powershell
Set-OfficePowerPointShapeText [-Content] <scriptblock> -Type <PowerPointPlaceholderType> [-Slide <PowerPointSlideSelector>] [-Index <UInt32>] [-IgnoreMissing] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Accepts a PowerPointTextBox object or a PowerPointShapeInfo record returned by
Get-OfficePowerPointShape, or selects a placeholder of a slide with -Type and -Index. The existing text box keeps
its type, index and geometry. Use a New-OfficePowerPoint or Open-OfficePowerPoint content block to save completed edits atomically.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficePowerPointShape -Document $ppt -Text 'Draft' -Kind TextBox |
                Set-OfficePowerPointShapeText -Text 'Ready'
```

Accepts shape metadata returned by Get-OfficePowerPointShape.

### EXAMPLE 2
```powershell
$ppt = Open-OfficePowerPoint -Path .\Release.pptx
Get-OfficePowerPointShape -Document $ppt -Text 'Status marker' -Kind TextBox |
    Set-OfficePowerPointShapeText -Text 'Status marker: Ready for launch'
Save-OfficePowerPoint -Document $ppt
Close-OfficePowerPoint -Document $ppt
```

Searches the existing deck, edits the matched text box, and saves the presentation.

### EXAMPLE 3
```powershell
Open-OfficePowerPoint -Path ./Review.pptx {
    Set-OfficePowerPointShapeText -Slide 1 -Type Title -Text 'Quarterly review'
}
```


### EXAMPLE 4
```powershell
Open-OfficePowerPoint -Path ./Review.pptx {
    Set-OfficePowerPointShapeText -Slide 2 -Type Body -Content {
        PowerPointParagraph { PowerPointText 'Status: ' -Bold; PowerPointText 'Healthy' }
        PowerPointParagraph 'All regions are operational.'
    }
}
```

Use Get-OfficePowerPointPlaceholder -Slide 2 inside the open presentation to check the placeholder types in your template.

## PARAMETERS

### -Content
Replacement rich paragraphs and runs, using PowerPointParagraph and PowerPointText.

```yaml
Type: ScriptBlock
Parameter Sets: Content, PlaceholderContent
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IgnoreMissing
Leave the slide unchanged when the placeholder is absent; the content callback is not run.

```yaml
Type: SwitchParameter
Parameter Sets: PlaceholderText, PlaceholderContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Index
Optional native placeholder index within the selected type.

```yaml
Type: UInt32
Parameter Sets: PlaceholderText, PlaceholderContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -InputObject
PowerPoint text box or shape-info record for a text box to update.

```yaml
Type: Object
Parameter Sets: Text, Content
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the updated text box so additional OfficeIMO operations can continue.

```yaml
Type: SwitchParameter
Parameter Sets: Text, Content, PlaceholderText, PlaceholderContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Slide
Native slide or one-based slide number holding the placeholder; omission uses the current slide block.

```yaml
Type: PowerPointSlideSelector
Parameter Sets: PlaceholderText, PlaceholderContent
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Replacement text. A null or empty value clears the text box.

```yaml
Type: String
Parameter Sets: Text, PlaceholderText
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Placeholder type to update.

```yaml
Type: PowerPointPlaceholderType
Parameter Sets: PlaceholderText, PlaceholderContent
Aliases: None
Possible values: Title, Body, CenteredTitle, SubTitle, DateAndTime, SlideNumber, Footer, Header, Object, Chart, Table, ClipArt, Diagram, Media, SlideImage, Picture

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.Object`

## OUTPUTS

- `OfficeIMO.PowerPoint.PowerPointTextBox`

## RELATED LINKS

- None
