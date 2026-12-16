---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordContentControl
## SYNOPSIS
Adds a structured content control to the current paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordContentControl [[-Text] <string>] [-Alias <string>] [-Tag <string>] [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a structured content control to the current paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeWordParagraph { Add-OfficeWordContentControl -Text 'Client' -Alias 'ClientName' }
```

Creates a content control with the specified text.

### EXAMPLE 2
```powershell
PS> New-OfficeWord -Path .\Forms\Access-Request.docx {
    WordHeading 'Access request'
    WordParagraph {
        WordText 'Employee: '
        WordContentControl -Text 'Full name' -Alias 'Employee' -Tag EmployeeName
    }
    WordParagraph {
        WordText 'System: '
        WordContentControl -Text 'System or share' -Alias 'System' -Tag System
    }
    WordParagraph {
        WordText 'Business reason: '
        WordContentControl -Text 'Why access is needed' -Alias 'Reason' -Tag Reason
    }
}
```

Labels each field and tags the controls so answers can be read back with Get-OfficeWordContentControl.

## PARAMETERS

### -Alias
Optional alias for the control.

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

### -Paragraph
Explicit paragraph to receive the control.

```yaml
Type: WordParagraph
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the created control.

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

### -Tag
Optional tag for the control.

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

### -Text
Initial text for the control.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordStructuredDocumentTag`

## RELATED LINKS

- None
