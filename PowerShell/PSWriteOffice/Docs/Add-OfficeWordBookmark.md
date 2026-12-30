---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordBookmark
## SYNOPSIS
Adds a bookmark around the content of the current paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordBookmark [-Name] <string> [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Cross-references to the bookmark show the text that is in the paragraph when the bookmark is added. On an empty paragraph the bookmark marks the position only.

## EXAMPLES

### EXAMPLE 1
```powershell
Add-OfficeWordParagraph { Add-OfficeWordText -Text 'Intro'; Add-OfficeWordBookmark -Name 'Intro' }
```

Creates a bookmark named Intro around the text of the paragraph.

### EXAMPLE 2
```powershell
$services = 'Email', 'VPN', 'File shares'

New-OfficeWord -Path .\Reports\Service-Review.docx {
    WordHeading 'Service review'
    WordList {
        foreach ($service in $services) {
            WordListItem {
                WordText $service -LinkBookmark ($service -replace '\s', '')
            }
        }
    }
    foreach ($service in $services) {
        WordHeading -Level 2 {
            WordText $service
            WordBookmark ($service -replace '\s', '')
        }
        WordParagraph "Availability and incidents for $service."
    }
}
```

Bookmarks each service heading and links to it from the summary list.

## PARAMETERS

### -Name
Bookmark name.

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

### -Paragraph
Explicit paragraph to receive the bookmark.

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
Emit the created bookmark.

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

- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordBookmark`

## RELATED LINKS

- None
