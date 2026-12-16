---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeOneNote
## SYNOPSIS
Closes a OneNote section or notebook that Open-OfficeOneNote returned, releasing what it holds.

## SYNTAX
### Section (Default)
```powershell
Close-OfficeOneNote -Section <OneNoteSection> [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Notebook
```powershell
Close-OfficeOneNote -Notebook <OneNoteNotebook> [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Closes a OneNote section or notebook that Open-OfficeOneNote returned, releasing what it holds.

## EXAMPLES

### EXAMPLE 1
```powershell
$section = Open-OfficeOneNote -Path .\Operations.one
$section.Pages | Select-Object Title
$section | Close-OfficeOneNote
```


### EXAMPLE 2
```powershell
PS> Close-OfficeOneNote -Section $section
```

Closes the object returned by Open-OfficeOneNote.

## PARAMETERS

### -Notebook
Notebook to close.

```yaml
Type: OneNoteNotebook
Parameter Sets: Notebook
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Section
Section to close.

```yaml
Type: OneNoteSection
Parameter Sets: Section
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.OneNote.OneNoteSection`
- `OfficeIMO.OneNote.OneNoteNotebook`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
