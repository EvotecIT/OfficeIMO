---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeWordDocumentProperty
## SYNOPSIS
Sets built-in, application and custom document properties on a Word document.

## SYNTAX
### __AllParameterSets
```powershell
Set-OfficeWordDocumentProperty [-Document <WordDocument>] [-Title <string>] [-Subject <string>] [-Author <string>] [-Keywords <string>] [-Description <string>] [-Category <string>] [-Revision <string>] [-LastModifiedBy <string>] [-Version <string>] [-Created <DateTimeOffset>] [-Modified <DateTimeOffset>] [-LastPrinted <DateTimeOffset>] [-Company <string>] [-Manager <string>] [-CustomProperty <IDictionary>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Only the parameters you supply change the document. Custom properties come from a hashtable; a $null value removes one.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeWord -Path .\QuarterlyReport.docx {
    Set-OfficeWordDocumentProperty -Title 'Quarterly Report' -Author 'Finance' -CustomProperty @{ ReleaseStatus = 'Approved' }
    Add-OfficeWordParagraph -Text 'Approved quarterly report'
}
Get-OfficeWordDocumentProperty -Path .\QuarterlyReport.docx -Name Title, ReleaseStatus
```

Writes document metadata during composition and reads it back for proof.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Reports\Q3 -Filter *.docx | Open-OfficeWord {
                Set-OfficeWordDocumentProperty -Subject 'Q3 2026 reporting' -CustomProperty @{
                    ReleaseStatus = 'Approved'
                    ReviewedOn    = Get-Date
                }
            }
```

Sets built-in and custom properties on each report so a document library can filter them.

## PARAMETERS

### -Author
Document author (the core Creator property); an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Category
Category; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Company
Company application property; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Created
Creation time.

```yaml
Type: DateTimeOffset
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CustomProperty
Custom properties as a hashtable of names and values. Text, Boolean, date, integer and floating-point values keep their type;
other values are stored as text. A $null value removes the property.

```yaml
Type: IDictionary
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Description
Description, shown as Comments in Office; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live document; omission uses the enclosing Word content block.

```yaml
Type: WordDocument
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Keywords
Keywords; an empty string clears them.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LastModifiedBy
Name of the last person who modified the document; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LastPrinted
Last print time.

```yaml
Type: DateTimeOffset
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Manager
Manager application property; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Modified
Last modification time.

```yaml
Type: DateTimeOffset
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the updated document.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Revision
Revision number; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Subject
Document subject; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Document title; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Version
Version; an empty string clears it.

```yaml
Type: String
Parameter Sets: __AllParameterSets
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

- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordDocument`

## RELATED LINKS

- None
