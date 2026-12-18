---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeConfluenceManagedSection
## SYNOPSIS
Safely replaces one marker-delimited section in a Confluence storage body.

## SYNTAX
### ExistingBody (Default)
```powershell
Set-OfficeConfluenceManagedSection -ExistingBody <string> -SectionId <string> -Replacement <string> [-AppendIfMissing] [-As <OfficeConfluenceManagedSectionOutput>] [<CommonParameters>]
```

## DESCRIPTION
Safely replaces one marker-delimited section in a Confluence storage body.

## EXAMPLES

### EXAMPLE 1
```powershell
$result = Set-OfficeConfluenceManagedSection -ExistingBody $storage -SectionId daily-report -Replacement $html -AppendIfMissing
```

Returns before/after hashes and the updated body without contacting Confluence.

### EXAMPLE 2
```powershell
$page = Get-OfficeConfluencePage -Session $session -PageId 12345 -BodyFormat Storage
$table = Get-Service | Where-Object Status -eq 'Stopped' | Select-Object Name, DisplayName | ConvertTo-Html -Fragment
$section = Set-OfficeConfluenceManagedSection -ExistingBody $page.Body.Storage.Value -SectionId stopped-services -Replacement ($table -join '') -AppendIfMissing
$update = @{
    Session = $session
    PageId = $page.Id
    Title = $page.Title
    Content = $section.UpdatedBody
    ContentFormat = 'Storage'
}
Publish-OfficeConfluencePage @update
```

Updates only the generated part of a page and leaves the rest of the authors' text intact.

## PARAMETERS

### -AppendIfMissing
Append a new marker pair when the section does not exist.

```yaml
Type: SwitchParameter
Parameter Sets: ExistingBody
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -As
Result returns the section result with hashes; Body returns only the updated body string.

```yaml
Type: OfficeConfluenceManagedSectionOutput
Parameter Sets: ExistingBody
Aliases: None
Possible values: Result, Body

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ExistingBody
Existing Confluence storage body.

```yaml
Type: String
Parameter Sets: ExistingBody
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Replacement
Replacement storage-format content.

```yaml
Type: String
Parameter Sets: ExistingBody
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SectionId
Stable marker identifier.

```yaml
Type: String
Parameter Sets: ExistingBody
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

- `OfficeIMO.Confluence.ConfluenceManagedSectionResult`
- `System.String`

## RELATED LINKS

- None
