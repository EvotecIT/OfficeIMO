---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeConfluenceAttachment
## SYNOPSIS
Lists Confluence page attachments.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeConfluenceAttachment -Session <ConfluenceSession> -PageId <string> [-Cursor <string>] [-Limit <int>] [-AsBatch] [<CommonParameters>]
```

## DESCRIPTION
Lists or downloads Confluence page attachments.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Get-OfficeConfluenceAttachment -Session $session -PageId 12345
```

Follows attachment cursors and streams attachment metadata.

### EXAMPLE 2
```powershell
PS> $attachment = Get-OfficeConfluenceAttachment -Session $session -PageId 12345 | Where-Object FileName -eq 'Capacity.xlsx'
Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId $attachment.Id -OutputPath .\Downloads\Capacity.xlsx
```

Finds the workbook attached to the page and saves it locally, replacing an older download.

## PARAMETERS

### -AsBatch
Return attachment batches rather than individual metadata objects.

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

### -Cursor
Optional cursor at which to resume attachment listing.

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

### -Limit
Maximum attachments requested per listing batch.

```yaml
Type: Int32
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PageId
Page identifier.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Session
Configured Confluence session.

```yaml
Type: ConfluenceSession
Parameter Sets: __AllParameterSets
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

- `None`

## OUTPUTS

- `OfficeIMO.Confluence.ConfluenceAttachment`
- `OfficeIMO.Confluence.ConfluenceAttachmentBatch`

## RELATED LINKS

- None
