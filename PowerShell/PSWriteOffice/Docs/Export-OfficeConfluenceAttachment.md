---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeConfluenceAttachment
## SYNOPSIS
Downloads a Confluence page attachment to a file.

## SYNTAX
### __AllParameterSets
```powershell
Export-OfficeConfluenceAttachment -Session <ConfluenceSession> -PageId <string> -AttachmentId <string> -OutputPath <string> [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Downloads a Confluence page attachment to a file.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId att678 -OutputPath .\Downloads\Runbook.pdf
```

Streams the attachment to the file, replacing an earlier download only once the new one is complete.

### EXAMPLE 2
```powershell
PS> Export-OfficeConfluenceAttachment -Session $session -PageId 12345 -AttachmentId att678 -OutputPath ./Plan.pdf -NoClobber -PassThru
```

Returns the downloaded file and refuses to overwrite an existing plan.

## PARAMETERS

### -AttachmentId
Attachment identifier to download.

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

### -NoClobber
Fail instead of replacing an existing destination file.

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

### -OutputPath
Destination file. An existing file is replaced unless NoClobber is set.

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

### -PassThru
Return the written file.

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

- `System.IO.FileInfo`

## RELATED LINKS

- None
