---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeEmailSaveOptions
## SYNOPSIS
Creates deterministic email writer settings through ordinary PowerShell parameters.

## SYNTAX
### Options (Default)
```powershell
New-OfficeEmailSaveOptions [-AllowLoss] [-FileConflict <OfficeFileConflictPolicy>] [-PreserveRawSource] [-IncludeBccHeader] [-Base64LineLength <int>] [-MaxNestedMessageDepth <int>] [-MaxOutputBytes <long>] [<CommonParameters>]
```

## DESCRIPTION
Creates deterministic email writer settings through ordinary PowerShell parameters.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $options = New-OfficeEmailSaveOptions -PreserveRawSource -FileConflict Fail
$message | Save-OfficeEmail -Path .\Message.eml -SaveOptions $options -ReportVariable report
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeEmailSaveOptions -AllowLoss -IncludeBccHeader
$mail = Open-OfficeEmail -Path .\Legal\Hold-0042.msg
Save-OfficeEmail -Document $mail -Path .\Legal\Hold-0042.eml -SaveOptions $options
```

Keeps the Bcc header in the archive copy and accepts properties that MIME cannot store.

## PARAMETERS

### -AllowLoss
Write the message and report known semantic loss instead of blocking it.

```yaml
Type: SwitchParameter
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Base64LineLength
Maximum encoded characters on one Base64 body line.

```yaml
Type: Int32
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FileConflict
What to do when the destination file exists. Replace is the default; Fail keeps the existing file.

```yaml
Type: OfficeFileConflictPolicy
Parameter Sets: Options
Aliases: None
Possible values: Replace, Fail

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeBccHeader
Write Bcc recipients into the message header.

```yaml
Type: SwitchParameter
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxNestedMessageDepth
Maximum embedded-message write depth.

```yaml
Type: Int32
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxOutputBytes
Maximum serialized message size in bytes. The default is 1 GiB.

```yaml
Type: Int64
Parameter Sets: Options
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreserveRawSource
Emit an unchanged preserved source instead of regenerating the artifact when possible.

```yaml
Type: SwitchParameter
Parameter Sets: Options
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

- `OfficeIMO.Email.EmailSaveOptions`

## RELATED LINKS

- None
