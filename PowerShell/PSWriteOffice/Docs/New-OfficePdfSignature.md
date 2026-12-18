---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfSignature
## SYNOPSIS
Prepare external PDF signature using native byte-range and signature-placeholder operations.

## SYNTAX
### Path (Default)
```powershell
New-OfficePdfSignature [-Path] <string[]> -OutputPath <string> [-FieldName <string>] [-Filter <string>] [-SubFilter <PdfExternalSignatureSubFilter>] [-Name <string>] [-Reason <string>] [-Location <string>] [-ContactInfo <string>] [-ReservedSize <int>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathDirectory
```powershell
New-OfficePdfSignature [-Path] <string[]> -OutputDirectory <string> [-FieldName <string>] [-Filter <string>] [-SubFilter <PdfExternalSignatureSubFilter>] [-Name <string>] [-Reason <string>] [-Location <string>] [-ContactInfo <string>] [-ReservedSize <int>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
New-OfficePdfSignature -OutputPath <string> -LiteralPath <string[]> [-FieldName <string>] [-Filter <string>] [-SubFilter <PdfExternalSignatureSubFilter>] [-Name <string>] [-Reason <string>] [-Location <string>] [-ContactInfo <string>] [-ReservedSize <int>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathDirectory
```powershell
New-OfficePdfSignature -OutputDirectory <string> -LiteralPath <string[]> [-FieldName <string>] [-Filter <string>] [-SubFilter <PdfExternalSignatureSubFilter>] [-Name <string>] [-Reason <string>] [-Location <string>] [-ContactInfo <string>] [-ReservedSize <int>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Confirmation precedes loading, native mutation and output creation. This command does not obtain certificates or private keys.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdfSignature -Path .\Contracts\MSA-Contoso.pdf -OutputPath .\Contracts\MSA-Contoso-Prepared.pdf -FieldName 'Approval'
```

Writes a copy with an empty signature field and reserved space for an external signer.

### EXAMPLE 2
```powershell
$params = @{
    Path       = '.\Contracts\MSA-Contoso.pdf'
    OutputPath = '.\Contracts\MSA-Contoso-Prepared.pdf'
    FieldName  = 'CfoApproval'
    SubFilter  = 'CadesDetached'
    Name       = 'Jordan Smith'
    Reason     = 'Approved for signature'
    Location   = 'Warsaw'
    PassThru   = $true
}
$preparation = New-OfficePdfSignature @params
$preparation.ComputeSha256Digest()
```

Prepares a CAdES signature with signer details and returns the preparation whose byte range and digest go to the HSM or signing service.

## PARAMETERS

### -ContactInfo
ContactInfo setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FieldName
FieldName setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Filter
Filter setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IgnorePermissionRestrictions
IgnorePermissionRestrictions setting.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal input PDF paths; accepts FileInfo.FullName.

```yaml
Type: String[]
Parameter Sets: LiteralPath, LiteralPathDirectory
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Native parsing, authentication and resource policy.

```yaml
Type: PdfLoadOptions
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Location
Location setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Name setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing output file. Without it the command replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputDirectory
Batch destination retaining source names.

```yaml
Type: String
Parameter Sets: PathDirectory, LiteralPathDirectory
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
Single-file destination.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return native annotation edit reports.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Password setting.

```yaml
Type: SecureString
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Input PDF paths with wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path, PathDirectory
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -Reason
Reason setting.

```yaml
Type: String
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReservedSize
ReservedSize setting.

```yaml
Type: Int32
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SubFilter
SubFilter setting.

```yaml
Type: PdfExternalSignatureSubFilter
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values: DetachedCms, CadesDetached, DocumentTimestamp

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `System.IO.FileInfo`
- `OfficeIMO.Pdf.PdfExternalSignaturePreparation`

## RELATED LINKS

- None
