---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Optimize-OfficePdf
## SYNOPSIS
Writes a smaller or sanitized copy of a PDF.

## SYNTAX
### Path (Default)
```powershell
Optimize-OfficePdf [-Path] <string[]> -OutputPath <string> [-ImageQuality <PdfImageQuality>] [-TargetSize <Int64>] [-NoCompressStream] [-KeepUnreferencedObject] [-KeepDuplicateStream] [-AllowLarger] [-MinimumStreamCompressionSize <Int32>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathDirectory
```powershell
Optimize-OfficePdf [-Path] <string[]> -OutputDirectory <string> [-ImageQuality <PdfImageQuality>] [-TargetSize <Int64>] [-NoCompressStream] [-KeepUnreferencedObject] [-KeepDuplicateStream] [-AllowLarger] [-MinimumStreamCompressionSize <Int32>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathSanitize
```powershell
Optimize-OfficePdf [-Path] <string[]> -OutputPath <string> -Sanitize [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-HiddenDataOptions <OfficeHiddenDataOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### PathSanitizeDirectory
```powershell
Optimize-OfficePdf [-Path] <string[]> -OutputDirectory <string> -Sanitize [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-HiddenDataOptions <OfficeHiddenDataOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Optimize-OfficePdf -OutputPath <string> -LiteralPath <string[]> [-ImageQuality <PdfImageQuality>] [-TargetSize <Int64>] [-NoCompressStream] [-KeepUnreferencedObject] [-KeepDuplicateStream] [-AllowLarger] [-MinimumStreamCompressionSize <Int32>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathSanitize
```powershell
Optimize-OfficePdf -OutputPath <string> -Sanitize -LiteralPath <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-HiddenDataOptions <OfficeHiddenDataOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathDirectory
```powershell
Optimize-OfficePdf -OutputDirectory <string> -LiteralPath <string[]> [-ImageQuality <PdfImageQuality>] [-TargetSize <Int64>] [-NoCompressStream] [-KeepUnreferencedObject] [-KeepDuplicateStream] [-AllowLarger] [-MinimumStreamCompressionSize <Int32>] [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPathSanitizeDirectory
```powershell
Optimize-OfficePdf -OutputDirectory <string> -Sanitize -LiteralPath <string[]> [-Password <securestring>] [-IgnorePermissionRestrictions] [-LoadOptions <PdfLoadOptions>] [-NoClobber] [-PassThru] [-HiddenDataOptions <OfficeHiddenDataOptions>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Writes a smaller or sanitized copy of a PDF.

## EXAMPLES

### EXAMPLE 1
```powershell
Optimize-OfficePdf -Path .\Reports\Annual-Report.pdf -OutputPath .\Reports\Annual-Report-Small.pdf
```


### EXAMPLE 2
```powershell
Optimize-OfficePdf -Path .\Contracts\Scan.pdf -OutputPath .\Contracts\Scan-Small.pdf -TargetSize 1MB
```


### EXAMPLE 3
```powershell
$null = New-Item -Path .\Archive\Optimized -ItemType Directory -Force
Get-ChildItem -Path .\Archive -Filter '*.pdf' | ForEach-Object {
    $output = Join-Path -Path .\Archive\Optimized -ChildPath $_.Name
    $null = Optimize-OfficePdf -LiteralPath $_.FullName -OutputPath $output -NoClobber
    [pscustomobject]@{
        File     = $_.Name
        BeforeKB = [math]::Round($_.Length / 1KB)
        AfterKB  = [math]::Round((Get-Item -LiteralPath $output).Length / 1KB)
    }
}
```

Optimizes every PDF in a folder into a separate output folder and lists the savings per file.

## PARAMETERS

### -AllowLarger
Write the optimized file even when it is not smaller than the input.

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

### -HiddenDataOptions
Hidden-data categories that -Sanitize removes, from New-OfficeHiddenDataOptions or a hashtable such as @{ Kinds = 'ActiveContent, Attachments, DocumentProperties' }. Defaults to attachments and active content: scripts, unsafe actions and links, and rich media.

```yaml
Type: OfficeHiddenDataOptions
Parameter Sets: PathSanitize, PathSanitizeDirectory, LiteralPathSanitize, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IgnorePermissionRestrictions
After successful authentication only; never bypasses a missing password.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory, LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageQuality
Best quality kept for photos and scans. Original, the default, loses nothing; High, Medium and Low lower the resolution and store images as JPEG.

```yaml
Type: PdfImageQuality
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
Aliases: None
Possible values: Original, High, Medium, Low

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -KeepDuplicateStream
Keep identical streams instead of storing them once.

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

### -KeepUnreferencedObject
Keep objects nothing in the document refers to.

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
Literal PDF paths, including FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Native source parsing, authentication and resource settings.

```yaml
Type: PdfLoadOptions
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory, LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MinimumStreamCompressionSize
Smallest stream, in bytes, worth compressing; 128 by default.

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

### -NoClobber
Refuse to replace an existing output file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory, LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoCompressStream
Leave uncompressed streams uncompressed.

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
Destination folder; each output keeps its input file name.

```yaml
Type: String
Parameter Sets: PathDirectory, PathSanitizeDirectory, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
Destination file for a single input.

```yaml
Type: String
Parameter Sets: Path, PathSanitize, LiteralPath, LiteralPathSanitize
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the optimization report, or the hidden-data result with -Sanitize, instead of the written FileInfo.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory, LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Argument transformation also accepts a plain string (with a warning) or a PSCredential (its password).

```yaml
Type: SecureString
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory, LiteralPath, LiteralPathSanitize, LiteralPathDirectory, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
PDF paths with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path, PathDirectory, PathSanitize, PathSanitizeDirectory
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sanitize
Also remove hidden data. By default this removes attachments and active content; add DocumentProperties through -HiddenDataOptions to remove metadata too.

```yaml
Type: SwitchParameter
Parameter Sets: PathSanitize, PathSanitizeDirectory, LiteralPathSanitize, LiteralPathSanitizeDirectory
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TargetSize
Largest acceptable output in bytes, such as 1MB. Images lose only as much quality as needed; a warning tells when the size cannot be reached.

```yaml
Type: Int64
Parameter Sets: Path, PathDirectory, LiteralPath, LiteralPathDirectory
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

- `System.String[]`

## OUTPUTS

- `System.Object`

## RELATED LINKS

- None
