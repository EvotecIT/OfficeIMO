---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeDocumentProvenance
## SYNOPSIS
Writes a copy of a file with a Content Credential (C2PA) signed with your certificate.

## SYNTAX
### Path (Default)
```powershell
Add-OfficeDocumentProvenance [-Path] <string> [-OutputPath] <string> -Certificate <X509Certificate2[]> [-ParentPath <string>] [-DigitalSourceKind <OfficeProvenanceDigitalSourceKind>] [-Action <OfficeProvenanceActionKind[]>] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Add-OfficeDocumentProvenance [-OutputPath] <string> -LiteralPath <string> -Certificate <X509Certificate2[]> [-ParentPath <string>] [-DigitalSourceKind <OfficeProvenanceDigitalSourceKind>] [-Action <OfficeProvenanceActionKind[]>] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Signs JPEG, PNG, GIF, WebP, TIFF, SVG, HEIC, AVIF, MP4 and MOV files, and packages such as DOCX, XLSX, PPTX, ODT and EPUB, without another program or a network connection. The input is never changed.

ParentPath names the file this one was made from. Its credential is checked and kept in the new one. For a file that was not made from another one, DigitalSourceKind says how its content came about.

The credential states only the actions you name. No timestamp is added, so the credential stops being valid when the certificate expires. To add one, sign with officeimo provenance sign --timestamp-server from the OfficeIMO.Tool command line.

## EXAMPLES

### EXAMPLE 1
```powershell
$certificate = Get-PfxCertificate -FilePath .\signer.pfx
Add-OfficeDocumentProvenance -Path .\cover-small.jpg -OutputPath .\Published\cover.jpg -ParentPath .\cover.jpg -Action Resized -Certificate $certificate
```


### EXAMPLE 2
```powershell
$certificate = Get-PfxCertificate -FilePath .\signer.pfx
Add-OfficeDocumentProvenance -Path .\photo.jpg -OutputPath .\Published\photo.jpg -DigitalSourceKind DigitalCapture -Certificate $certificate
```


## PARAMETERS

### -Action
What was done, in order. Created or Opened is added in front.

```yaml
Type: OfficeProvenanceActionKind[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Created, Opened, Edited, EditedMetadata, Converted, Repackaged, Transcoded, AddedText, Cropped, Resized, Published, Unknown

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Certificate
Certificate to sign with, including access to its private key. Add the certificates between it and its root after it.

```yaml
Type: X509Certificate2[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DigitalSourceKind
How the content of a new file came about. Required without ParentPath.

```yaml
Type: OfficeProvenanceDigitalSourceKind
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Unknown, DigitalCapture, AlgorithmicMedia, TrainedAlgorithmicMedia, CompositeWithTrainedAlgorithmicMedia, CompositeCapture, Other

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Exact path of the file to sign.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing output file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
The signed copy. It must keep the input's extension.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ParentPath
File this one was made from. Name the input itself to add to its own credential.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
File to sign; a wildcard must match one file.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Provenance.OfficeProvenanceSigningResult`

## RELATED LINKS

- None
