---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeDocumentProvenanceOptions
## SYNOPSIS
Creates structural, Unicode integrity and optional content-credential verification policy.

## SYNTAX
### Default (Default)
```powershell
New-OfficeDocumentProvenanceOptions [-NoTextIntegrity] [-NoEmbeddedAssets] [-MaxAssetBytes <long>] [-MaxManifestBytes <long>] [-MaxCarriers <int>] [-MaxContainerEntries <int>] [-MaxExpandedContainerBytes <long>] [-MaxEmbeddedAssets <int>] [-MaxTextCharacters <int>] [-MaxFindings <int>] [-NoTypographicSpaces] [-NoVariationSelectors] [-VerificationTimeoutSeconds <int>] [-AllowNetworkAccess] [-IncludeRawReport] [-TrustAnchorsPath <string>] [-AllowedListPath <string>] [-TrustConfigurationPath <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates structural, Unicode integrity and optional content-credential verification policy.

## EXAMPLES

### EXAMPLE 1
```powershell
$policy = New-OfficeDocumentProvenanceOptions -NoTextIntegrity -VerificationTimeoutSeconds 60
Get-OfficeDocumentProvenance -Path ./Press/*.png -Options $policy
```


### EXAMPLE 2
```powershell
PS> $provenance = New-OfficeDocumentProvenanceOptions -TrustAnchorsPath .\Trust\anchors.pem -AllowedListPath .\Trust\allowed.pem -VerificationTimeoutSeconds 60
Get-ChildItem -Path .\Press\Incoming -Include *.jpg, *.png, *.pdf -Recurse |
    Get-OfficeDocumentProvenance -C2paToolPath /usr/local/bin/c2patool -Options $provenance |
    Where-Object { -not $_.HasVerifiedContentCredential }
```

Checks content credentials against the newsroom trust anchors and lists the files without a verified credential.

## PARAMETERS

### -AllowedListPath
Local PEM allowed-certificate list.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowNetworkAccess
Allow the explicitly configured verifier to resolve remote manifests and trust material.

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

### -IncludeRawReport
Include the bounded verifier JSON report.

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

### -MaxAssetBytes
Maximum source asset bytes.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxCarriers
Maximum provenance carriers.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxContainerEntries
Maximum container entries.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxEmbeddedAssets
Maximum embedded assets.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxExpandedContainerBytes
Maximum expanded container bytes.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxFindings
Maximum text-integrity findings.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxManifestBytes
Maximum manifest bytes.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTextCharacters
Maximum text characters inspected.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoEmbeddedAssets
Skip images and media embedded in containers.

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

### -NoTextIntegrity
Skip Unicode text-integrity inspection.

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

### -NoTypographicSpaces
Skip typographic-space findings.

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

### -NoVariationSelectors
Skip variation-selector findings.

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

### -TrustAnchorsPath
Local PEM trust-anchor list.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TrustConfigurationPath
Local C2PA trust configuration.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -VerificationTimeoutSeconds
Maximum verifier runtime in seconds; defaults to 30.

```yaml
Type: Int32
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

- `None`

## OUTPUTS

- `OfficeIMO.Provenance.OfficeProvenanceAssessmentOptions`

## RELATED LINKS

- None
