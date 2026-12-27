---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Test-OfficeDocument
## SYNOPSIS
Validates native document structure, schema, security, accessibility or compliance without changing the input.

## SYNTAX
### Path (Default)
```powershell
Test-OfficeDocument [-Path] <string[]> [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

### PathQuiet
```powershell
Test-OfficeDocument [-Path] <string[]> -Quiet [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [-IncludeWarnings] [<CommonParameters>]
```

### PathSarif
```powershell
Test-OfficeDocument [-Path] <string[]> -Sarif [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

### LiteralPath
```powershell
Test-OfficeDocument -LiteralPath <string[]> [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

### LiteralPathQuiet
```powershell
Test-OfficeDocument -LiteralPath <string[]> -Quiet [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [-IncludeWarnings] [<CommonParameters>]
```

### LiteralPathSarif
```powershell
Test-OfficeDocument -LiteralPath <string[]> -Sarif [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-Password <securestring>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

### Document
```powershell
Test-OfficeDocument [-Document] <Object> [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

### DocumentQuiet
```powershell
Test-OfficeDocument [-Document] <Object> -Quiet [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [-IncludeWarnings] [<CommonParameters>]
```

### DocumentSarif
```powershell
Test-OfficeDocument [-Document] <Object> -Sarif [-Check <OfficeDocumentCheck[]>] [-Untrusted] [-Options <Object[]>] [-AccessibilityProfile <OfficeAccessibilityPolicyProfile>] [<CommonParameters>]
```

## DESCRIPTION
Unsupported checks are reported as not applicable. For Word, use Security to check a package or Accessibility to inspect document content. NativeReports retains native security, capability, accessibility, rewrite and PDF proof evidence. Options accepts typed check settings or hashtables; later values replace the matching settings group.

Accessibility runs the Office Accessibility Checker rules on Word, Excel and PowerPoint files (alternative text, table headers, document title and language, headings, link text, contrast, slide titles, merged cells, hidden sheets and blank spacing) and the PDF/UA-1 Matterhorn Protocol conditions on PDF files. PDF conditions that need a person's judgement are reported as warnings, never as passed.

Compliance assesses a PDF against its formal profile (PDF/A, PDF/UA, PDF/X); set Profile, Proof, VeraPdfPath and ExternalValidationResults through Options. VeraPdfPath names an installed veraPDF to run on the PDF; veraPDF does not check PDF/X, so supply those results in ExternalValidationResults. A Structure check with a DifferencePath (and optional Rewrite policy) in Options proves which signals a PDF rewrite preserved.

## EXAMPLES

### EXAMPLE 1
```powershell
Test-OfficeDocument -Path .\Reports\Sales.xlsx
```

Returns the common report and the native workbook doctor findings.

### EXAMPLE 2
```powershell
$failed = Get-ChildItem .\Docs -Include *.docx, *.xlsx, *.pptx, *.pdf -Recurse |
    Test-OfficeDocument -Check Accessibility -AccessibilityProfile Strict | Where-Object { -not $_.IsValid }
if ($failed) { throw "Accessibility errors in $($failed.Count) document(s)." }
```

Strict turns structural warnings into errors and requires a document title.

### EXAMPLE 3
```powershell
Test-OfficeDocument -Path .\Deck.pptx -Check Accessibility -Sarif | Set-Content .\Deck.sarif
```


### EXAMPLE 4
```powershell
$report = Test-OfficeDocument -Path .\Archive.pdf -Check Compliance -Options @{ Profile = 'PdfA3B'; VeraPdfPath = 'C:\Tools\veraPDF\verapdf.bat' }
$report.NativeReports.ExternalValidations | Format-List ValidatorVersion, Status, Diagnostic
```

Diagnostic lists the failed rules. A missing veraPDF or an unreadable report gives the status Error, never Passed.

### EXAMPLE 5
```powershell
Test-OfficeDocument -Path .\Original.pdf -Options @{ DifferencePath = '.\Optimized.pdf' } -Quiet
```

The PdfRewritePreservationReport is in NativeReports; pass New-OfficePdfRewriteOptions to choose the preserved signals.

### EXAMPLE 6
```powershell
Test-OfficeDocument -LiteralPath .\Uploads\Proposal.docx -Check Security -Untrusted -Quiet
```

Returns a Boolean after applying the untrusted package policy.

## PARAMETERS

### -AccessibilityProfile
Accessibility profile for formats whose accessibility options are not supplied. Strict turns structural warnings into errors and requires a document title.

```yaml
Type: OfficeAccessibilityPolicyProfile
Parameter Sets: Path, PathQuiet, PathSarif, LiteralPath, LiteralPathQuiet, LiteralPathSarif, Document, DocumentQuiet, DocumentSarif
Aliases: None
Possible values: Default, Strict

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Check
Checks to perform. Defaults to Structure.

```yaml
Type: OfficeDocumentCheck[]
Parameter Sets: Path, PathQuiet, PathSarif, LiteralPath, LiteralPathQuiet, LiteralPathSarif, Document, DocumentQuiet, DocumentSarif
Aliases: None
Possible values: Structure, Schema, Security, Accessibility, Compliance

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Caller-owned live native model, including unsaved edits.

```yaml
Type: Object
Parameter Sets: Document, DocumentQuiet, DocumentSarif
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -IncludeWarnings
With Quiet, warnings also make the result false.

```yaml
Type: SwitchParameter
Parameter Sets: PathQuiet, LiteralPathQuiet, DocumentQuiet
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal filesystem paths; binds FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath, LiteralPathQuiet, LiteralPathSarif
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Options
Native check-specific options or flat hashtables, routed to the selected format through the shared binder. For PDF compliance checks, a flat Profile means the compliance profile; use typed PdfLoadOptions for a separate read profile.

```yaml
Type: Object[]
Parameter Sets: Path, PathQuiet, PathSarif, LiteralPath, LiteralPathQuiet, LiteralPathSarif, Document, DocumentQuiet, DocumentSarif
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Password
Password of an encrypted document, as a SecureString, credential, or warned plaintext value.

```yaml
Type: SecureString
Parameter Sets: Path, PathQuiet, PathSarif, LiteralPath, LiteralPathQuiet, LiteralPathSarif
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Filesystem paths with wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path, PathQuiet, PathSarif
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Quiet
Returns IsValid as a Boolean instead of the report.

```yaml
Type: SwitchParameter
Parameter Sets: PathQuiet, LiteralPathQuiet, DocumentQuiet
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sarif
Returns the Word, Excel and PowerPoint accessibility findings as a SARIF 2.1.0 log string instead of the report. Requires the Accessibility check.

```yaml
Type: SwitchParameter
Parameter Sets: PathSarif, LiteralPathSarif, DocumentSarif
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Untrusted
Also applies the existing untrusted package-security policy.

```yaml
Type: SwitchParameter
Parameter Sets: Path, PathQuiet, PathSarif, LiteralPath, LiteralPathQuiet, LiteralPathSarif, Document, DocumentQuiet, DocumentSarif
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
- `System.Object`

## OUTPUTS

- `OfficeIMO.OfficeValidationReport`
- `System.Boolean`
- `System.String`

## RELATED LINKS

- None
