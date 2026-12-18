---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Send-OfficePrintJob
## SYNOPSIS
Prints documents of any format OfficeIMO converts to PDF on the default printer, an installed queue or an IPP printer. Requires PowerShell 7.6 or newer.

## SYNTAX
### Path (Default)
```powershell
Send-OfficePrintJob [-Path] <string[]> [-RequireExactSettings] [-PrinterName <string>] [-Page <OfficePageSelector>] [-PagesPerSheet <int>] [-PageSubset <string>] [-Grayscale] [-RasterizeGrayscale] [-Copies <int>] [-Duplex <string>] [-PaperSourceId <string>] [-OutputPath <string>] [-Dpi <double>] [-Margin <OfficeLength>] [-MarginLeft <OfficeLength>] [-MarginTop <OfficeLength>] [-MarginRight <OfficeLength>] [-MarginBottom <OfficeLength>] [-Orientation <OfficePageOrientation>] [-ScaleMode <string>] [-CustomScalePercent <double>] [-Alignment <string>] [-PaperSize <OfficePageSize>] [-Finishing <string[]>] [-Quality <string>] [-MediaTypeId <string>] [-Borderless] [-PreferDirect] [-Password <securestring>] [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Send-OfficePrintJob -LiteralPath <string[]> [-RequireExactSettings] [-PrinterName <string>] [-Page <OfficePageSelector>] [-PagesPerSheet <int>] [-PageSubset <string>] [-Grayscale] [-RasterizeGrayscale] [-Copies <int>] [-Duplex <string>] [-PaperSourceId <string>] [-OutputPath <string>] [-Dpi <double>] [-Margin <OfficeLength>] [-MarginLeft <OfficeLength>] [-MarginTop <OfficeLength>] [-MarginRight <OfficeLength>] [-MarginBottom <OfficeLength>] [-Orientation <OfficePageOrientation>] [-ScaleMode <string>] [-CustomScalePercent <double>] [-Alignment <string>] [-PaperSize <OfficePageSize>] [-Finishing <string[]>] [-Quality <string>] [-MediaTypeId <string>] [-Borderless] [-PreferDirect] [-Password <securestring>] [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
PDF files are printed directly; other documents are converted to PDF in memory first, and conversion warnings are written as warnings. Without PrinterName the document goes to the default printer.

Without PaperSize, sheets use the printer's own paper. A setting the printer does not support is left out, written as a warning and listed in the receipt's IgnoredSettings; RequireExactSettings refuses the job instead.

The returned receipt proves queue acceptance, not physical delivery. Follow it with Get-OfficePrintJob, and check the queue after an interrupted submission before retrying.

## EXAMPLES

### EXAMPLE 1
```powershell
Send-OfficePrintJob -Path .\Report.pdf
```


### EXAMPLE 2
```powershell
Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Page '1-3' -PagesPerSheet 2 -Duplex LongEdge
```


### EXAMPLE 3
```powershell
Send-OfficePrintJob -Path .\Letter.docx -PrinterName 'ipp://printer.local/ipp/print' | Get-OfficePrintJob -Wait
```


### EXAMPLE 4
```powershell
Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'ipps://printer.local/ipp/print' -Finishing StapleTopLeft -Quality High -Credential (Get-Credential)
```


### EXAMPLE 5
```powershell
Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -PageSubset Odd -PagesPerSheet 4 -Grayscale
```


## PARAMETERS

### -Alignment
Where pages smaller than their slot are placed.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: TopLeft, Top, TopRight, Left, Center, Right, BottomLeft, Bottom, BottomRight

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowUnencryptedCredentials
Send the credentials to a printer reached over unencrypted ipp:// as well. Basic authentication then exposes the password on the network.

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

### -Borderless
Print to the paper edges. IPP printers that report zero margins accept it, and Windows drivers whose print ticket offers borderless pages.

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

### -Copies
Copies submitted to the queue.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Credential
User name and password for printers that ask for HTTP Basic or Digest authentication. They are sent only over ipps:// or to the CUPS scheduler on this computer, unless AllowUnencryptedCredentials is set.

```yaml
Type: PSCredential
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -CustomScalePercent
Percentage of the pages' physical size. Pages larger than their slot are clipped.

```yaml
Type: Double
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Dpi
Highest resolution used when sheets are rasterized for delivery.

```yaml
Type: Double
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Duplex
Duplex setting.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: PrinterDefault, SingleSided, LongEdge, ShortEdge

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Finishing
Finishing operations such as Staple, StapleTopLeft, Punch or FoldHalf. Get-OfficePrinterCapability lists those the printer offers, including those a Windows driver offers through its print ticket.

```yaml
Type: String[]
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Staple, Punch, SaddleStitch, Fold, StapleTopLeft, StapleBottomLeft, StapleTopRight, StapleBottomRight, StapleDualLeft, StapleDualTop, StapleDualRight, StapleDualBottom, PunchDualLeft, PunchDualTop, PunchDualRight, PunchDualBottom, PunchTripleLeft, PunchTripleTop, PunchTripleRight, PunchTripleBottom, PunchQuadLeft, PunchQuadTop, PunchQuadRight, PunchQuadBottom, FoldHalf, FoldLetter, FoldZ

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Grayscale
Print in grayscale, regardless of the device's color support. IPP printers and CUPS queues reached over IPP that list monochrome printing receive the vector PDF and convert it to gray themselves; others receive gray raster sheets.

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

### -LiteralPath
Literal document paths, including FileInfo.FullName.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Margin
Margin on every paper edge: points, or a length such as 10mm. Defaults to 18 points.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginBottom
Bottom margin, when it differs from Margin.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginLeft
Left margin, when it differs from Margin.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginRight
Right margin, when it differs from Margin.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MarginTop
Top margin, when it differs from Margin.

```yaml
Type: OfficeLength
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MediaTypeId
Media type identifier from Get-OfficePrinterCapability, such as photographic-glossy on IPP printers or a driver media code on Windows.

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

### -Orientation
Paper orientation. When omitted, each sheet takes the orientation that places its pages largest, so two-up and six-up sheets of portrait pages print in landscape.

```yaml
Type: OfficePageOrientation
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Portrait, Landscape

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
New destination file for a Windows file printer.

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

### -Page
Page selection such as 1-3,last.

```yaml
Type: OfficePageSelector
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PagesPerSheet
Source pages per sheet, in row-major order.

```yaml
Type: Int32
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: 1, 2, 4, 6, 9

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PageSubset
Keep all selected pages, or only odd or even original page numbers.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: All, Odd, Even

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PaperSize
Paper size. Defaults to the printer's own paper, or A4 when the printer reports none.

```yaml
Type: OfficePageSize
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PaperSourceId
Paper source identifier reported by Get-OfficePrinterCapability.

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

### -Password
Password of an encrypted source document, as a SecureString, credential, or warned plaintext value.

```yaml
Type: SecureString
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
Local document to print: PDF or any format OfficeIMO converts to PDF.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -PreferDirect
For a Windows queue whose printer accepts PDF over encrypted IPP, send it the PDF directly and use the driver only when that is not possible.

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

### -PrinterName
Installed queue from Get-OfficePrinter, or an ipp:// or ipps:// printer URI. The default printer is used when omitted.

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

### -Quality
Print quality the printer should use.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: PrinterDefault, Draft, Normal, High

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RasterizeGrayscale
With Grayscale, always send gray raster sheets, so the printout matches the preview pixel for pixel. Slower than letting the printer convert vector PDF. Windows queues receive grayscale jobs as raster sheets.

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

### -RequireEncryption
Refuse every connection this command makes to a printer that is not encrypted. Installed Windows and CUPS queues stay available: the operating system controls the connection from a queue to its device, and the CUPS scheduler on this computer is always allowed.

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

### -RequireExactSettings
Refuse the job, before anything is sent, when the printer does not support every setting.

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

### -ScaleMode
Scaling of source pages. CustomScalePercent selects Custom.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values: Fit, ActualSize, Fill, Custom

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TrustedCertificateFingerprint
SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.

```yaml
Type: String[]
Parameter Sets: Path, LiteralPath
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

- `OfficeIMO.Printing.PrintSubmission`

## RELATED LINKS

- None
