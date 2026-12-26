---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficePdfCompliance
## SYNOPSIS
Sets generated PDF compliance profile and readiness groundwork.

## SYNTAX
### Context (Default)
```powershell
Set-OfficePdfCompliance [-Profile] <PdfComplianceProfile> [-Groundwork] [-Language <string>] [<CommonParameters>]
```

## DESCRIPTION
Sets generated PDF compliance profile and readiness groundwork.

## EXAMPLES

### EXAMPLE 1
```powershell
$path = '.\Examples\Documents\PdfCompliance.pdf'
New-OfficePdf -Path $path {
    Set-OfficePdfCompliance -Profile PdfA3B -Groundwork -Language 'en-US'
    Add-OfficePdfHeading -Text 'Compliance-ready report'
}
Test-OfficeDocument -Path $path -Check Compliance -Options @{ Profile = 'PdfA3B' }
```

Applies OfficeIMO.Pdf compliance groundwork during composition, saves the PDF, then inspects the saved file.

### EXAMPLE 2
```powershell
$services = @(
    [pscustomobject]@{ Service = 'Identity'; Owner = 'Platform'; Availability = 99.98; Incidents = 0; Status = 'Healthy' }
    [pscustomobject]@{ Service = 'Mail'; Owner = 'Messaging'; Availability = 99.71; Incidents = 2; Status = 'Watch' }
    [pscustomobject]@{ Service = 'File shares'; Owner = 'Infrastructure'; Availability = 99.95; Incidents = 1; Status = 'Healthy' }
    [pscustomobject]@{ Service = 'VPN'; Owner = 'Network'; Availability = 98.90; Incidents = 4; Status = 'At risk' }
)
New-OfficePdf -Path .\Reports\Accessible-Review.pdf {
    Set-OfficePdfCompliance PdfUa1 -Groundwork -Language 'en-US'
    Set-OfficePdfDocumentProperty -Title 'Service review'
    PdfHeading 'Service review'
    PdfTable -InputObject $services
}
Test-OfficeDocument -Path .\Reports\Accessible-Review.pdf -Check Accessibility, Compliance -Options @{ Profile = 'PdfUa1' }
```

Applies PDF/UA groundwork with a document language, then checks readiness of the saved file.

## PARAMETERS

### -Groundwork
Configure common PDF/A or PDF/UA groundwork for the selected profile.

```yaml
Type: SwitchParameter
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Language
Catalog language used by compliance groundwork.

```yaml
Type: String
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
Requested generated PDF compliance profile.

```yaml
Type: PdfComplianceProfile
Parameter Sets: Context
Aliases: None
Possible values: None, PdfA2B, PdfA2U, PdfA2A, PdfA3B, PdfA3U, PdfA3A, PdfUa1, FacturX, Zugferd, PdfA4, PdfA4E, PdfA4F, PdfUa2, PdfX1A2003, PdfX4, PdfA1B, PdfA1A, PdfX3, PdfX6

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
