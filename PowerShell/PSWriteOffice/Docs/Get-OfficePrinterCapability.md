---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePrinterCapability
## SYNOPSIS
Reports the media, paper sources, duplex, color, resolution and copy capabilities of a printer queue or IPP printer. Requires PowerShell 7.6 or newer.

## SYNTAX
### Default (Default)
```powershell
Get-OfficePrinterCapability [-Name] <string> [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [<CommonParameters>]
```

## DESCRIPTION
Name accepts an installed queue name or an ipp:// or ipps:// printer URI. Reading capabilities does not change printer settings.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Get-OfficePrinterCapability -Name 'Office printer'
            Get-OfficePrinterCapability -Name 'ipp://printer.local/ipp/print'
```


### EXAMPLE 2
```powershell
PS> 'Finance-HP', 'Reception' | ForEach-Object {
                $printer = Get-OfficePrinterCapability -Name $_
                [pscustomobject]@{ Printer = $_; Duplex = $printer.SupportsDuplex }
            }
```

Checks each printer before routing a two-sided job.

## PARAMETERS

### -AllowUnencryptedCredentials
Send the credentials to a printer reached over unencrypted ipp:// as well. Basic authentication then exposes the password on the network.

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

### -Credential
User name and password for printers that ask for HTTP Basic or Digest authentication. They are sent only over ipps:// or to the CUPS scheduler on this computer, unless AllowUnencryptedCredentials is set.

```yaml
Type: PSCredential
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Printer queue name or IPP printer URI.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -RequireEncryption
Refuse every connection this command makes to a printer that is not encrypted. Installed Windows and CUPS queues stay available: the operating system controls the connection from a queue to its device, and the CUPS scheduler on this computer is always allowed.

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

### -TrustedCertificateFingerprint
SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.

```yaml
Type: String[]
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

- `System.String`

## OUTPUTS

- `OfficeIMO.Printing.PrinterCapabilities`

## RELATED LINKS

- None
