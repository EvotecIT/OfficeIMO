---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficePrinter
## SYNOPSIS
Lists system printer queues, or the current state of a named queue. Requires PowerShell 7.6 or newer.

## SYNTAX
### Printer (Default)
```powershell
Get-OfficePrinter [[-Name] <string[]>] [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [<CommonParameters>]
```

### Status
```powershell
Get-OfficePrinter [-Name] <string[]> -Status [-Watch] [-PollSeconds <int>] [-Credential <pscredential>] [-AllowUnencryptedCredentials] [-RequireEncryption] [-TrustedCertificateFingerprint <string[]>] [<CommonParameters>]
```

## DESCRIPTION
Use Get-OfficePrinterCapability for paper sources, media, duplex, color and resolution details of a queue or IPP printer.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Get-OfficePrinter
            (Get-OfficePrinterCapability -Name 'Office printer').PaperSources
```


### EXAMPLE 2
```powershell
PS> Get-OfficePrinter -Name 'Office printer' -Status
            Get-OfficePrinter -Name 'ipp://printer.local/ipp/print' -Status -Watch
```


## PARAMETERS

### -AllowUnencryptedCredentials
Send the credentials to a printer reached over unencrypted ipp:// as well. Basic authentication then exposes the password on the network.

```yaml
Type: SwitchParameter
Parameter Sets: Printer, Status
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
Parameter Sets: Printer, Status
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Printer name patterns for the printer list; Status takes one exact printer name or IPP printer URI, without wildcards.

```yaml
Type: String[]
Parameter Sets: Printer, Status
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: True
```

### -PollSeconds
With Watch, seconds between queries.

```yaml
Type: Int32
Parameter Sets: Status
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
Parameter Sets: Printer, Status
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Status
Return the printer's state (idle, processing or stopped), its reasons such as media-empty, and whether it accepts jobs.

```yaml
Type: SwitchParameter
Parameter Sets: Status
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TrustedCertificateFingerprint
SHA-256 fingerprints of self-signed ipps:// printer certificates to trust, as shown in the error for an untrusted certificate.

```yaml
Type: String[]
Parameter Sets: Printer, Status
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Watch
With Status, keep writing the state each time it changes until the command is stopped.

```yaml
Type: SwitchParameter
Parameter Sets: Status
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

- `OfficeIMO.Printing.PrinterInfo`
- `OfficeIMO.Printing.PrinterStatus`

## RELATED LINKS

- None
